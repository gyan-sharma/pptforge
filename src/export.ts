/** Turns a presentation into a .pptx file, which is a ZIP archive of XML files and media */

import JSZip from 'jszip'
import { createWorkbook } from './chart/workbook'
import { createChartXml } from './chart/xml'
import { MediaStore, type MediaLoader } from './media'
import type Slide from './slide'
import type { Metadata, PresLayout, Relation, Section, SerializedChart, SlideBase, SlideLayout, ThemeProps } from './types'
import { clamp, describe, pinned, warn, within, type WarningHandler } from './utils/misc'
import { createContext, type ExportSettings, type XmlContext } from './xml/context'
import { createNotesMasterXml, createNotesXml } from './xml/notes'
import { createAppXml, createContentTypesXml, createCoreXml, createPresentationXml, createRelsXml, ROOT_RELS, STATIC_FILES, toPackageRelation, type PackageRelation } from './xml/package'
import { createLayoutXml, createMasterXml, createSlideXml } from './xml/slide'
import { createThemeXml } from './xml/theme'

export interface Presentation {
	metadata: Metadata
	theme: ThemeProps
	rtlMode: boolean
	firstSlideNumber: number
	/** Language of text which has none of its own. EX: `en-US` */
	lang: string
	/** Kinds of links which are allowed. EX: `https` */
	linkSchemes: readonly string[]
	/** Loads media, instead of reading files and downloading URLs */
	loadMedia?: MediaLoader | null
	presLayout: PresLayout
	slides: Slide[]
	layouts: SlideLayout[]
	sections: Section[]
}

/**
 * Create the archive. Nothing in the presentation is modified, so it can be exported as often as needed
 * @param onWarning - receives the warnings, also when another presentation is created at the same time with another handler
 */
export async function createPackage (pres: Presentation, onWarning: WarningHandler | 'console'): Promise<JSZip> {
	const media = new MediaStore()
	if (pres.loadMedia !== null && pres.loadMedia !== undefined && typeof pres.loadMedia !== 'function') {
		throw new Error(`\`pptx.loadMedia\` should be a function which returns the content of a file, such as \`async (path) => new Uint8Array(await (await fetch(path)).arrayBuffer())\`, not ${describe(pres.loadMedia)}`)
	}
	await media.load([...pres.layouts, ...pres.slides], pres.loadMedia)

	const { files, charts } = pinned(onWarning, () => {
		media.warnings.forEach(warn)
		return createParts(pres, media)
	})
	const workbooks = await Promise.all(charts.map(async ({ chart }) => await createWorkbook(chart)))

	// NOTE: Apps recognise the file type by the first entries, so their order is not arbitrary
	const zip = new JSZip()
	const options = { createFolders: false }
	zip.file('[Content_Types].xml', createContentTypesXml([...files.keys()], media.all()), options)
	zip.file('_rels/.rels', ROOT_RELS, options)
	files.forEach((content, path) => zip.file(path, content, options))
	media.addToZip(zip)
	workbooks.forEach((bytes, idx) => zip.file(`ppt/embeddings/Microsoft_Excel_Worksheet${idx + 1}.xlsx`, bytes, { ...options, compression: 'STORE' }))
	return zip
}

interface PackageChart { chart: SerializedChart, label: string }

/** Create the XML files. This is done in one go, so nothing else gets a turn while warnings go to the handler of this presentation */
function createParts (pres: Presentation, media: MediaStore): { files: Map<string, string>, charts: PackageChart[] } {
	const { layouts, metadata, presLayout, sections, slides } = pres
	const firstNumber = Math.round(clamp(pres.firstSlideNumber, 0, 9999, 1))
	const settings: ExportSettings = { lang: pres.lang, linkSchemes: pres.linkSchemes }

	const files = new Map<string, string>(Object.entries(STATIC_FILES))
	const charts: PackageChart[] = []

	/**
	 * Add the relationships of a slide. Its XML has to be created first, as this adds some
	 * @param label - what warnings call the slide
	 */
	const addRels = (path: string, ctx: XmlContext, others: PackageRelation[], label: string): void => {
		const chartNumber = (rel: Relation): number => (rel.type === 'chart' ? charts.push({ chart: rel.chart, label: `${label}, "${rel.chart.name ?? 'Chart'}"` }) : 0)
		files.set(path, createRelsXml([...ctx.rels.map(rel => toPackageRelation(rel, ctx.rels, media, slides.length, chartNumber)), ...others]))
	}

	// Slide numbers only work when the slide layout and slide master have them as well
	const numberOfSlide = slides.map(slide => slide.slideNumber ?? slide._slideLayout.slideNumber)
	const numberOfLayout = layouts.map(layout => layout.slideNumber ?? slides.find(slide => slide._slideLayout === layout && slide.slideNumber)?.slideNumber)
	const numberOfMaster = numberOfLayout.find(Boolean)

	const slidesWithNotes = slides.flatMap((slide, idx) => (slide._notes ? [idx] : []))
	const notesRelation = (idx: number): PackageRelation[] => (slidesWithNotes.includes(idx) ? [{ type: 'notesSlide', target: `../notesSlides/notesSlide${idx + 1}.xml` }] : [])

	// NOTE: Warnings and errors tell which slide they are about
	slides.forEach((slide, idx) => within(`Slide ${idx + 1}`, () => {
		const ctx = createContext(slide, media, settings)
		files.set(`ppt/slides/slide${idx + 1}.xml`, createSlideXml(ctx, { number: firstNumber + idx, hidden: slide.hidden, transition: slide.transition, slideNumber: numberOfSlide[idx] }))
		addRels(`ppt/slides/_rels/slide${idx + 1}.xml.rels`, ctx, [
			{ type: 'slideLayout', target: `../slideLayouts/slideLayout${layouts.indexOf(slide._slideLayout) + 1}.xml` },
			...notesRelation(idx),
		], `Slide ${idx + 1}`)
	}))

	layouts.forEach((layout, idx) => within(layout._getLabel, () => {
		const ctx = createContext(layout, media, settings)
		files.set(`ppt/slideLayouts/slideLayout${idx + 1}.xml`, createLayoutXml(ctx, numberOfLayout[idx]))
		addRels(`ppt/slideLayouts/_rels/slideLayout${idx + 1}.xml.rels`, ctx, [{ type: 'slideMaster', target: '../slideMasters/slideMaster1.xml' }], layout._getLabel())
	}))

	const master: SlideBase = { _name: '', _rels: [], _objects: [], _presLayout: presLayout, _getLabel: () => 'Slide master' }
	files.set('ppt/slideMasters/slideMaster1.xml', createMasterXml(createContext(master, media, settings), numberOfMaster, layouts.map((_, idx) => idx + 1)))
	files.set('ppt/slideMasters/_rels/slideMaster1.xml.rels', createRelsXml([
		...layouts.map((_, idx) => ({ type: 'slideLayout', target: `../slideLayouts/slideLayout${idx + 1}.xml` })),
		{ type: 'theme', target: '../theme/theme1.xml' },
	]))
	const theme = createThemeXml(pres.theme)
	files.set('ppt/theme/theme1.xml', theme)

	if (slidesWithNotes.length > 0) {
		files.set('ppt/notesMasters/notesMaster1.xml', createNotesMasterXml(presLayout))
		// IMPORTANT: Every master needs a theme of its own
		files.set('ppt/notesMasters/_rels/notesMaster1.xml.rels', createRelsXml([{ type: 'theme', target: '../theme/theme2.xml' }]))
		files.set('ppt/theme/theme2.xml', theme)
	}
	for (const idx of slidesWithNotes) {
		files.set(`ppt/notesSlides/notesSlide${idx + 1}.xml`, createNotesXml(slides[idx]._notes, firstNumber + idx, pres.lang))
		files.set(`ppt/notesSlides/_rels/notesSlide${idx + 1}.xml.rels`, createRelsXml([
			{ type: 'notesMaster', target: '../notesMasters/notesMaster1.xml' },
			{ type: 'slide', target: `../slides/slide${idx + 1}.xml` },
		]))
	}

	// The first relationships are the slide master and the slides
	files.set('ppt/presentation.xml', createPresentationXml({
		presLayout,
		rtlMode: pres.rtlMode,
		firstSlideNumber: firstNumber,
		lang: pres.lang,
		slideRelIds: slides.map((_, idx) => idx + 2),
		notesMasterRelId: slidesWithNotes.length > 0 ? slides.length + 2 : undefined,
		sections: sections.map(section => ({ title: section.title, slides: section.slides.map(slide => slides.indexOf(slide)) })),
	}))
	files.set('ppt/_rels/presentation.xml.rels', createRelsXml([
		{ type: 'slideMaster', target: 'slideMasters/slideMaster1.xml' },
		...slides.map((_, idx) => ({ type: 'slide', target: `slides/slide${idx + 1}.xml` })),
		...(slidesWithNotes.length > 0 ? [{ type: 'notesMaster', target: 'notesMasters/notesMaster1.xml' }] : []),
		...['presProps', 'viewProps', 'tableStyles'].map(name => ({ type: name, target: `${name}.xml` })),
		{ type: 'theme', target: 'theme/theme1.xml' },
	]))

	files.set('docProps/app.xml', createAppXml(metadata, { slides: slides.length, notes: slidesWithNotes.length, hidden: slides.filter(slide => slide.hidden).length }))
	files.set('docProps/core.xml', createCoreXml(metadata))

	charts.forEach(({ chart, label }, idx) => {
		files.set(`ppt/charts/chart${idx + 1}.xml`, within(label, () => createChartXml(chart, pres.lang)))
		files.set(`ppt/charts/_rels/chart${idx + 1}.xml.rels`, createRelsXml([{ type: 'package', target: `../embeddings/Microsoft_Excel_Worksheet${idx + 1}.xlsx` }]))
	})
	return { files, charts }
}
