/** Creates the files which describe the presentation as a whole, and how its files relate to each other */

import type { MediaFile, MediaStore } from '../media'
import type { Metadata, PresLayout, Relation, Section } from '../types'
import { toUuid } from '../utils/misc'
import { el, NS, textEl, XML_HEADER } from '../utils/xml'
import { NOTES_SIZE } from './notes'
import { levelStylesXml } from './styles'

const ROOT_NAMESPACES = { 'xmlns:a': NS.a, 'xmlns:r': NS.r, 'xmlns:p': NS.p }
const OFFICE = 'application/vnd.openxmlformats-officedocument'

/** Files which are the same in every presentation */
export const STATIC_FILES: Record<string, string> = {
	'ppt/presProps.xml': XML_HEADER + el('p:presentationPr', ROOT_NAMESPACES),
	'ppt/viewProps.xml': XML_HEADER + el('p:viewPr', ROOT_NAMESPACES, '<p:gridSpacing cx="76200" cy="76200"/>'),
	'ppt/tableStyles.xml': XML_HEADER + el('a:tblStyleLst', { 'xmlns:a': NS.a, def: '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}' }),
}

/** Types of XML files, by the start of their path */
const CONTENT_TYPES: Array<[path: string, type: string]> = [
	['docProps/app', `${OFFICE}.extended-properties+xml`],
	['docProps/core', 'application/vnd.openxmlformats-package.core-properties+xml'],
	['ppt/charts/', `${OFFICE}.drawingml.chart+xml`],
	['ppt/notesMasters/', `${OFFICE}.presentationml.notesMaster+xml`],
	['ppt/notesSlides/', `${OFFICE}.presentationml.notesSlide+xml`],
	['ppt/presProps', `${OFFICE}.presentationml.presProps+xml`],
	['ppt/presentation', `${OFFICE}.presentationml.presentation.main+xml`],
	['ppt/slideLayouts/', `${OFFICE}.presentationml.slideLayout+xml`],
	['ppt/slideMasters/', `${OFFICE}.presentationml.slideMaster+xml`],
	['ppt/slides/', `${OFFICE}.presentationml.slide+xml`],
	['ppt/tableStyles', `${OFFICE}.presentationml.tableStyles+xml`],
	['ppt/theme/', `${OFFICE}.theme+xml`],
	['ppt/viewProps', `${OFFICE}.presentationml.viewProps+xml`],
]

/** @param paths - every file of the package */
export function createContentTypesXml (paths: string[], media: MediaFile[]): string {
	const defaults = new Map([
		['rels', 'application/vnd.openxmlformats-package.relationships+xml'],
		['xml', 'application/xml'],
		['xlsx', `${OFFICE}.spreadsheetml.sheet`],
		...media.map(({ extn, contentType }) => [extn, contentType] as const),
	])
	const overrides = paths.filter(path => path.endsWith('.xml')).map(path => {
		const type = CONTENT_TYPES.find(([start]) => path.startsWith(start))?.[1]
		return type && el('Override', { PartName: `/${path}`, ContentType: type })
	})
	return XML_HEADER + el('Types', { xmlns: NS.contentTypes }, [...defaults].map(([extn, type]) => el('Default', { Extension: extn, ContentType: type })), overrides)
}

// Relationships ====================================================================================

export interface PackageRelation {
	type: string
	target: string
	isExternal?: boolean
}

/** Create a `.rels` file, in which the ids are the position in the list */
export function createRelsXml (relations: PackageRelation[]): string {
	return XML_HEADER + el('Relationships', { xmlns: NS.relationships }, relations.map(({ type, target, isExternal }, idx) => el('Relationship', {
		Id: `rId${idx + 1}`,
		Type: type.startsWith('http') ? type : `${NS.r}/${type}`,
		Target: target,
		TargetMode: isExternal ? 'External' : undefined,
	})))
}

export const ROOT_RELS = createRelsXml([
	{ type: 'officeDocument', target: 'ppt/presentation.xml' },
	{ type: 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties', target: 'docProps/core.xml' },
	{ type: 'extended-properties', target: 'docProps/app.xml' },
])

/**
 * Determine what a slide links to
 * @param chartNumber - number of the chart (and its workbook) in the package
 */
export function toPackageRelation (rel: Relation, rels: Relation[], media: MediaStore, slideCount: number, chartNumber: (rel: Relation) => number): PackageRelation {
	switch (rel.type) {
		case 'chart':
			return { type: 'chart', target: `../charts/chart${chartNumber(rel)}.xml` }
		case 'hyperlink':
			return { type: 'hyperlink', target: rel.url, isExternal: true }
		case 'onlineVideo':
			return { type: 'video', target: rel.url, isExternal: true }
		case 'slide':
			if (!(rel.slide >= 1 && rel.slide <= slideCount)) throw new Error(`A \`hyperlink\` goes to slide ${rel.slide}, but there ${slideCount === 1 ? 'is 1 slide' : `are ${slideCount} slides`}`)
			return { type: 'slide', target: `../slides/slide${rel.slide}.xml` }
		case 'svg': {
			const fallback = rels[rel.fallbackRelId - 1]
			const svg = 'media' in fallback ? media.get(fallback.media).svg : undefined
			return { type: 'image', target: `../${svg?.target ?? ''}` }
		}
		case 'media':
			return { type: 'http://schemas.microsoft.com/office/2007/relationships/media', target: `../${media.get(rel.media).target}` }
		default:
			return { type: rel.type, target: `../${media.get(rel.media).target}` }
	}
}

// Presentation =====================================================================================

/** Ids of slides start here, as required by PowerPoint */
const FIRST_SLIDE_ID = 256

export interface PresentationXmlProps {
	presLayout: PresLayout
	rtlMode: boolean
	firstSlideNumber: number
	/** Language of text which has none of its own */
	lang: string
	slideRelIds: number[]
	notesMasterRelId?: number
	/** Sections, with the position of their slides */
	sections: Array<Pick<Section, 'title'> & { slides: number[] }>
}

export function createPresentationXml ({ presLayout, rtlMode, firstSlideNumber, lang, slideRelIds, notesMasterRelId, sections }: PresentationXmlProps): string {
	// NOTE: Ids come from the content, so the same presentation always results in the same file
	const sectionsXml = sections.length > 0 && el('p:extLst', null, el('p:ext', { uri: '{521415D9-36F7-43E2-AB2F-B90AF26B5E84}' },
		el('p14:sectionLst', { 'xmlns:p14': NS.p14 }, sections.map(({ title, slides }, idx) =>
			el('p14:section', { name: title, id: `{${toUuid(`section ${idx}: ${title}`)}}` }, el('p14:sldIdLst', null, slides.map(slide => el('p14:sldId', { id: FIRST_SLIDE_ID + slide }))))))))

	return XML_HEADER + el('p:presentation', { ...ROOT_NAMESPACES, firstSlideNum: firstSlideNumber === 1 ? undefined : firstSlideNumber, rtl: rtlMode || undefined, saveSubsetFonts: 1, autoCompressPictures: 0 },
		'<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>',
		notesMasterRelId && el('p:notesMasterIdLst', null, el('p:notesMasterId', { 'r:id': `rId${notesMasterRelId}` })),
		slideRelIds.length > 0 && el('p:sldIdLst', null, slideRelIds.map((relId, idx) => el('p:sldId', { id: FIRST_SLIDE_ID + idx, 'r:id': `rId${relId}` }))),
		el('p:sldSz', { cx: presLayout.width, cy: presLayout.height }),
		el('p:notesSz', { cx: NOTES_SIZE.width, cy: NOTES_SIZE.height }),
		el('p:defaultTextStyle', null, el('a:defPPr', null, el('a:defRPr', { lang })), levelStylesXml({ font: 'minor', sizes: [18] })),
		sectionsXml)
}

// Document properties ==============================================================================

export function createAppXml ({ company }: Metadata, counts: { slides: number, notes: number, hidden: number }): string {
	return XML_HEADER + el('Properties', { xmlns: 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties' },
		textEl('Application', 'Microsoft Office PowerPoint'),
		textEl('Slides', counts.slides),
		textEl('Notes', counts.notes),
		textEl('HiddenSlides', counts.hidden),
		textEl('Company', company),
		textEl('AppVersion', '16.0000'))
}

export function createCoreXml (metadata: Metadata): string {
	const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z')
	const revision = Math.max(1, Math.round(Number(metadata.revision)) || 1)
	return XML_HEADER + el('cp:coreProperties', {
		'xmlns:cp': 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties',
		'xmlns:dc': 'http://purl.org/dc/elements/1.1/',
		'xmlns:dcterms': 'http://purl.org/dc/terms/',
		'xmlns:xsi': 'http://www.w3.org/2001/XMLSchema-instance',
	},
	textEl('dc:title', metadata.title),
	textEl('dc:subject', metadata.subject),
	textEl('dc:creator', metadata.author),
	metadata.keywords && textEl('cp:keywords', metadata.keywords),
	metadata.description && textEl('dc:description', metadata.description),
	textEl('cp:lastModifiedBy', metadata.author),
	textEl('cp:revision', revision),
	textEl('dcterms:created', now, { 'xsi:type': 'dcterms:W3CDTF' }),
	textEl('dcterms:modified', now, { 'xsi:type': 'dcterms:W3CDTF' }),
	metadata.category && textEl('cp:category', metadata.category))
}
