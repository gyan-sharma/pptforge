/**
 * PPTForge: Create PowerPoint (pptx) presentations with JavaScript
 *
 * @license MIT - see the LICENSE file for copyright and permission notices
 */

import type JSZip from 'jszip'
import { version } from '../package.json'
import { AlignH, AlignV, ChartType, DEF_LAYOUT, DEF_MASTER_NAME, OutputType, PlaceholderType, SchemeColor, ShapeType } from './constants'
import { createPackage } from './export'
import { checkAccessibility, markDecorativeShapes } from './accessibility'
import { checkLayout } from './layout-check'
import type { MediaLoader } from './media'
import { addMasterObjects, toBackground } from './objects'
import Slide from './slide'
import { readHtmlTable, toColumnWidths } from './table/html'
import { getTableWidth } from './table/grid'
import type {
	AccessibilityIssue,
	AddSlideProps,
	LayoutIssue,
	LayoutProps,
	OutputByType,
	OutputTypeName,
	PresLayout,
	Section,
	SectionProps,
	SlideLayout,
	SlideMasterProps,
	TableToSlidesProps,
	ThemeProps,
	WriteBaseProps,
	WriteFileProps,
	WriteProps,
} from './types'
import { clone, closest, describe, getWarningHandler, hasOwn, isNodeRuntime, listNames, pinned, setWarningHandler, setWarningOwner, toNumber, toWarningHandler, warn, within, type WarningHandler } from './utils/misc'
import { checkOptions, toOptions } from './utils/options'
import { EMU } from './utils/units'

const MIME_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml.presentation'

/** @returns a language which files can hold, such as `fr-FR` */
function toLanguage (value: unknown): string {
	if (value === undefined || value === null || value === '') return 'en-US'
	const tag = typeof value === 'string' ? value.trim().replace(/_/g, '-') : ''
	if (/^[a-z]{2,3}(-[a-z0-9]{2,8})*$/i.test(tag)) return tag
	warn(`\`pptx.lang\` is not a language: ${describe(value)}. Use a code such as 'fr-FR'. Using 'en-US'`)
	return 'en-US'
}

export default class PPTForge {
	// Values for options, available on both the class (`PPTForge.ChartType.bar`) and its instances (`pptx.ChartType.bar`)
	static readonly AlignH = AlignH
	static readonly AlignV = AlignV
	static readonly ChartType = ChartType
	static readonly OutputType = OutputType
	static readonly PlaceholderType = PlaceholderType
	static readonly SchemeColor = SchemeColor
	static readonly ShapeType = ShapeType

	/** Called with every warning, instead of writing it to the console */
	static get onWarning (): ((message: string) => void) | null {
		return getWarningHandler() ?? null
	}

	static set onWarning (handler: ((message: string) => void) | null) {
		setWarningHandler(handler)
	}

	readonly AlignH = AlignH
	readonly AlignV = AlignV
	readonly ChartType = ChartType
	readonly OutputType = OutputType
	readonly PlaceholderType = PlaceholderType
	readonly SchemeColor = SchemeColor
	readonly ShapeType = ShapeType

	readonly version: string = version
	readonly slides: readonly Slide[]
	title = 'Presentation'
	subject = ''
	author = 'PPTForge'
	company = ''
	keywords = ''
	category = ''
	description = ''
	revision = '1'
	rtlMode = false
	firstSlideNumber = 1
	theme: ThemeProps = {}
	lang = 'en-US'
	decorativeShapes = false
	linkSchemes: string[] = ['http', 'https', 'mailto', 'tel']
	loadMedia: MediaLoader | null = null
	private _onWarning: WarningHandler | null = null

	private readonly _slides: Slide[] = []
	private readonly _sections: Section[] = []
	private readonly _slideLayouts: SlideLayout[] = []
	/** Available sizes (inches) */
	private readonly _layouts = new Map<string, LayoutProps>([
		['LAYOUT_4x3', { name: 'LAYOUT_4x3', width: 10, height: 7.5 }],
		['LAYOUT_16x9', { name: 'LAYOUT_16x9', width: 10, height: 5.625 }],
		['LAYOUT_16x10', { name: 'LAYOUT_16x10', width: 10, height: 6.25 }],
		['LAYOUT_WIDE', { name: 'LAYOUT_WIDE', width: 13 + 1 / 3, height: 7.5 }],
	])

	/** Current size, shared by all slides: always update this object instead of replacing it */
	private readonly _presLayout: PresLayout = { name: '', width: 0, height: 0 }

	constructor () {
		this.slides = this._slides
		this.layout = DEF_LAYOUT
		this._slideLayouts.push(this.createSlideLayout(DEF_MASTER_NAME))
	}

	/** Called with the warnings of this presentation, instead of the handler of all presentations */
	get onWarning (): WarningHandler | null {
		return this._onWarning
	}

	set onWarning (handler: WarningHandler | null) {
		this._onWarning = toWarningHandler(handler)
	}

	/** Report something about the presentation as a whole */
	private warn (message: string): void {
		pinned(this._onWarning, () => warn(message))
	}

	/** Report the options of a call which do not exist */
	private check (...args: Parameters<typeof checkOptions>): void {
		pinned(this._onWarning, () => checkOptions(...args))
	}

	get layout (): string {
		return this._presLayout.name
	}

	set layout (name: string) {
		const layout = this._layouts.get(name)
		if (!layout) {
			const hint = closest(String(name), this._layouts.keys())
			throw new Error(`Unknown layout: ${describe(name)}.${hint ? ` Did you mean "${hint}"?` : ''} Available layouts: ${[...this._layouts.keys()].join(', ')} (use \`defineLayout()\` to add more)`)
		}
		Object.assign(this._presLayout, { name, width: Math.round(layout.width * EMU), height: Math.round(layout.height * EMU) })
	}

	get presLayout (): LayoutProps {
		const { name, width, height } = this._presLayout
		return { name, width: width / EMU, height: height / EMU }
	}

	// Slides ==========================================================================================

	addSlide (props?: AddSlideProps | string): Slide {
		// The name of a slide master by itself is fine too
		const { masterName, sectionTitle, title } = typeof props === 'string' ? { masterName: props } as AddSlideProps : toOptions(props, 'addSlide()')
		this.check(props, 'AddSlideProps', 'addSlide()')

		let slideLayout = this._slideLayouts[0]
		if (masterName) {
			const found = this._slideLayouts.find(layout => layout._name === masterName)
			const names = this._slideLayouts.slice(1).map(layout => layout._name)
			if (found) slideLayout = found
			else this.warn(`addSlide(): there is no slide master with title "${masterName}" (${names.length > 0 ? `available: ${listNames(names)}` : 'use `defineSlideMaster()` to add one'}). Using the default one`)
		}

		const slide = this.createSlide(slideLayout)
		slide.title = title
		this._slides.push(slide)

		const section = this._sections.find(item => item.title === sectionTitle)
		if (sectionTitle && !section) {
			const titles = this._sections.filter(item => !item.isDefault).map(item => item.title)
			this.warn(`addSlide(): there is no section with title "${sectionTitle}" (${titles.length > 0 ? `available: ${listNames(titles)}` : 'use `addSection()` to add one'})`)
		}
		if (section) section.slides.push(slide)
		else if (this._sections.length > 0) this.getDefaultSection().slides.push(slide)
		return slide
	}

	private createSlide (slideLayout: SlideLayout, origin?: Slide): Slide {
		const slide: Slide = new Slide(this._presLayout, slideLayout, this.continueSlide, () => `Slide ${this.getOrderedSlides().indexOf(slide) + 1}`, origin)
		setWarningOwner(slide._getLabel, () => this._onWarning)
		return slide
	}

	/** Insert a slide after another one, using the same slide master and section. It looks like the slide it continues */
	private readonly continueSlide = (previous: Slide, origin: Slide): Slide => {
		const slide = this.createSlide(previous._slideLayout, origin)
		this._slides.splice(this._slides.indexOf(previous) + 1, 0, slide)
		const section = this._sections.find(item => item.slides.includes(previous))
		section?.slides.splice(section.slides.indexOf(previous) + 1, 0, slide)
		return slide
	}

	addSection (props: SectionProps): void {
		const example = 'Ex: `pptx.addSection({ title: \'Charts\' })`'
		const { title, order } = typeof props === 'string' ? { title: props } as SectionProps : toOptions(props, 'addSection()')
		this.check(props, 'SectionProps', 'addSection()')
		if (!title) throw new Error(`addSection() requires a \`title\`. ${example}`)
		if (this._sections.some(item => item.title === title && !item.isDefault)) this.warn(`addSection(): there already is a section with title "${title}". Slides are added to the first one`)

		// All slides have to be in a section, including the ones added before
		if (this._sections.length === 0 && this._slides.length > 0) this.getDefaultSection().slides.push(...this._slides)
		const position = Math.round(toNumber(order, 'order', [0, this._sections.length], this._sections.length))
		this._sections.splice(position, 0, { title: String(title), isDefault: false, slides: [] })
	}

	/** Get the section for slides which are added without one */
	private getDefaultSection (): Section {
		const last = this._sections[this._sections.length - 1]
		if (last?.isDefault) return last
		const section: Section = { title: `Default-${this._sections.filter(item => item.isDefault).length + 1}`, isDefault: true, slides: [] }
		this._sections.push(section)
		return section
	}

	defineLayout (props: LayoutProps): void {
		const example = 'Ex: `pptx.defineLayout({ name: \'A4\', width: 11.69, height: 8.27 })`'
		const { name, width, height } = toOptions(props, 'defineLayout()')
		this.check(props, 'LayoutProps', 'defineLayout()')
		if (!name) throw new Error(`defineLayout() requires a \`name\`. ${example}`)
		// PowerPoint does not open presentations outside of this range
		if (![width, height].every(size => Number(size) >= 1 && Number(size) <= 56)) throw new Error(`defineLayout() \`width\` and \`height\` should be 1 to 56 inches. ${example}`)
		this._layouts.set(String(name), { name: String(name), width: Number(width), height: Number(height) })
		// The layout in use follows its new size
		if (this._presLayout.name === String(name)) this.layout = String(name)
	}

	defineSlideMaster (props: SlideMasterProps): void {
		const { title, background, margin, objects, slideNumber } = toOptions(props, 'defineSlideMaster()')
		if (!title) throw new Error('defineSlideMaster() requires a `title`. Ex: `pptx.defineSlideMaster({ title: \'CONTENT\', background: { color: \'FFFFFF\' }, objects: [] })`')
		if (this._slideLayouts.some(layout => layout._name === title)) throw new Error(`defineSlideMaster(): there already is a slide master with title "${title}"`)

		const layout = this.createSlideLayout(String(title))
		within(layout._getLabel, () => {
			// NOTE: Objects are checked one by one, as each kind has its own options
			checkOptions({ ...props, objects: undefined }, 'SlideMasterProps', 'defineSlideMaster()')
			const { background: checked, media } = toBackground(background, 'defineSlideMaster() `background`')
			layout._margin = clone(margin)
			layout.slideNumber = clone(slideNumber)
			layout.background = checked
			layout._backgroundMedia = media
			addMasterObjects(layout, objects)
		})
		this._slideLayouts.push(layout)
	}

	/** NOTE: What users know as slide master is a slide layout of the one and only master in the file */
	private createSlideLayout (name: string): SlideLayout {
		const layout: SlideLayout = { _name: name, _rels: [], _objects: [], _presLayout: this._presLayout, _placeholders: new Map(), _getLabel: () => `Slide master "${name}"` }
		setWarningOwner(layout._getLabel, () => this._onWarning)
		return layout
	}

	tableToSlides (table: string | HTMLTableElement, props?: TableToSlidesProps): void {
		if (typeof document === 'undefined') {
			throw new Error('tableToSlides() reads a table from a web page, so it needs a browser. Without one, use `slide.addTable(rows, { autoPage: true })`')
		}
		this.check(props, 'TableToSlidesProps', 'tableToSlides()')
		const { addImage, addShape, addTable, addText, masterSlideName, ...options } = toOptions(props, 'tableToSlides()')
		const { rows, headerRows, columns } = readHtmlTable(table)
		const slide = this.addSlide({ masterName: masterSlideName })

		const width = getTableWidth(options, this._presLayout, slide._slideLayout)
		slide.addTable(rows, { headerRow: headerRows > 0, autoPageHeaderRows: headerRows, colW: toColumnWidths(columns, width), ...options, w: width, autoPage: options.autoPage ?? true })

		for (const item of [slide, ...slide.newAutoPagedSlides]) {
			if (addImage) item.addImage(addImage)
			if (addShape) item.addShape(addShape.shapeName, addShape.options)
			if (addTable) item.addTable(addTable.rows, addTable.options)
			if (addText) item.addText(addText.text, addText.options)
		}
	}

	checkAccessibility (): AccessibilityIssue[] {
		markDecorativeShapes(this.getOrderedSlides(), this._slideLayouts, this.decorativeShapes === true)
		return checkAccessibility(this.getOrderedSlides(), this._slideLayouts, this._sections, this.theme)
	}

	checkLayout (): LayoutIssue[] {
		markDecorativeShapes(this.getOrderedSlides(), this._slideLayouts, this.decorativeShapes === true)
		return checkLayout(this.getOrderedSlides(), this._slideLayouts)
	}

	/** PowerPoint shows slides by section, so this has to be their actual order too */
	private getOrderedSlides (): Slide[] {
		return this._sections.length > 0 ? this._sections.flatMap(section => section.slides) : this._slides
	}

	// Export ==========================================================================================

	async write<T extends OutputTypeName = 'blob'> (props?: WriteProps<T> | T): Promise<OutputByType[T]> {
		// The type by itself is fine too
		const { outputType, compression } = typeof props === 'string' ? { outputType: props } as WriteProps<T> : toOptions(props, 'write()')
		this.check(props, 'WriteProps', 'write()')
		const type = (outputType ?? 'blob') as T
		if (typeof type !== 'string' || !hasOwn(OutputType, type)) {
			throw new Error(`Unknown \`outputType\`: ${describe(type)} (options: ${Object.keys(OutputType).join(', ')}). Ex: \`await pptx.write({ outputType: 'nodebuffer' })\``)
		}
		const zip = await this.createZip()
		return await zip.generateAsync({ type, mimeType: MIME_TYPE, compression: compression === false ? 'STORE' : 'DEFLATE' }) as OutputByType[T]
	}

	async writeFile (props?: WriteFileProps | string): Promise<string> {
		// The name of the file by itself is fine too
		const { fileName = 'Presentation.pptx', compression } = typeof props === 'string' ? { fileName: props } as WriteFileProps : toOptions(props, 'writeFile()')
		this.check(props, 'WriteFileProps', 'writeFile()')
		if (typeof fileName !== 'string' || !fileName) throw new Error(`writeFile() \`fileName\` should be text, not ${describe(fileName)}. Ex: \`await pptx.writeFile({ fileName: 'report.pptx' })\``)
		const name = /\.pptx$/i.test(fileName) ? fileName : `${fileName}.pptx`

		if (isNodeRuntime()) {
			const data = await this.write({ outputType: 'nodebuffer', compression })
			// Dynamic import keeps `fs` out of browser builds (webpack cannot parse `node:` URLs, so it has to leave this one alone)
			const { writeFile } = await import(/* webpackIgnore: true */ 'node:fs/promises')
			await writeFile(name, data)
			return name
		}

		const url = URL.createObjectURL(await this.write({ compression }))
		const link = document.createElement('a')
		link.style.display = 'none'
		// SharePoint opens links by itself otherwise
		link.dataset.interception = 'off'
		link.href = url
		link.download = name
		document.body.append(link)
		link.click()
		// Firefox still needs the URL for a moment
		setTimeout(() => {
			URL.revokeObjectURL(url)
			link.remove()
		}, 1000)
		return name
	}

	async stream (props?: WriteBaseProps): Promise<ReadableStream<Uint8Array>> {
		const { compression } = toOptions(props, 'stream()')
		const zip = await this.createZip()
		const source = zip.generateInternalStream({ type: 'uint8array', compression: compression === false ? 'STORE' : 'DEFLATE' })
		return new ReadableStream<Uint8Array>({
			start (controller) {
				source
					.on('data', chunk => {
						controller.enqueue(chunk)
						// Wait for `pull()` when chunks are created faster than they are read
						if ((controller.desiredSize ?? 0) <= 0) source.pause()
					})
					.on('error', error => controller.error(error))
					.on('end', () => controller.close())
			},
			pull () {
				source.resume()
			},
			cancel () {
				source.pause()
			},
		})
	}

	private async createZip (): Promise<JSZip> {
		const { title, subject, author, company, keywords, category, description, revision } = this
		// NOTE: Files are loaded first, and by then another presentation may have set the handler of all presentations to its own
		const onWarning = this._onWarning ?? getWarningHandler() ?? 'console'
		markDecorativeShapes(this.getOrderedSlides(), this._slideLayouts, this.decorativeShapes === true)
		return await createPackage({
			metadata: { title, subject, author, company, keywords, category, description, revision },
			theme: this.theme,
			rtlMode: this.rtlMode,
			firstSlideNumber: this.firstSlideNumber,
			lang: pinned(onWarning, () => toLanguage(this.lang)),
			linkSchemes: Array.isArray(this.linkSchemes) ? this.linkSchemes : [],
			loadMedia: this.loadMedia,
			presLayout: this._presLayout,
			slides: this.getOrderedSlides(),
			layouts: this._slideLayouts,
			sections: this._sections,
		}, onWarning)
	}
}
