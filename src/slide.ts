import { addChart, addConnector, addGroup, addImage, addMedia, addShape, addTable, addText, toBackground, toTableOptions, toTableRows } from './objects'
import { paginateTable, type TablePage } from './table/autopage'
import { countColumns, getTableMargins, getTableWidth } from './table/grid'
import type {
	BackgroundProps,
	ChartName,
	ChartOptions,
	ChartSeries,
	Color,
	ComboChart,
	ConnectorProps,
	GroupProps,
	ImageProps,
	MediaProps,
	MediaSource,
	PresLayout,
	Relation,
	ShapeName,
	ShapeProps,
	SlideBase,
	SlideLayout,
	SlideNumberProps,
	SlideObject,
	TableProps,
	TableRow,
	TextProps,
	TextPropsOptions,
	TransitionProps,
} from './types'
import { clone, within } from './utils/misc'
import { checkOptions } from './utils/options'
import { coordToEmu, EMU } from './utils/units'

export default class Slide implements SlideBase {
	// Internals
	readonly _name = ''
	readonly _rels: Relation[] = []
	readonly _objects: SlideObject[] = []
	_notes = ''
	/** Slides continuing the tables of this one */
	private readonly _continuations: Slide[] = []
	// What this slide looks like. A slide which continues another one looks the same, unless it is told otherwise
	private _background?: BackgroundProps
	private _ownBackgroundMedia?: MediaSource
	private _color?: Color
	private _hidden?: boolean
	private _slideNumber?: SlideNumberProps
	private _title?: string
	private _transition?: TransitionProps

	newAutoPagedSlides: readonly Slide[] = []

	constructor (
		readonly _presLayout: PresLayout,
		readonly _slideLayout: SlideLayout,
		/** Create a slide which comes after another one, and continues the tables of `origin` */
		private readonly _continue: (previous: Slide, origin: Slide) => Slide,
		readonly _getLabel: () => string,
		/** The slide of which this one continues the tables */
		private readonly _origin?: Slide
	) {}

	get background (): BackgroundProps | undefined {
		return this._background ?? this._origin?.background
	}

	set background (value: BackgroundProps | undefined) {
		const { background, media } = within(this._getLabel, () => toBackground(value, '`background`'))
		this._background = background
		this._ownBackgroundMedia = media
	}

	get _backgroundMedia (): MediaSource | undefined {
		return this._background ? this._ownBackgroundMedia : this._origin?._backgroundMedia
	}

	get color (): Color | undefined {
		return this._color ?? this._origin?.color
	}

	set color (color: Color | undefined) {
		this._color = color ?? undefined
	}

	get hidden (): boolean {
		return this._hidden ?? this._origin?.hidden ?? false
	}

	set hidden (hidden: boolean) {
		this._hidden = hidden === undefined || hidden === null ? undefined : !!hidden
	}

	get slideNumber (): SlideNumberProps | undefined {
		return this._slideNumber ?? this._origin?.slideNumber
	}

	set slideNumber (slideNumber: SlideNumberProps | undefined) {
		within(this._getLabel, () => checkOptions(slideNumber, 'SlideNumberProps', '`slideNumber`'))
		this._slideNumber = clone(slideNumber) ?? undefined
	}

	get title (): string | undefined {
		if (this._title !== undefined || !this._origin) return this._title
		// Titles tell slides apart, so the slides which continue a table are numbered
		const title = this._origin.title ?? this._origin._getTitleText()
		return title ? `${title} (${this._origin._continuations.indexOf(this) + 2})` : undefined
	}

	set title (title: string | undefined) {
		this._title = title === undefined || title === null ? undefined : String(title)
	}

	get transition (): TransitionProps | undefined {
		return this._transition ?? this._origin?.transition
	}

	set transition (transition: TransitionProps | undefined) {
		within(this._getLabel, () => checkOptions(transition, 'TransitionProps', '`transition`'))
		this._transition = clone(transition) ?? undefined
	}

	/** Text in the title placeholder of the slide master, if there is any */
	_getTitleText (): string | undefined {
		const placeholder = [...this._slideLayout._placeholders].find(([, { placeholderInfo }]) => placeholderInfo?.type === 'title')?.[0]
		const obj = placeholder === undefined ? undefined : this._objects.find(item => item.placeholder === placeholder)
		return obj?.type === 'text' ? (obj.runs ?? []).map(({ text }) => text).join(' ').trim() || undefined : undefined
	}

	addChart (type: ChartName, data: ChartSeries[], options?: ChartOptions): this
	addChart (charts: ComboChart[], options?: ChartOptions): this
	addChart (type: ChartName | ComboChart[], data?: ChartSeries[] | ChartOptions, options?: ChartOptions): this {
		addChart(this, type, data, options)
		return this
	}

	addConnector (options: ConnectorProps): this {
		addConnector(this, options)
		return this
	}

	addGroup (build: (slide: this) => void, options?: GroupProps): this {
		addGroup(this, build, options)
		return this
	}

	addImage (options: ImageProps): this {
		addImage(this, options)
		return this
	}

	addMedia (options: MediaProps): this {
		addMedia(this, options)
		return this
	}

	addNotes (notes: string): this {
		if (notes === undefined || notes === null) return this
		this._notes += (this._notes ? '\n' : '') + String(notes)
		return this
	}

	addShape (shapeName: ShapeName, options?: ShapeProps): this {
		addShape(this, shapeName, options)
		return this
	}

	addTable (rows: TableRow[], options?: TableProps): this {
		within(this._getLabel, () => {
			const opts = toTableOptions(options)
			const cells = toTableRows(rows)
			opts.headerRow ??= opts.autoPageRepeatHeader
			const [page, ...nextPages]: TablePage[] = opts.autoPage ? paginateTable(cells, opts, this._presLayout, this._slideLayout) : [{ rows: cells, options: opts }]
			addTable(this, page.rows, page.options, false, page.columnCount)

			// Tables next to each other continue on the same slides, while a table below another one needs slides of its own
			const isTaken = nextPages.some((next, idx) => this._continuations[idx]?.hasTableAt(next))
			const first = isTaken ? this._continuations.length : 0
			this.newAutoPagedSlides = nextPages.map(({ rows: nextRows, options: nextOptions }, idx) => {
				const position = first + idx
				const slide = this._continuations[position] ?? this._continue(this._continuations[position - 1] ?? this, this)
				this._continuations[position] = slide
				addTable(slide, nextRows, nextOptions, true, page.columnCount)
				return slide
			})
		})
		return this
	}

	/** Whether a table would be (partly) on top of one this slide already has, going by their left and right sides */
	private hasTableAt (table: TablePage): boolean {
		const getSides = ({ options, rows, columnCount }: TablePage): [left: number, right: number] => {
			const left = coordToEmu(options.x, 'X', this._presLayout, getTableMargins(options, this._slideLayout)[3])
			return [left, left + getTableWidth(options, this._presLayout, this._slideLayout, options.x, countColumns(rows, columnCount)) * EMU]
		}
		const [left, right] = getSides(table)
		return this._objects.some(obj => {
			if (obj.type !== 'table') return false
			const [otherLeft, otherRight] = getSides(obj)
			return left < otherRight && otherLeft < right
		})
	}

	addText (text: string | number | TextProps | TextProps[], options?: TextPropsOptions): this {
		addText(this, text, options)
		return this
	}
}
