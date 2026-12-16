/**
 * Validates what users add to slides, and stores it in a form that is easy to export.
 * IMPORTANT: Options are copied before anything is changed, as users may share them between objects
 */

import { normalizeChart } from './chart/options'
import { DEF_SHAPE_LINE_COLOR } from './constants'
import { getDataType, getMediaKind, getMediaType, isDataUrl, PLAY_BUTTON } from './media'
import { SHAPE_NAMES } from './shapes'
import type {
	BackgroundProps,
	ChartName,
	ChartOptions,
	ChartSeries,
	ComboChart,
	ConnectorProps,
	GroupProps,
	HyperlinkProps,
	ImageProps,
	MediaProps,
	MediaSource,
	ObjectNameProps,
	PlaceholderTypeName,
	PositionProps,
	Relation,
	ShapeLineProps,
	ShapeName,
	ShapeProps,
	SlideBase,
	SlideLayout,
	SlideMasterObject,
	SlideObject,
	TableCell,
	TableProps,
	TableRow,
	TextProps,
	TextPropsOptions,
	TextRun,
	CellData,
	TableCellProps,
} from './types'
import { clone, closest, describe, inherit, isPlainObject, toNumber, warn, within } from './utils/misc'
import { checkOptions, checkTextItem, toOptions, type OptionsType } from './utils/options'
import { readSvgPath } from './utils/svg-path'
import { COORD_HINT, isCoord } from './utils/units'

/** Add to all warnings and errors of a task which slide they are about */
const scoped = <T>(slide: SlideBase, task: () => T): T => within(slide._getLabel, task)

/**
 * Check options, and copy them so changing them later has no effect on what has been added
 * @param where - what the options belong to. EX: `addText()`
 */
function prepare<T extends object> (options: T | null | undefined, type: OptionsType, where: string, reported = new Set<string>()): T {
	const source = toOptions(options, where)
	checkOptions(source, type, where, reported)
	const copy = clone(source) as T & PositionProps & { hyperlink?: HyperlinkProps | string }
	// `null` is how JSON says that there is no value
	for (const key of Object.keys(copy) as Array<keyof typeof copy>) if (copy[key] === null) Reflect.deleteProperty(copy, key)

	for (const key of ['x', 'y', 'w', 'h'] as const) {
		if (copy[key] !== undefined && !isCoord(copy[key])) throw new Error(`${where} \`${key}\` is not a position or size: ${describe(copy[key])}. ${COORD_HINT}`)
	}
	if ('hyperlink' in copy) copy.hyperlink = toHyperlink(copy.hyperlink)
	return copy
}

function toHyperlink (value: HyperlinkProps | string | undefined): HyperlinkProps | undefined {
	if (value === undefined || value === null) return undefined
	const hyperlink = typeof value === 'string' ? { url: value } : value
	if (!isPlainObject(hyperlink) || (!hyperlink.url && !hyperlink.slide && !hyperlink.action)) {
		throw new Error('`hyperlink` requires `url`, `slide` or `action`. Ex: `{ url: \'https://example.com\' }`')
	}
	if (hyperlink.url !== undefined && typeof hyperlink.url !== 'string') throw new Error(`\`hyperlink.url\` should be text, not ${describe(hyperlink.url)}`)
	if (hyperlink.slide !== undefined && hyperlink.slide !== null) {
		const number = Number(hyperlink.slide)
		if (!Number.isInteger(number) || number < 1) throw new Error(`\`hyperlink.slide\` should be the number of a slide (1 is the first), not ${describe(hyperlink.slide)}`)
		return { ...hyperlink, slide: number }
	}
	return hyperlink
}

/** @returns relationship id */
const addRelation = (slide: SlideBase, relation: Relation): number => slide._rels.push(relation)

/** Link an image to a slide, unless it already is */
function addImageRelation (slide: SlideBase, media: MediaSource): number {
	const existing = slide._rels.findIndex(rel => rel.type === 'image' && rel.media.source === media.source)
	return existing >= 0 ? existing + 1 : addRelation(slide, { type: 'image', media })
}

// Names ============================================================================================

const DEFAULT_NAMES = { chart: 'Chart', connector: 'Connector', group: 'Group', image: 'Image', media: 'Media', table: 'Table', text: 'Text' } as const

/** Number of objects of a type, including the ones in groups */
const countObjects = (objects: SlideObject[], type: SlideObject['type']): number =>
	objects.reduce((count, obj) => count + (obj.type === type ? 1 : 0) + (obj.type === 'group' ? countObjects(obj.children, type) : 0), 0)

function getObjectName (slide: SlideBase, type: SlideObject['type'], name: unknown, label: string = DEFAULT_NAMES[type]): string {
	if (name !== undefined && name !== null && name !== '') return String(name)
	return `${label} ${countObjects(slide._objects, type) + 1}`
}

/** What an object tells people who cannot see it */
function getDescription ({ altText, decorative }: ObjectNameProps = {}): { altText?: string, decorative?: boolean } {
	return { altText: decorative || altText === undefined || altText === null ? undefined : String(altText), decorative: decorative ? true : undefined }
}

// Text and shapes ==================================================================================

/**
 * Convert the text formats accepted by the API to a list of runs. Every line of a text becomes a run of its own
 * @param options - options of the text as a whole
 * @param where - what the text belongs to. Options which do not exist are only reported when this is known
 */
export function toTextRuns (text: unknown, options: TextPropsOptions | TableCellProps = {}, where?: string, reported?: Set<string>): TextRun[] {
	// A single `{ text, options }` is fine too
	const list = isPlainObject(text) ? [text] : text
	const items: TextProps[] = Array.isArray(list)
		? list.map(item => (isPlainObject(item) ? item : { text: item as TextProps['text'] }))
		// NOTE: Links use the color of the theme unless they have one of their own, which is the case here
		: [{ text: text as TextProps['text'], options: options.color ? { color: options.color } : {} }]

	return items.flatMap(item => {
		if (typeof item.text === 'object' && item.text !== null) {
			throw new Error(`${where ?? 'Text'}: \`text\` should be text or a number, not ${describe(item.text)}. Ex: [{ text: 'Hello ', options: { bold: true } }, { text: 'world' }]`)
		}
		if (where && reported) checkTextItem(item as Record<string, unknown>, 'TextProps', where, reported)
		const itemOptions = where ? prepare<TextPropsOptions>(item.options, 'TextPropsOptions', `${where} text \`options\``, reported) : clone(item.options ?? {})
		const lines = String(item.text ?? '').split(/\r\n|\r|\n/)
		// A line-break at the end only ends this line: what follows determines whether there is another one
		const endsWithBreak = lines.length > 1 && lines[lines.length - 1] === ''
		if (endsWithBreak) lines.pop()

		return lines.flatMap((line, idx) => {
			// A vertical tab is the line break within a paragraph of Word and PowerPoint, which text copied from them has
			const parts = line.split('\u000B')
			return parts.map((part, partIdx) => ({
				text: part,
				options: {
					...itemOptions,
					breakLine: partIdx === parts.length - 1 && (idx < lines.length - 1 || endsWithBreak || itemOptions.breakLine),
					softBreakBefore: partIdx > 0 || (idx === 0 && itemOptions.softBreakBefore),
				},
			}))
		})
	})
}

export function addText (slide: SlideBase, text: string | number | TextProps | TextProps[], options?: TextPropsOptions, where = 'addText()', type: OptionsType = 'TextPropsOptions'): void {
	scoped(slide, () => {
		const reported = new Set<string>()
		const opts = prepare<TextPropsOptions>(options, type, where, reported)
		if (opts.shape) opts.shape = toShapeName(opts.shape)
		if (opts.shape === 'line' || opts.line) opts.line = completeLine(opts.line)

		slide._objects.push({
			type: 'text',
			shape: opts.shape ?? 'rect',
			runs: toTextRuns(text, opts, where, reported),
			options: opts,
			placeholder: opts.placeholder,
			objectName: getObjectName(slide, 'text', opts.objectName),
			...getDescription(opts),
		})
	})
}

export function addShape (slide: SlideBase, shape: ShapeName, options?: ShapeProps, where = 'addShape()'): void {
	scoped(slide, () => {
		const shapeName = toShapeName(shape)
		const opts = prepare<ShapeProps>(options, 'ShapeProps', where)
		if (shapeName === 'line' || opts.line) opts.line = completeLine(opts.line)
		const hasPath = opts.svgPath !== undefined && opts.svgPath !== null
		if (shapeName === 'custGeom' && hasPath) {
			// A mistake in the drawing is found here, where the call is. Its size is not known before the file is created
			readSvgPath(opts.svgPath, opts.viewBox, { width: 1, height: 1 })
			if (opts.points) warn('`points` is ignored, as there is a `svgPath`')
		} else if (shapeName === 'custGeom' && (!Array.isArray(opts.points) || opts.points.length === 0)) {
			throw new Error(`${where}: a \`custGeom\` shape requires \`points\` or a \`svgPath\`. Ex: { points: [{ x: 0, y: 0 }, { x: 2, y: 1 }, { x: 0, y: 2 }, { close: true }] } or { svgPath: 'M 0 0 L 2 1 L 0 2 Z' }`)
		}

		slide._objects.push({
			type: 'text',
			shape: shapeName,
			runs: null,
			options: { ...opts, x: opts.x ?? 1, y: opts.y ?? 1, w: opts.w ?? 1, h: opts.h ?? 1 },
			objectName: getObjectName(slide, 'text', opts.objectName, 'Shape'),
			...getDescription(opts),
		})
	})
}

/** What people call the most common shapes, in lower case */
const SHAPE_ALIASES = new Map<string, ShapeName>([
	['rectangle', 'rect'], ['square', 'rect'], ['roundedrectangle', 'roundRect'], ['roundedrect', 'roundRect'], ['circle', 'ellipse'], ['oval', 'ellipse'],
	['arrow', 'rightArrow'], ['star', 'star5'], ['righttriangle', 'rtTriangle'], ['cylinder', 'can'], ['callout', 'wedgeRectCallout'],
])

function toShapeName (shape: unknown): ShapeName {
	if (SHAPE_NAMES.includes(shape as ShapeName)) return shape as ShapeName
	// The names of PowerPoint are picky about capitals, and not always what a shape is known as
	const lower = typeof shape === 'string' ? shape.toLowerCase().replace(/[\s_-]/g, '') : undefined
	const name = lower === undefined ? undefined : SHAPE_ALIASES.get(lower) ?? SHAPE_NAMES.find(item => item.toLowerCase() === lower)
	if (name) return name
	const hint = typeof shape === 'string' ? closest(shape, SHAPE_NAMES) : undefined
	throw new Error(`Unknown shape: ${describe(shape)}.${hint ? ` Did you mean "${hint}"?` : ''} Use one of \`pptx.ShapeType\`, such as \`pptx.ShapeType.rect\``)
}

/** Lines need a color to be visible. A color by itself is a line too */
function completeLine (line?: ShapeLineProps | string): ShapeLineProps {
	const props = typeof line === 'string' ? { color: line } : line ?? {}
	return inherit<ShapeLineProps>(props.gradient || props.pattern ? {} : { color: DEF_SHAPE_LINE_COLOR }, props)
}

// Images and media =================================================================================

/** Check `path` and `data`, and find out what kind of file it is */
function toMediaSource (where: string, { path, data }: { path?: string, data?: string }, kind: 'audio' | 'image' | 'video', extn?: string): MediaSource {
	if (!path && !data) throw new Error(`${where} requires either \`path\` or \`data\``)
	const extension = typeof extn === 'string' && extn ? `.${extn.replace(/^\./, '')}` : undefined
	if (data) return { source: data, ...getMediaType(kind, extension ?? getDataType(data, where)) }
	if (typeof path !== 'string') throw new Error(`${where} \`path\` should be text, not ${describe(path)}. Ex: { path: 'images/photo.png' }`)
	// Data in `path` is a common mistake, and easy to recognize
	if (isDataUrl(path) && /^data:/i.test(path)) return { source: path, ...getMediaType(kind, extension ?? getDataType(path, where)) }
	return { source: path, ...getMediaType(kind, extension ?? path) }
}

export function addImage (slide: SlideBase, options: ImageProps, where = 'addImage()'): void {
	scoped(slide, () => {
		// NOTE: `data` can be several megabytes, so leave it out of the copied options
		const { path, data, ...rest } = toOptions(options, where)
		const media = toMediaSource(where, { path, data }, 'image')
		const opts = prepare<ImageProps>(rest, 'ImageProps', where)
		if (opts.sizing && !['contain', 'cover', 'crop'].includes(opts.sizing?.type)) throw new Error(`${where} \`sizing.type\` should be \`contain\`, \`cover\` or \`crop\`. Ex: { sizing: { type: 'cover', w: 4, h: 3 } }`)
		if (opts.shape) opts.shape = toShapeName(opts.shape) as ImageProps['shape']
		if (opts.shape as ShapeName === 'custGeom') throw new Error(`${where} \`shape\` cannot be \`custGeom\``)
		if (opts.line) opts.line = completeLine(opts.line)

		slide._objects.push({
			type: 'image',
			relId: addImageRelation(slide, media),
			options: opts,
			placeholder: opts.placeholder,
			objectName: getObjectName(slide, 'image', opts.objectName),
			...getDescription(opts),
		})
	})
}

export function addMedia (slide: SlideBase, options: MediaProps, where = 'addMedia()'): void {
	scoped(slide, () => {
		const { path, data, cover, ...rest } = toOptions(options, where)
		const opts = prepare<MediaProps>(rest, 'MediaProps', where)
		const { link, extn, x, y, w, h } = opts
		// The image shown until the media plays: data, or a path like the ones of images
		const coverMedia = toMediaSource(`${where} \`cover\``, isDataUrl(cover ?? PLAY_BUTTON) ? { data: cover ?? PLAY_BUTTON } : { path: cover }, 'image')

		let type: MediaProps['type'] | undefined = opts.type
		if (type === undefined) {
			const hint = extn ? `.${extn}` : data ? getDataType(data, where) : typeof path === 'string' ? path : ''
			type = link && !path && !data ? 'online' : getMediaKind(hint)
			if (!type) throw new Error(`${where} requires a \`type\`, as it is not clear from the file name: \`audio\`, \`video\` or \`online\``)
		}
		const base = { type: 'media', mediaType: type, options: { x, y, w, h }, objectName: getObjectName(slide, 'media', opts.objectName), ...getDescription(opts) } as const

		if (type === 'online') {
			if (!link) throw new Error(`${where} requires \`link\` for online videos. Ex: { type: 'online', link: 'https://www.youtube.com/embed/[...]' }`)
			if (typeof link !== 'string' || !/^https?:\/\//i.test(link)) throw new Error(`${where} \`link\` should be the web address of a video (https://[...]), not ${describe(link)}`)
			const linkRelId = addRelation(slide, { type: 'onlineVideo', url: link })
			slide._objects.push({ ...base, linkRelId, coverRelId: addRelation(slide, { type: 'image', media: coverMedia }) })
		} else {
			if (type !== 'audio' && type !== 'video') throw new Error(`${where} \`type\` should be \`audio\`, \`video\` or \`online\`, not ${describe(type)}`)
			const media = toMediaSource(where, { path, data }, type, extn)
			// PowerPoint 2010 and later use the 2nd relationship, older versions the 1st one
			const linkRelId = addRelation(slide, { type, media })
			const mediaRelId = addRelation(slide, { type: 'media', media })
			slide._objects.push({ ...base, linkRelId, mediaRelId, coverRelId: addRelation(slide, { type: 'image', media: coverMedia }) })
		}
	})
}

// Charts ===========================================================================================

export function addChart (slide: SlideBase, type: ChartName | ComboChart[], data?: ChartSeries[] | ChartOptions, options?: ChartOptions, where = 'addChart()'): void {
	scoped(slide, () => {
		// The data of a combo chart is part of its first argument, so options usually are the 2nd one
		const source = Array.isArray(type) ? options ?? data as ChartOptions : options
		const opts = prepare<ChartOptions>(source, 'ChartOptions', where)
		const objectName = getObjectName(slide, 'chart', opts.objectName)
		const chart = within(`"${objectName}"`, () => normalizeChart(type, Array.isArray(type) ? undefined : data as ChartSeries[], opts, slide._presLayout))
		chart.name = objectName

		slide._objects.push({
			type: 'chart',
			relId: addRelation(slide, { type: 'chart', chart }),
			options: { x: opts.x, y: opts.y, w: opts.w, h: opts.h },
			placeholder: opts.placeholder,
			objectName,
			...getDescription(opts),
		})
	})
}

// Tables ===========================================================================================

/** A table larger than this is a mistake, and takes minutes to create */
const MAX_CELLS = 100000

/** Convert the cell formats accepted by the API to a single one */
export function toTableRows (rows: TableRow[], where = 'addTable()'): CellData[][] {
	if (!Array.isArray(rows) || rows.length === 0 || rows.some(row => !Array.isArray(row))) {
		throw new Error(`${where} requires an array of rows, which are arrays of cells. Ex: \`slide.addTable([['A1', 'B1'], ['A2', { text: 'B2', options: { bold: true } }]])\``)
	}
	if (rows.reduce((count, row) => count + row.length, 0) > MAX_CELLS) throw new Error(`${where}: a table cannot have more than ${MAX_CELLS} cells`)

	const reported = new Set<string>()
	return rows.map(row => row.map(cell => {
		// A number which is not one (the result of 0 / 0, or of a missing value) would be the text "NaN" on the slide
		if (typeof cell === 'number' && !Number.isFinite(cell) && !reported.has('not a number')) {
			reported.add('not a number')
			warn(`${where}: a cell is ${cell}, which is not a number. Such cells are left empty`)
		}
		const { text, options: cellOptions }: TableCell = isPlainObject(cell) ? cell : { text: typeof cell === 'number' && !Number.isFinite(cell) ? '' : cell ?? '' }
		if (isPlainObject(cell)) checkTextItem(cell, 'TableCell', `${where} cell`, reported)
		const opts = prepare<TableCellProps>(cellOptions, 'TableCellProps', `${where} cell \`options\``, reported)
		return { runs: toTextRuns(text, opts, `${where} cell`, reported), options: opts }
	}))
}

/** Check the options of a table. NOTE: Unlike other objects, tables are split over slides before they are added */
export const toTableOptions = (options: TableProps | undefined, where = 'addTable()'): TableProps => prepare<TableProps>(options, 'TableProps', where)

/** @param columnCount - number of columns of the whole table, when this is a part of it */
export function addTable (slide: SlideBase, rows: CellData[][], options: TableProps, isContinued = false, columnCount?: number): void {
	slide._objects.push({
		type: 'table',
		rows,
		options,
		isContinued,
		columnCount,
		placeholder: options.placeholder,
		objectName: getObjectName(slide, 'table', options.objectName),
		...getDescription(options),
	})
}

// Connectors =======================================================================================

const CONNECTOR_TYPES = ['straight', 'elbow', 'curved']
const CONNECTOR_SIDES = ['top', 'right', 'bottom', 'left']

export function addConnector (slide: SlideBase, options: ConnectorProps, where = 'addConnector()'): void {
	scoped(slide, () => {
		const opts = prepare<ConnectorProps>(options, 'ConnectorProps', where)
		for (const key of ['from', 'to'] as const) {
			const end = opts[key]
			const isPoint = isPlainObject(end) && isCoord(end.x) && isCoord(end.y)
			if (!isPoint && (typeof end !== 'string' || !end)) {
				throw new Error(`${where} \`${key}\` should be the \`objectName\` of an object, or a position. Ex: \`{ from: 'Plan', to: { x: 4, y: 2 } }\``)
			}
		}
		if (opts.type && !CONNECTOR_TYPES.includes(opts.type)) throw new Error(`${where} \`type\` should be one of: ${CONNECTOR_TYPES.join(', ')}`)
		for (const side of [opts.fromSide, opts.toSide]) {
			if (side && !CONNECTOR_SIDES.includes(side)) throw new Error(`${where} \`fromSide\` and \`toSide\` should be one of: ${CONNECTOR_SIDES.join(', ')}`)
		}

		slide._objects.push({
			type: 'connector',
			options: { ...opts, line: completeLine(opts.line) },
			objectName: getObjectName(slide, 'connector', opts.objectName),
			...getDescription(opts),
		})
	})
}

// Groups ===========================================================================================

/** Move everything added by `build` into a group */
export function addGroup<T extends SlideBase> (slide: T, build: (slide: T) => void, options?: GroupProps, where = 'addGroup()'): void {
	scoped(slide, () => {
		if (typeof build !== 'function') throw new Error(`${where} requires a function which adds the objects. Ex: \`slide.addGroup(group => group.addShape(…).addText(…))\``)
		const opts = prepare<GroupProps>(options, 'GroupProps', where)
		const objectName = getObjectName(slide, 'group', opts.objectName)
		const start = slide._objects.length
		let children: SlideObject[]
		try {
			build(slide)
		} finally {
			// Also when adding one of them fails, so the others do not end up on the slide itself
			children = slide._objects.splice(start)
		}

		if (children.some(obj => obj.type === 'table' || obj.placeholder)) throw new Error(`${where}: tables and placeholders cannot be part of a group`)
		if (children.length > 0) slide._objects.push({ type: 'group', children, rotate: toNumber(opts.rotate, 'rotate'), objectName, ...getDescription(opts) })
	})
}

// Slide masters ====================================================================================

const PLACEHOLDER_TYPES: PlaceholderTypeName[] = ['title', 'body', 'pic', 'chart', 'tbl', 'media']
/** Other names people use for them */
const PLACEHOLDER_ALIASES: Record<string, PlaceholderTypeName> = { image: 'pic', picture: 'pic', table: 'tbl', text: 'body' }

function toPlaceholderType (type: unknown): PlaceholderTypeName {
	if (PLACEHOLDER_TYPES.includes(type as PlaceholderTypeName)) return type as PlaceholderTypeName
	const alias = typeof type === 'string' ? new Map(Object.entries(PLACEHOLDER_ALIASES)).get(type.toLowerCase()) : undefined
	if (alias) return alias
	throw new Error(`defineSlideMaster(): unknown placeholder \`type\`: ${describe(type)}. Use one of \`pptx.PlaceholderType\`: ${PLACEHOLDER_TYPES.join(', ')}`)
}

export function addMasterObjects (layout: SlideLayout, objects: SlideMasterObject[] = []): void {
	const where = 'defineSlideMaster()'
	if (!Array.isArray(objects)) throw new Error(`${where} \`objects\` should be an array. Ex: [{ text: { text: 'Confidential', options: { x: 0.5, y: 5.1 } } }]`)

	objects.forEach((object, idx) => scoped(layout, () => {
		if (!isPlainObject(object)) throw new Error(`${where}: object ${idx + 1} should be an object such as \`{ text: { text: 'Hello', options: { x: 1, y: 1 } } }\`, not ${describe(object)}`)

		if ('chart' in object) addChart(layout, object.chart.type, object.chart.data, object.chart.options, `${where} \`chart\``)
		else if ('image' in object) addImage(layout, object.image, `${where} \`image\``)
		else if ('line' in object) addShape(layout, 'line', object.line, `${where} \`line\``)
		else if ('rect' in object) addShape(layout, 'rect', object.rect, `${where} \`rect\``)
		else if ('shape' in object) addShape(layout, object.shape.type, object.shape.options, `${where} \`shape\``)
		else if ('text' in object) {
			const text = object.text.text
			addText(layout, Array.isArray(text) || isPlainObject(text) ? text : [{ text }], object.text.options, `${where} \`text\``)
		} else if ('placeholder' in object) {
			const { name, type, ...options } = toOptions(object.placeholder.options, `${where} \`placeholder\``)
			const text = object.placeholder.text
			if (!name) throw new Error(`${where}: placeholders require a \`name\`. Ex: { placeholder: { options: { name: 'body', type: 'body', x: 0.5, y: 1.2, w: 9, h: 3.5 }, text: 'Click to add text' } }`)
			if (layout._placeholders.has(name)) throw new Error(`${where}: there already is a placeholder named "${name}"`)
			const placeholderType = type === undefined || type === null ? undefined : toPlaceholderType(type)
			// NOTE: `name` and `type` are checked here, the other options are the ones of a text
			addText(layout, text ?? '', { ...options, objectName: options.objectName ?? name }, `${where} \`placeholder\``)

			const placeholder = layout._objects[layout._objects.length - 1]
			if (placeholder.type !== 'text') return
			placeholder.placeholderInfo = { name, type: placeholderType as PlaceholderTypeName, idx: 100 + idx, hasPrompt: !!text }
			layout._placeholders.set(name, placeholder)
		} else {
			const key = Object.keys(object)[0]
			const hint = key ? closest(key, ['chart', 'image', 'line', 'rect', 'shape', 'text', 'placeholder']) : undefined
			throw new Error(`${where}: unknown object: "${Object.keys(object).join(', ')}".${hint ? ` Did you mean \`${hint}\`?` : ''} Use one of: chart, image, line, rect, shape, text, placeholder`)
		}
	}))
}

// Backgrounds ======================================================================================

/** Check a background, and find the image it uses (if any) */
export function toBackground (value: BackgroundProps | string | null | undefined, where: string): { background?: BackgroundProps, media?: MediaSource } {
	if (value === undefined || value === null) return {}
	// A color by itself is a background too
	const { path, data, ...rest } = typeof value === 'string' ? { color: value } as BackgroundProps : toOptions(value, where)
	const background = prepare<BackgroundProps>(rest, 'BackgroundProps', where)
	return {
		// NOTE: `data` is kept as it was given, as it can be several megabytes
		background: { ...background, ...(path === undefined ? {} : { path }), ...(data === undefined ? {} : { data }) },
		media: path || data ? toMediaSource(where, { path, data }, 'image') : undefined,
	}
}
