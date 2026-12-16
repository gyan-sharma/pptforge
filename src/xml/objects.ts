/** Creates the XML of everything that can be on a slide */

import { estimateTextHeight } from '../table/autopage'
import { getTableMargins } from '../table/grid'
import type { ChartObject, GroupObject, HyperlinkProps, ImageObject, MediaObject, PositionProps, ShapeName, ShapePoint, ShapeProps, SlideObject, TableObject, TextObject, TextPropsOptions, TextRun } from '../types'
import { DEF_TEXT_SHADOW, fillXml, lineXml, shadowXml } from '../utils/color'
import { closest, describe, isPlainObject, listNames, toNumber, warn, within } from '../utils/misc'
import { coordToEmu, degreesToXml, EMU, isCoord, percentToXml, toSides, wrapDegrees } from '../utils/units'
import { readSvgPath } from '../utils/svg-path'
import { el, NS } from '../utils/xml'
import { createConnector } from './connector'
import { addSvgRelation, hyperlinkXml, mediaShapeId, rotatePoint, type Box, type Frame, type XmlContext } from './context'
import { tableXml } from './table'
import { bodyPropsXml, emptyParagraphXml, listStyleXml, paragraphsXml } from './text'

/** `frame` tells how a picture is turned and mirrored within its box, on top of what was asked for */
interface ObjectXml { xml: string, box: Box, frame?: Frame }

const hasPosition = ({ x, y, w, h }: PositionProps): boolean => [x, y, w, h].some(value => value !== undefined && value !== null)

/**
 * Position of an object. Anything missing comes from its placeholder (if any), and then from the defaults (inches)
 * @param mirror - is told whether the width or height is negative, which is how a line says that it goes left or up
 */
function getBox (ctx: XmlContext, options: PositionProps, placeholder: TextObject | undefined, defaults: { x: number, y: number, w: PositionProps['w'], h: number }, mirror?: { flipH: boolean, flipV: boolean }): Box {
	const layout = ctx.slide._presLayout
	const inherited = placeholder?.options ?? {}
	const get = (key: 'x' | 'y' | 'w' | 'h'): number => coordToEmu(options[key] ?? inherited[key] ?? defaults[key], key === 'x' || key === 'w' ? 'X' : 'Y', layout)
	const box = { x: get('x'), y: get('y'), w: get('w'), h: get('h') }
	// IMPORTANT: Files with a negative size do not open
	if (mirror) Object.assign(mirror, { flipH: box.w < 0, flipV: box.h < 0 })
	if (box.w < 0) Object.assign(box, { x: box.x + box.w, w: -box.w })
	if (box.h < 0) Object.assign(box, { y: box.y + box.h, h: -box.h })
	return box
}

function getPlaceholder (ctx: XmlContext, name: string | undefined): TextObject | undefined {
	if (!name) return undefined
	const placeholders = ctx.slide._slideLayout?._placeholders
	const placeholder = placeholders?.get(name)
	if (!placeholder) {
		const names = [...placeholders?.keys() ?? []]
		const hint = closest(String(name), names)
		warn(`Unknown placeholder: "${name}"${hint ? `. Did you mean "${hint}"?` : ''} (${names.length > 0 ? `available: ${listNames(names)}` : 'the slide master has none: add `masterName` to `addSlide()`'})`)
	}
	return placeholder
}

function placeholderXml (placeholder: TextObject | undefined, isLayout = false): string {
	const info = placeholder?.placeholderInfo
	return info ? el('p:ph', { type: info.type, idx: info.idx, hasCustomPrompt: (isLayout && info.hasPrompt) || undefined }) : ''
}

/** Create `p:cNvPr`, which identifies and describes an object */
function identityXml (ctx: XmlContext, id: number, obj: SlideObject, options: { hyperlink?: HyperlinkProps, isMedia?: boolean } = {}): string {
	return el('p:cNvPr', { id, name: obj.objectName, descr: obj.altText },
		options.isMedia && '<a:hlinkClick r:id="" action="ppaction://media"/>',
		hyperlinkXml(ctx, options.hyperlink),
		obj.decorative && el('a:extLst', null, el('a:ext', { uri: '{C183D7F6-B498-43B3-948B-1728B52AA6E4}' }, el('adec:decorative', { 'xmlns:adec': NS.adec, val: 1 }))))
}

export function transformXml (tag: 'a:xfrm' | 'p:xfrm', box: Box, options: { flipH?: boolean, flipV?: boolean, rotate?: number } = {}): string {
	// Apps write angles from 0 to 360 degrees, so that is what they are sure to read
	const rotate = wrapDegrees(toNumber(options.rotate, 'rotate') ?? 0)
	return el(tag, { rot: rotate ? degreesToXml(rotate) : undefined, flipH: options.flipH ? true : undefined, flipV: options.flipV ? true : undefined },
		el('a:off', { x: box.x, y: box.y }), el('a:ext', { cx: box.w, cy: box.h }))
}

/** Create a list of objects, in their original order */
export function objectsXml (ctx: XmlContext, objects: SlideObject[]): ObjectXml[] {
	return finishObjects(objects, objects.map(obj => prepareObject(ctx, obj)))
}

/**
 * Create an object, or at least find out where it is.
 * Connectors need the position of other objects, including the ones added later and the ones in groups.
 * That is why they are created last, and groups (which can have connectors) wait for them
 * @returns creates what is left
 */
function prepareObject (ctx: XmlContext, obj: SlideObject): () => ObjectXml {
	const create = <T extends SlideObject>(item: T, id: number, task: (id: number, item: T) => ObjectXml): ObjectXml => {
		const result = within(`"${item.objectName}"`, () => task(id, item))
		if (ctx.placed.has(item.objectName)) ctx.duplicates.add(item.objectName)
		else ctx.placed.set(item.objectName, { id, box: result.box, obj: item, rotate: getRotation(item), frame: result.frame })
		return result
	}

	if (obj.type === 'connector') return () => create(obj, ctx.nextShapeId(), (id, item) => createConnector(ctx, item, identityXml(ctx, id, item)))
	if (obj.type === 'group') {
		const id = ctx.nextShapeId()
		const children = obj.children.map(child => prepareObject(ctx, child))
		return () => create(obj, id, (_, item) => createGroup(ctx, id, item, finishObjects(item.children, children)))
	}
	const result = create(obj, obj.type === 'media' ? mediaShapeId(obj.linkRelId) : ctx.nextShapeId(), (id, item) => {
		switch (item.type) {
			case 'chart': return createChart(ctx, id, item)
			case 'image': return createImage(ctx, id, item)
			case 'media': return createMedia(ctx, id, item)
			case 'table': return createTable(ctx, id, item)
			case 'text': return createShape(ctx, id, item)
		}
	})
	return () => result
}

/** Create what `prepareObject()` left for later: first groups, as connectors can be attached to them */
function finishObjects (objects: SlideObject[], pending: Array<() => ObjectXml>): ObjectXml[] {
	const results: ObjectXml[] = []
	objects.forEach((obj, idx) => {
		if (obj.type !== 'connector') results[idx] = pending[idx]()
	})
	objects.forEach((obj, idx) => {
		if (obj.type === 'connector') results[idx] = pending[idx]()
	})
	return results
}

function getRotation (obj: SlideObject): number {
	const rotate = obj.type === 'group' ? obj.rotate : obj.type === 'text' || obj.type === 'image' ? obj.options.rotate : 0
	return Number.isFinite(Number(rotate)) ? Number(rotate) : 0
}

// Text and shapes ==================================================================================

function createShape (ctx: XmlContext, id: number, obj: TextObject): ObjectXml {
	const { options: opts, runs, shape } = obj
	const isLayout = !!obj.placeholderInfo
	const placeholder = isLayout ? obj : getPlaceholder(ctx, obj.placeholder)
	const isLine = shape === 'line' || /Connector\d$/.test(shape)
	const mirror = { flipH: false, flipV: false }
	// A line from right to left, or from bottom to top, is the mirror image of one which goes the usual way.
	// Other shapes are the same shape wherever their size is measured from: mirrored text would be upside down
	const box = getBox(ctx, opts, placeholder, { x: 0, y: 0, w: '75%', h: isLine ? 0 : 0.3 }, isLine ? mirror : undefined)
	const transform = { rotate: opts.rotate, flipH: !!opts.flipH !== mirror.flipH, flipV: !!opts.flipV !== mirror.flipV }
	// Placeholders on a slide inherit their look from the slide layout
	const isInherited = !!placeholder && !isLayout

	// A link belongs to the text, unless there is a shape to click on
	const isButton = runs === null || !!opts.shape
	const textOptions = isButton ? { ...opts, hyperlink: undefined } : opts

	const xml = el('p:sp', null,
		el('p:nvSpPr', null,
			identityXml(ctx, id, obj, { hyperlink: isButton ? opts.hyperlink : undefined }),
			el('p:cNvSpPr', { txBox: (!placeholder && runs !== null && (opts.isTextBox ?? !opts.shape)) || undefined }, placeholder && '<a:spLocks noGrp="1"/>'),
			el('p:nvPr', null, placeholderXml(placeholder, isLayout))),
		el('p:spPr', null,
			(!isInherited || hasPosition(opts) || opts.rotate || opts.flipH || opts.flipV) && transformXml('a:xfrm', box, transform),
			(!isInherited || opts.shape) && geometryXml(shape, opts, box),
			opts.fill ? fillXml(opts.fill) : !isInherited && '<a:noFill/>',
			opts.line && lineXml(opts.line),
			opts.shadow && shadowXml(opts.shadow, DEF_TEXT_SHADOW)),
		runs && el('p:txBody', null,
			bodyPropsXml(opts, !!placeholder, opts.fit === 'shrink' && !placeholder ? getFontScale(runs, opts, box) : 1),
			isLayout ? listStyleXml(ctx, opts) : '<a:lstStyle/>',
			paragraphsXml(ctx, runs, isLayout ? {} : { ...textOptions, color: opts.color ?? (placeholder ? undefined : ctx.slide.color) })))
	return { xml, box }
}

/** Default space between the edge of a text box and its text (points) */
export const TEXT_MARGIN: [number, number, number, number] = [3.6, 7.2, 3.6, 7.2]
/** Font size of text without one (points) */
export const TEXT_FONT_SIZE = 18

/**
 * Estimate how much smaller text has to be to fit its box
 * @returns 1 when it fits, down to 0.25
 */
function getFontScale (runs: TextRun[], opts: TextPropsOptions, box: Box): number {
	const [top, right, bottom, left] = toSides(opts.margin, TEXT_MARGIN).map(points => points / 72)
	const [width, height] = [box.w / EMU - left - right, box.h / EMU - top - bottom]
	// Sideways text is measured the other way around, which is not worth an estimate
	if (!(width > 0 && height > 0) || (opts.vert && opts.vert !== 'horz') || opts.wrap === false) return 1
	for (let percent = 100; percent > 25; percent -= 5) {
		if (estimateTextHeight(runs, opts, width, TEXT_FONT_SIZE, percent / 100) <= height) return percent / 100
	}
	return 0.25
}

/**
 * Shapes with corners which `rectRadius` makes round, and the name of the value which does so.
 * PowerPoint asks to repair a file in which a shape with two values has only one of them, so the second one comes along with its default
 */
const ROUND_GUIDES = new Map<ShapeName, [name: string, second?: number]>([['roundRect', ['adj']], ['round1Rect', ['adj']], ['plaque', ['adj']], ['round2SameRect', ['adj1', 0]], ['round2DiagRect', ['adj1', 0]], ['snipRoundRect', ['adj1', 16667]]])
/** Shapes which are part of a circle, from one angle to another */
const ARC_SHAPES: ShapeName[] = ['arc', 'blockArc', 'chord', 'pie']

function geometryXml (shape: ShapeName, options: ShapeProps, box: Box): string {
	const hasPath = options.svgPath !== undefined && options.svgPath !== null
	if (shape === 'custGeom') return customGeometryXml(hasPath ? readSvgPath(options.svgPath, options.viewBox, { width: box.w / EMU, height: box.h / EMU }) : options.points ?? [], box)
	if (hasPath) warn(`\`svgPath\` has no effect on the shape \`${shape}\`. Use it with \`custGeom\``)

	const radius = toNumber(options.rectRadius, 'rectRadius', [0, 1000])
	// A rectangle with round corners is a shape of its own
	const preset = shape === 'rect' && radius ? 'roundRect' : shape
	const guides: Array<[name: string, value: number]> = []

	const roundGuide = ROUND_GUIDES.get(preset)
	if (radius && roundGuide) {
		const [name, second] = roundGuide
		guides.push([name, Math.min(50000, Math.round((radius * EMU * 100000) / Math.max(1, Math.min(box.w, box.h))))])
		if (second !== undefined) guides.push(['adj2', second])
	}
	else if (radius) warn(`\`rectRadius\` has no effect on the shape \`${shape}\`. Use it with: rect, ${[...ROUND_GUIDES.keys()].join(', ')}`)

	const { angleRange, arcThicknessRatio } = options
	const hasThickness = preset === 'blockArc' && arcThicknessRatio !== undefined && arcThicknessRatio !== null
	if ((angleRange !== undefined && angleRange !== null) || hasThickness) {
		// Without angles, a `blockArc` is the upper half of a circle
		const angles = Array.isArray(angleRange) ? angleRange.map(Number) : hasThickness && (angleRange === undefined || angleRange === null) ? [180, 0] : []
		if (!ARC_SHAPES.includes(preset)) warn(`\`angleRange\` has no effect on the shape \`${shape}\`. Use it with: ${ARC_SHAPES.join(', ')}`)
		else if (angles.length !== 2 || !angles.every(Number.isFinite)) warn(`\`angleRange\` should be two angles in degrees, such as [270, 0], not ${describe(angleRange)}. It is ignored`)
		else {
			guides.push(['adj1', degreesToXml(wrapDegrees(angles[0]))], ['adj2', degreesToXml(wrapDegrees(angles[1]))])
			if (hasThickness) guides.push(['adj3', Math.round(toNumber(arcThicknessRatio, 'arcThicknessRatio', [0, 1], 0.5) * 50000)])
		}
	}
	return el('a:prstGeom', { prst: preset }, el('a:avLst', null, guides.map(([name, value]) => el('a:gd', { name, fmla: `val ${value}` }))))
}

/** Create the outline of a shape from points, which are relative to the top left corner of the shape */
function customGeometryXml (points: ShapePoint[], box: Box): string {
	const size = { width: box.w, height: box.h }
	if (!Array.isArray(points)) throw new Error(`\`points\` should be an array of points, not ${describe(points)}`)

	const path = points.map((point, idx) => {
		const at = (value: unknown, axis: 'X' | 'Y'): number => {
			if (!isCoord(value)) throw new Error(`\`points[${idx}]\` has an invalid position: ${describe(value)}. Use inches from the top left corner of the shape (1.5), or a percentage of its size ('50%')`)
			return coordToEmu(value, axis, size)
		}
		const pointXml = (x: unknown, y: unknown): string => el('a:pt', { x: at(x, 'X'), y: at(y, 'Y') })

		if (!isPlainObject(point)) throw new Error(`\`points[${idx}]\` should be an object such as { x: 1, y: 2 } or { close: true }, not ${describe(point)}`)
		if ('close' in point) return '<a:close/>'
		const end = pointXml(point.x, point.y)
		if (!('curve' in point) || !point.curve) return el(('moveTo' in point && point.moveTo) || idx === 0 ? 'a:moveTo' : 'a:lnTo', null, end)

		const { curve } = point
		switch (curve.type) {
			case 'arc': return el('a:arcTo', { wR: at(curve.wR, 'X'), hR: at(curve.hR, 'Y'), stAng: degreesToXml(curve.stAng), swAng: degreesToXml(curve.swAng) })
			case 'cubic': return el('a:cubicBezTo', null, pointXml(curve.x1, curve.y1), pointXml(curve.x2, curve.y2), end)
			case 'quadratic': return el('a:quadBezTo', null, pointXml(curve.x1, curve.y1), end)
			default: throw new Error(`\`points[${idx}]\` has an unknown kind of curve: ${describe((curve as { type?: unknown }).type)} (options: arc, cubic, quadratic)`)
		}
	})
	return el('a:custGeom', null, '<a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/>',
		el('a:pathLst', null, el('a:path', { w: Math.max(1, box.w), h: Math.max(1, box.h) }, path)))
}

/** Placeholders without content need to be on the slide, otherwise PowerPoint does not show their prompt */
export function emptyPlaceholderXml (ctx: XmlContext, placeholder: TextObject): string {
	const isText = ['body', 'title'].includes(placeholder.placeholderInfo?.type ?? '')
	return el('p:sp', null,
		el('p:nvSpPr', null,
			identityXml(ctx, ctx.nextShapeId(), { ...placeholder, altText: undefined }),
			'<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>',
			el('p:nvPr', null, placeholderXml(placeholder))),
		'<p:spPr/>',
		isText && el('p:txBody', null, '<a:bodyPr/><a:lstStyle/>', emptyParagraphXml(ctx)))
}

/**
 * Create the title of a slide which has no place for one. It is above the slide, so only screen readers and the outline show it.
 * NOTE: PowerPoint does the same for "Add Hidden Slide Title"
 */
export function hiddenTitleXml (ctx: XmlContext, title: string): string {
	const height = EMU / 2
	return el('p:sp', null,
		el('p:nvSpPr', null,
			el('p:cNvPr', { id: ctx.nextShapeId(), name: 'Title' }),
			'<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>',
			'<p:nvPr><p:ph type="title"/></p:nvPr>'),
		el('p:spPr', null, transformXml('a:xfrm', { x: 0, y: -height * 1.5, w: ctx.slide._presLayout.width, h: height }), '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'),
		el('p:txBody', null, bodyPropsXml({}, false), '<a:lstStyle/>', paragraphsXml(ctx, [{ text: title, options: {} }], { fontSize: 18 })))
}

// Images and media =================================================================================

/** Pixels per inch, for images without a size */
const PPI = 96
/** Part of an image to leave out on its left, top, right and bottom side (0-1) */
type Crop = [left: number, top: number, right: number, bottom: number]

/**
 * How to show a photo the way it was taken, by its EXIF orientation: mirror it, and then turn it (degrees, clockwise).
 * `sides` tells which side people see (left, top, right, bottom as 0-3) for each side of the file
 */
const ORIENTATIONS = new Map<number, { rotate: number, flipH?: boolean, flipV?: boolean, sides: [number, number, number, number] }>([
	[2, { rotate: 0, flipH: true, sides: [2, 1, 0, 3] }],
	[3, { rotate: 180, sides: [2, 3, 0, 1] }],
	[4, { rotate: 0, flipV: true, sides: [0, 3, 2, 1] }],
	[5, { rotate: 90, flipV: true, sides: [1, 0, 3, 2] }],
	[6, { rotate: 90, sides: [1, 2, 3, 0] }],
	[7, { rotate: 270, flipV: true, sides: [3, 2, 1, 0] }],
	[8, { rotate: 270, sides: [3, 0, 1, 2] }],
])

/** Shapes which look the same after a quarter turn and in a mirror, apart from their size */
const UPRIGHT_SHAPES: ShapeName[] = ['rect', 'roundRect', 'ellipse']

export const cropXml = (crop: Crop | undefined): string => (crop ? el('a:srcRect', { l: percentToXml(crop[0] * 100), t: percentToXml(crop[1] * 100), r: percentToXml(crop[2] * 100), b: percentToXml(crop[3] * 100) }) : '')

function createImage (ctx: XmlContext, id: number, obj: ImageObject): ObjectXml {
	const { options: opts, relId } = obj
	const layout = ctx.slide._presLayout
	const rel = ctx.rels[relId - 1]
	const file = 'media' in rel ? ctx.media.get(rel.media) : undefined
	const placeholder = getPlaceholder(ctx, obj.placeholder)
	// NOTE: Apps disagree on turning photos by themselves, so the file no longer asks for it and the slide does it instead
	let turn = ORIENTATIONS.get(file?.orientation ?? 1)
	const shape = opts.shape ?? (opts.rounding ? 'ellipse' : 'rect')
	if (turn && !UPRIGHT_SHAPES.includes(shape)) {
		// The shape is turned together with the photo, which only goes unnoticed for shapes without a direction
		warn(`The image is a photo which is stored on its side, and with the shape \`${shape}\` that is how it is shown. Save it again with an image editor to turn it, or use \`rect\`, \`roundRect\` or \`ellipse\``)
		turn = undefined
	}
	const isSideways = !!turn && turn.rotate % 180 !== 0

	// The image as people see it, in EMU
	const pixels = file?.width && file.height ? (isSideways ? [file.height, file.width] : [file.width, file.height]) : undefined
	const natural = pixels && { w: (pixels[0] / PPI) * EMU, h: (pixels[1] / PPI) * EMU }
	const [w, h] = [opts.w ?? placeholder?.options.w, opts.h ?? placeholder?.options.h]
	const size = { w: Math.abs(coordToEmu(w, 'X', layout, 1)), h: Math.abs(coordToEmu(h, 'Y', layout, 1)) }
	if (natural && (w === undefined || h === undefined)) {
		const scale = w !== undefined ? size.w / natural.w : h !== undefined ? size.h / natural.h : Math.min(1, layout.width / natural.w, layout.height / natural.h)
		if (w === undefined) size.w = Math.round(natural.w * scale)
		if (h === undefined) size.h = Math.round(natural.h * scale)
	}

	const box = { ...getBox(ctx, opts, placeholder, { x: 0, y: 0, w: 1, h: 1 }), ...size }
	// An image fills its placeholder, like it does in PowerPoint. Stretching would change its proportions
	const sizing = opts.sizing ?? (placeholder && opts.w === undefined && opts.h === undefined ? { type: 'cover' as const } : undefined)
	const visible = sizing ? applySizing(ctx, sizing, box, natural) : undefined
	const crop = visible && turn ? turn.sides.map(side => visible[side]) as Crop : visible
	// Apps which support SVG show the original instead of its fallback
	const svg = file?.svg && svgBlipXml(ctx, relId)

	// The frame of a photo lying on its side is turned as well, around the center of where the photo ends up
	const frame = isSideways ? { x: box.x + Math.round((box.w - box.h) / 2), y: box.y + Math.round((box.h - box.w) / 2), w: box.h, h: box.w } : box
	const isMirrored = !!opts.flipH !== !!opts.flipV
	const transform = {
		rotate: (toNumber(opts.rotate, 'rotate') ?? 0) + (turn ? (isMirrored ? -turn.rotate : turn.rotate) : 0),
		flipH: !!opts.flipH !== !!turn?.flipH,
		flipV: !!opts.flipV !== !!turn?.flipV,
	}
	const transparency = toNumber(opts.transparency, 'transparency', [0, 100])

	const xml = el('p:pic', null,
		el('p:nvPicPr', null,
			identityXml(ctx, id, obj, { hyperlink: opts.hyperlink }),
			el('p:cNvPicPr', null, el('a:picLocks', { noGrp: placeholder ? 1 : undefined, noChangeAspect: 1 })),
			el('p:nvPr', null, placeholderXml(placeholder))),
		el('p:blipFill', null,
			el('a:blip', { 'r:embed': `rId${relId}` }, !!transparency && el('a:alphaModFix', { amt: percentToXml(100 - transparency) }), svg),
			cropXml(crop),
			'<a:stretch><a:fillRect/></a:stretch>'),
		el('p:spPr', null,
			transformXml('a:xfrm', frame, transform),
			geometryXml(shape, { rectRadius: opts.rectRadius }, frame),
			opts.line && lineXml(opts.line),
			opts.shadow && shadowXml(opts.shadow, DEF_TEXT_SHADOW)))
	return { xml, box, frame: { rotate: turn ? transform.rotate - (toNumber(opts.rotate, 'rotate') ?? 0) : 0, flipH: transform.flipH, flipV: transform.flipV } }
}

/** Refer to the original of an SVG image, next to the PNG which other apps show */
export function svgBlipXml (ctx: XmlContext, fallbackRelId: number): string {
	return el('a:extLst', null, el('a:ext', { uri: '{96DAC541-7B7A-43D3-8B79-37D633B846F1}' },
		el('asvg:svgBlip', { 'xmlns:asvg': 'http://schemas.microsoft.com/office/drawing/2016/SVG/main', 'r:embed': `rId${addSvgRelation(ctx, fallbackRelId)}` })))
}

/** Part of an image to leave out, so what is left has the proportions of a box */
export function getCoverCrop (box: { w: number, h: number }, image: { w: number, h: number }): Crop | undefined {
	if (!(box.w > 0 && box.h > 0 && image.w > 0 && image.h > 0)) return undefined
	const [scaleX, scaleY] = [box.w / image.w, box.h / image.h]
	const scale = Math.max(scaleX, scaleY)
	const [cropX, cropY] = [(1 - scaleX / scale) / 2, (1 - scaleY / scale) / 2]
	return [cropX, cropY, cropX, cropY]
}

/**
 * Fit the image into the box, which is modified when the image does not fill it
 * @returns part of the image to leave out
 */
function applySizing (ctx: XmlContext, sizing: NonNullable<ImageObject['options']['sizing']>, box: Box, natural: { w: number, h: number } | undefined): Crop | undefined {
	const layout = ctx.slide._presLayout
	const full = natural ?? { w: box.w, h: box.h }
	const size = (value: PositionProps['w'], axis: 'X' | 'Y', fallback: number): number => Math.abs(coordToEmu(value, axis, layout, fallback / EMU))

	if (sizing.type === 'crop') {
		if (!(box.w > 0 && box.h > 0)) return undefined
		// The part to show cannot be outside of the image
		const x = Math.min(box.w, Math.max(0, coordToEmu(sizing.x, 'X', layout)))
		const y = Math.min(box.h, Math.max(0, coordToEmu(sizing.y, 'Y', layout)))
		const part = { x, y, w: Math.min(box.w - x, size(sizing.w, 'X', box.w)), h: Math.min(box.h - y, size(sizing.h, 'Y', box.h)) }
		if (!(part.w > 0 && part.h > 0)) {
			warn(`\`sizing\` leaves nothing of the image: ${describe(sizing)}. \`x\`, \`y\`, \`w\` and \`h\` are the part to show (inches), within the size of the image (\`w\` and \`h\` of the image itself). It is ignored`)
			return undefined
		}
		const crop: Crop = [part.x / box.w, part.y / box.h, (box.w - part.x - part.w) / box.w, (box.h - part.y - part.h) / box.h]
		Object.assign(box, { w: part.w, h: part.h })
		return crop
	}

	if (sizing.w !== undefined && sizing.w !== null) box.w = size(sizing.w, 'X', box.w)
	if (sizing.h !== undefined && sizing.h !== null) box.h = size(sizing.h, 'Y', box.h)
	if (sizing.type === 'cover') return getCoverCrop(box, full)
	if (!(full.w > 0 && full.h > 0)) return undefined

	const scale = Math.min(box.w / full.w, box.h / full.h)
	const [w, h] = [Math.round(full.w * scale), Math.round(full.h * scale)]
	Object.assign(box, { x: box.x + Math.round((box.w - w) / 2), y: box.y + Math.round((box.h - h) / 2), w, h })
	return undefined
}

function createMedia (ctx: XmlContext, id: number, obj: MediaObject): ObjectXml {
	const box = getBox(ctx, obj.options, undefined, { x: 0, y: 0, w: 3.2, h: 0 })
	if (obj.options.h === undefined) box.h = Math.round(box.w * 9 / 16)
	const cover = ctx.rels[obj.coverRelId - 1]
	const coverFile = 'media' in cover ? ctx.media.get(cover.media) : undefined
	if (coverFile?.orientation) warn('The `cover` is a photo which is stored on its side, and that is how it is shown. Save it again with an image editor to turn it')
	const crop = coverFile?.width && coverFile.height ? getCoverCrop(box, { w: coverFile.width, h: coverFile.height }) : undefined
	const isOnline = obj.mediaType === 'online'
	const link = el(obj.mediaType === 'audio' ? 'a:audioFile' : 'a:videoFile', { 'r:link': `rId${obj.linkRelId}` })
	const embed = !isOnline && el('p:extLst', null, el('p:ext', { uri: '{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}' },
		el('p14:media', { 'xmlns:p14': NS.p14, 'r:embed': `rId${obj.mediaRelId}` })))

	const xml = el('p:pic', null,
		el('p:nvPicPr', null,
			identityXml(ctx, id, obj, { isMedia: !isOnline }),
			'<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>',
			el('p:nvPr', null, link, embed)),
		el('p:blipFill', null, el('a:blip', { 'r:embed': `rId${obj.coverRelId}` }, coverFile?.svg && svgBlipXml(ctx, obj.coverRelId)), cropXml(crop), '<a:stretch><a:fillRect/></a:stretch>'),
		el('p:spPr', null, transformXml('a:xfrm', box), '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'))
	return { xml, box }
}

// Charts and tables ================================================================================

function frameXml (ctx: XmlContext, id: number, obj: ChartObject | TableObject, box: Box, uri: string, content: string): string {
	const placeholder = obj.placeholder ? ctx.slide._slideLayout?._placeholders.get(obj.placeholder) : undefined
	return el('p:graphicFrame', null,
		el('p:nvGraphicFramePr', null,
			identityXml(ctx, id, obj),
			'<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr>',
			el('p:nvPr', null, placeholderXml(placeholder))),
		transformXml('p:xfrm', box),
		el('a:graphic', null, el('a:graphicData', { uri }, content)))
}

function createChart (ctx: XmlContext, id: number, obj: ChartObject): ObjectXml {
	const box = getBox(ctx, obj.options, getPlaceholder(ctx, obj.placeholder), { x: 1, y: 1, w: '50%', h: ctx.slide._presLayout.height / EMU / 2 })
	return { xml: frameXml(ctx, id, obj, box, NS.c, el('c:chart', { 'xmlns:c': NS.c, 'r:id': `rId${obj.relId}` })), box }
}

function createTable (ctx: XmlContext, id: number, obj: TableObject): ObjectXml {
	const layout = ctx.slide._presLayout
	const placeholder = getPlaceholder(ctx, obj.placeholder)
	const [top, right, , left] = getTableMargins(obj.options, ctx.slide._slideLayout)
	// Without a width, a table ends at the right margin of the slide
	const x = coordToEmu(obj.options.x ?? placeholder?.options.x, 'X', layout, left) / EMU
	const box = getBox(ctx, obj.options, placeholder, { x: left, y: top, w: Math.max(1, layout.width / EMU - x - right), h: 0 })
	const { xml, width, height } = tableXml(ctx, obj, box.w, box.h)
	const actual = { ...box, w: width, h: height }
	return { xml: frameXml(ctx, id, obj, actual, 'http://schemas.openxmlformats.org/drawingml/2006/table', xml), box: actual }
}

// Groups ===========================================================================================

const flatten = (objects: SlideObject[]): SlideObject[] => objects.flatMap(obj => (obj.type === 'group' ? [obj, ...flatten(obj.children)] : [obj]))

function createGroup (ctx: XmlContext, id: number, obj: GroupObject, children: ObjectXml[]): ObjectXml {
	// The group is as large as its content, so children keep the position they have on the slide
	const x = Math.min(...children.map(({ box }) => box.x))
	const y = Math.min(...children.map(({ box }) => box.y))
	const w = Math.max(...children.map(({ box }) => box.x + box.w)) - x
	const h = Math.max(...children.map(({ box }) => box.y + box.h)) - y
	const rotate = getRotation(obj)

	// Connectors outside of the group need to know where its content ends up
	if (rotate) {
		const center = { x: x + w / 2, y: y + h / 2 }
		const content = new Set(flatten(obj.children))
		ctx.placed.forEach(child => {
			if (!content.has(child.obj)) return
			const { box } = child
			const moved = rotatePoint({ x: box.x + box.w / 2 - center.x, y: box.y + box.h / 2 - center.y }, rotate)
			child.box = { ...box, x: Math.round(center.x + moved.x - box.w / 2), y: Math.round(center.y + moved.y - box.h / 2) }
			child.rotate += rotate
		})
	}

	const xml = el('p:grpSp', null,
		el('p:nvGrpSpPr', null, identityXml(ctx, id, obj), '<p:cNvGrpSpPr/><p:nvPr/>'),
		el('p:grpSpPr', null, el('a:xfrm', { rot: wrapDegrees(rotate) ? degreesToXml(wrapDegrees(rotate)) : undefined }, el('a:off', { x, y }), el('a:ext', { cx: w, cy: h }), el('a:chOff', { x, y }), el('a:chExt', { cx: w, cy: h }))),
		children.map(child => child.xml))
	return { xml, box: { x, y, w, h } }
}
