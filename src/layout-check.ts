/**
 * Finds objects which are probably not where they were meant to be: outside of the slide, too small for their text, or on top of each other.
 * Text can only be measured by PowerPoint itself, so these are estimates which err on the side of saying nothing
 */

import type Slide from './slide'
import { estimateTableHeight, estimateTextSize } from './table/autopage'
import { countColumns, getTableMargins, getTableWidth } from './table/grid'
import type { LayoutIssue, SlideBase, SlideLayout, PositionProps, SlideObject, TextObject } from './types'
import { readImageInfo } from './image-size'
import { isNodeRuntime, muted } from './utils/misc'
import { coordToEmu, EMU, isCoord, toSides } from './utils/units'
import { getConnectorEnds, getConnectorPath, type Target } from './xml/connector'
import { TEXT_FONT_SIZE, TEXT_MARGIN } from './xml/objects'

/** Position and size (inches). The size is missing when only the file can tell, such as for an image without one */
interface Frame { x: number, y: number, w?: number, h?: number }
type Issue = Omit<LayoutIssue, 'slide'>

/** Differences smaller than this are rounding (inches) */
const TOLERANCE = 0.02
const format = (inches: number): string => {
	const rounded = Math.round(inches * 100) / 100
	return `${rounded} ${rounded === 1 ? 'inch' : 'inches'}`
}

/** The space a turned object takes up */
function getBounds (frame: Required<Frame>, degrees: number): Required<Frame> {
	const angle = (degrees * Math.PI) / 180
	const [cos, sin] = [Math.abs(Math.cos(angle)), Math.abs(Math.sin(angle))]
	const [w, h] = [frame.w * cos + frame.h * sin, frame.w * sin + frame.h * cos]
	return { x: frame.x + (frame.w - w) / 2, y: frame.y + (frame.h - h) / 2, w, h }
}

/** Whether something is drawn for a fill or line */
export function isDrawn (value: TextObject['options']['fill'] | TextObject['options']['line']): boolean {
	if (!value) return false
	return typeof value === 'string' || (value.type !== 'none' && Number(value.transparency ?? 0) < 100)
}

/** Shapes thinner than this (inches) are lines and rules, which cross other things on purpose */
const MIN_SHAPE_SIZE = 0.2

/** Font sizes which were set for the labels of a chart (points) */
function chartFontSizes (slide: SlideBase, relId: number): number[] {
	const rel = slide._rels[relId - 1]
	if (rel?.type !== 'chart') return []
	const sizes = [rel.chart.options, ...rel.chart.parts.map(part => part.options)].flatMap(options => Object.entries(options ?? {}).filter(([key]) => key.endsWith('FontSize')).map(([, value]) => Number(value)))
	return sizes.filter(size => size > 0)
}

/** Whether a straight line goes through the inside of a box (inches). A margin keeps lines which touch the edge of an object out of it */
function crosses (a: { x: number, y: number }, b: { x: number, y: number }, box: Required<Frame>): boolean {
	const MARGIN = 0.05
	const [left, top, right, bottom] = [box.x + MARGIN, box.y + MARGIN, box.x + box.w - MARGIN, box.y + box.h - MARGIN]
	if (right <= left || bottom <= top) return false
	// Liang-Barsky: the part of the line (0 to 1) which is inside each pair of sides
	let [start, end] = [0, 1]
	const [dx, dy] = [b.x - a.x, b.y - a.y]
	for (const [p, q] of [[-dx, a.x - left], [dx, right - a.x], [-dy, a.y - top], [dy, bottom - a.y]] as Array<[number, number]>) {
		if (p === 0) { if (q < 0) return false; continue }
		const t = q / p
		if (p < 0) start = Math.max(start, t)
		else end = Math.min(end, t)
	}
	return end - start > 0.02
}

/** Text below this size (points) is hard to read in a room */
const MIN_FONT_SIZE = 10

/** How much larger text can be than its estimate */
const TEXT_ALLOWANCE = 1.15

/**
 * The space which the text of a box without a fill or line takes up, as that is all people see of it.
 * A wide box with a few centered words, for example, only looks as wide as those words
 * @returns `undefined` when the box itself shows, or when its text cannot be estimated
 */
function getTextBounds (obj: TextObject, frame: Required<Frame>): Required<Frame> | undefined {
	const { options } = obj
	if (!obj.runs || isDrawn(options.fill) || isDrawn(options.line) || options.shadow || options.glow) return undefined
	if (Number(options.rotate) || (options.vert && options.vert !== 'horz') || options.wrap === false || options.rtlMode || options.columns || obj.placeholder) return undefined

	const [top, right, bottom, left] = toSides(options.margin, TEXT_MARGIN).map(points => points / 72)
	const inner = { w: frame.w - left - right, h: frame.h - top - bottom }
	if (!(inner.w > 0 && inner.h > 0)) return undefined
	const text = estimateTextSize(obj.runs, options, inner.w, TEXT_FONT_SIZE)
	const [w, h] = [Math.min(inner.w, text.w * TEXT_ALLOWANCE), Math.min(inner.h, text.h * TEXT_ALLOWANCE)]

	// Paragraphs can have their own alignment, so text which is not all on the same side takes the full width
	const aligns = new Set(obj.runs.map(run => run.options.align ?? options.align ?? 'left'))
	const [align] = aligns
	const isFullWidth = aligns.size > 1 || align === 'justify'
	const x = isFullWidth ? 0 : align === 'center' ? (inner.w - w) / 2 : align === 'right' ? inner.w - w : 0
	const y = options.valign === 'top' ? 0 : options.valign === 'bottom' ? inner.h - h : (inner.h - h) / 2
	return { x: frame.x + left + x, y: frame.y + top + y, w: isFullWidth ? inner.w : w, h }
}

export function checkLayout (slides: Slide[], layouts: SlideLayout[] = []): LayoutIssue[] {
	// What a slide master shows is on all of its slides, so it is checked once. Placeholders hold sample text, which is not what slides show
	const used = layouts.filter(layout => slides.some(slide => slide._slideLayout === layout))
	// What is wrong with the options themselves is reported when they are added, and when the file is created
	return muted(() => [
		...used.flatMap(layout => checkSlide({ ...layout, _presLayout: slides[0]._presLayout, _objects: layout._objects.filter(obj => !(obj.type === 'text' && obj.placeholderInfo)) }).map(issue => ({ ...issue, master: layout._name }))),
		...slides.flatMap((slide, idx) => checkSlide(slide).map(issue => ({ ...issue, slide: idx + 1 }))),
	])
}

function checkSlide (slide: SlideBase): Issue[] {
	const [width, height] = [slide._presLayout.width / EMU, slide._presLayout.height / EMU]
	const issues: Issue[] = []
	const content: Array<{ obj: SlideObject, frame: Required<Frame>, fromMaster?: boolean }> = []
	/** Shapes without text: often backgrounds and cards, so they only count when they are partly on top of content, and not around it */
	const shapes: Array<{ obj: SlideObject, frame: Required<Frame> }> = []

	/** An object as it is on the slide: its center and size, and how far it is turned (degrees, clockwise), by itself and by the groups around it */
	interface Item { cx: number, cy: number, w: number, h: number, angle: number }
	interface Leaf { obj: Exclude<SlideObject, { type: 'group' | 'connector' }>, frame: Frame, item?: Item, isTurned: boolean }
	const boundsOf = ({ cx, cy, w, h, angle }: Item): Required<Frame> => getBounds({ x: cx - w / 2, y: cy - h / 2, w, h }, angle)

	/**
	 * The objects of a list, with the turns of the groups applied. A group turns around the center of the box around its objects,
	 * which are already where their own groups turned them, so groups in groups are exact
	 */
	const leavesOf = (objects: SlideObject[]): Leaf[] => objects.flatMap((obj): Leaf[] => {
		if (obj.type === 'connector') return []
		if (obj.type === 'group') {
			const leaves = leavesOf(obj.children)
			const angle = Number(obj.rotate) || 0
			const boxes = leaves.flatMap(leaf => (leaf.item ? [boundsOf(leaf.item)] : []))
			if (!angle || boxes.length === 0) return leaves
			const [left, top] = [Math.min(...boxes.map(box => box.x)), Math.min(...boxes.map(box => box.y))]
			const [cx, cy] = [(left + Math.max(...boxes.map(box => box.x + box.w))) / 2, (top + Math.max(...boxes.map(box => box.y + box.h))) / 2]
			const radians = (angle * Math.PI) / 180
			return leaves.map(leaf => {
				if (!leaf.item) return { ...leaf, isTurned: true }
				const [dx, dy] = [leaf.item.cx - cx, leaf.item.cy - cy]
				return { ...leaf, isTurned: true, item: { ...leaf.item, angle: leaf.item.angle + angle, cx: cx + dx * Math.cos(radians) - dy * Math.sin(radians), cy: cy + dx * Math.sin(radians) + dy * Math.cos(radians) } }
			})
		}
		const frame = getFrame(slide, obj)
		if (!frame) return []
		const angle = obj.type === 'text' || obj.type === 'image' ? Number(obj.options.rotate) || 0 : 0
		const item = frame.w !== undefined && frame.h !== undefined ? { cx: frame.x + frame.w / 2, cy: frame.y + frame.h / 2, w: frame.w, h: frame.h, angle } : undefined
		return [{ obj, frame, item, isTurned: false }]
	})

	const leaves = leavesOf(slide._objects)

	const visit = ({ obj, frame, item, isTurned }: Leaf): void => {
		const hasText = obj.type === 'text' && !!obj.runs?.some(run => run.text.trim())
		const hasSize = item !== undefined
		// What a turned group does to the text inside is not estimated, so the box of the text is used
		const textBounds = obj.type === 'text' && hasText && hasSize && !isTurned ? getTextBounds(obj, frame as Required<Frame>) : undefined
		const bounds = textBounds ?? (item ? boundsOf(item) : frame)

		// Outside of the slide. Shapes without text are often decoration, which may well be cut off by the edge of the slide on purpose
		if (!obj.decorative && (obj.type !== 'text' || hasText)) {
			const [right, bottom] = [bounds.x + (bounds.w ?? 0), bounds.y + (bounds.h ?? 0)]
			const sides = [
				bounds.x < -TOLERANCE && `starts ${format(-bounds.x)} left of the slide`,
				bounds.y < -TOLERANCE && `starts ${format(-bounds.y)} above the slide`,
				right > width + TOLERANCE && `ends ${format(right - width)} past the right side of the slide (which is ${format(width)} wide)`,
				bottom > height + TOLERANCE && `ends ${format(bottom - height)} below the slide (which is ${format(height)} high)`,
			].filter(Boolean)
			const isLongTable = obj.type === 'table' && bottom > height + TOLERANCE
			const advice = !isLongTable
				? 'Change its position (`x`, `y`) or size (`w`, `h`)'
				: obj.options.autoPage
					? 'Its rows are too high to split over slides: use a smaller `fontSize`, lower rows (`rowH`) or less text'
					: 'Use `autoPage: true` to continue the table on more slides, or a smaller `fontSize`'
			if (sides.length > 0) issues.push({ severity: 'warning', rule: 'off-slide', object: obj.objectName, message: `It ${sides.join(', and ')}. ${advice}` })
		}

		// Text which is too small to read on a screen in a room. Only sizes which were asked for are looked at
		if (obj.type === 'text' && obj.runs && hasText) {
			const sizes = obj.runs.filter(run => run.text.trim()).map(run => Number(run.options.fontSize ?? obj.options.fontSize)).filter(size => size > 0)
			const smallest = sizes.length > 0 ? Math.min(...sizes) : undefined
			if (smallest !== undefined && smallest < MIN_FONT_SIZE) {
				issues.push({ severity: 'tip', rule: 'small-text', object: obj.objectName, message: `Its text is ${smallest} points, which is hard to read when presented. Use ${MIN_FONT_SIZE} points or more, or less text` })
			}
		}

		// The same for the cells of a table, and the labels of a chart
		const smallCells = obj.type === 'table'
			? obj.rows.flat().flatMap(cell => cell.runs?.filter(run => run.text.trim()).map(run => Number(run.options.fontSize ?? cell.options.fontSize ?? obj.options.fontSize)) ?? []).filter(size => size > 0)
			: obj.type === 'chart' ? chartFontSizes(slide, obj.relId) : []
		if (smallCells.length > 0 && Math.min(...smallCells) < MIN_FONT_SIZE) {
			issues.push({ severity: 'tip', rule: 'small-text', object: obj.objectName, message: `Its ${obj.type === 'table' ? 'text' : 'labels'} are ${Math.min(...smallCells)} points, which is hard to read when presented. Use ${MIN_FONT_SIZE} points or more, or less text` })
		}

		// Text which needs more space than its box has
		if (obj.type === 'text' && obj.runs && hasText && obj.options.h !== undefined && frame.w !== undefined && frame.h !== undefined) {
			const { options } = obj
			const [top, right, bottom, left] = toSides(options.margin, TEXT_MARGIN).map(points => points / 72)
			const isMeasurable = options.fit !== 'shrink' && options.fit !== 'resize' && options.wrap !== false && (!options.vert || options.vert === 'horz') && !obj.placeholder
			const needed = isMeasurable ? estimateTextSize(obj.runs, options, frame.w - left - right, TEXT_FONT_SIZE).h + top + bottom : 0
			// NOTE: The estimate can be off by a line, which a box for a few lines can hide
			if (needed > frame.h * 1.25 + 0.1) {
				issues.push({
					severity: 'warning',
					rule: 'text-overflow',
					object: obj.objectName,
					message: `Its text needs about ${format(needed)}, but the box is ${format(frame.h)} high. Make the box larger, the text shorter or \`fontSize\` smaller, or use \`fit: 'shrink'\``,
				})
			}
		}

		// Shapes without text are backgrounds, lines and so on, which belong below or on top of other things
		if ((obj.type !== 'text' || hasText) && bounds.w !== undefined && bounds.h !== undefined) content.push({ obj, frame: bounds as Required<Frame> })
		else if (obj.type === 'text' && !obj.decorative && bounds.w !== undefined && bounds.h !== undefined && Math.min(bounds.w, bounds.h) >= MIN_SHAPE_SIZE) shapes.push({ obj, frame: bounds as Required<Frame> })
	}
	// What the slide master shows lies below the objects of the slide: they should not be partly on top of it, but its own overlaps are reported once, for the master
	if (slide._slideLayout && slide._slideLayout !== (slide as SlideBase)) {
		for (const leaf of leavesOf(slide._slideLayout._objects.filter(obj => !(obj.type === 'text' && obj.placeholderInfo)))) {
			const { obj, item } = leaf
			const hasText = obj.type === 'text' && !!obj.runs?.some(run => run.text.trim())
			if (!item || obj.decorative || (obj.type === 'text' && !hasText) || obj.type === 'table') continue
			content.push({ obj, frame: (obj.type === 'text' && !leaf.isTurned && getTextBounds(obj, boundsOf(item))) || boundsOf(item), fromMaster: true })
		}
	}
	leaves.forEach(visit)

	// Content partly on top of other content. One inside another is how a caption on an image is made, so that is fine
	content.forEach((item, idx) => {
		if (item.fromMaster) return
		for (const other of content.slice(0, idx)) {
			const [a, b] = [item.frame, other.frame]
			const overlapW = Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x)
			const overlapH = Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y)
			if (overlapW <= TOLERANCE || overlapH <= TOLERANCE) continue
			const smallest = Math.min(a.w * a.h, b.w * b.h)
			const share = smallest > 0 ? (overlapW * overlapH) / smallest : 0
			if (share < 0.15 || share > 0.9) continue
			issues.push({
				severity: 'tip',
				rule: 'overlap',
				object: item.obj.objectName,
				message: `It is partly on top of "${other.obj.objectName}" (${Math.round(share * 100)}% of the smaller one). Move or resize one of them, unless this is intended`,
			})
			break
		}
	})

	// A shape which is a quarter to three quarters on top of text, a picture, chart or table is rarely on purpose. Shapes on shapes, shapes around content, and slight overlaps are fine
	shapes.forEach((item) => {
		for (const other of content) {
			if (other.obj.decorative) continue
			const [a, b] = [item.frame, other.frame]
			const overlapW = Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x)
			const overlapH = Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y)
			if (overlapW <= TOLERANCE || overlapH <= TOLERANCE) continue
			const share = (overlapW * overlapH) / Math.min(a.w * a.h, b.w * b.h)
			if (share < 0.25 || share > 0.75) continue
			issues.push({
				severity: 'tip',
				rule: 'overlap',
				object: item.obj.objectName,
				message: `It is partly on top of "${other.obj.objectName}" (${Math.round(share * 100)}% of the smaller one). Move or resize one of them, unless this is intended, and use \`decorative: true\` for shapes which are meant to lie behind other things`,
			})
			break
		}
	})

	// Lines between objects. Elbow lines are followed along their corners, and curved ones along a smoothed version of them
	const connectors = (function flatten (objects: SlideObject[]): Array<Extract<SlideObject, { type: 'connector' }>> {
		return objects.flatMap(obj => (obj.type === 'group' ? flatten(obj.children) : obj.type === 'connector' ? [obj] : []))
	})(slide._objects)
	const byName = new Map<string, Leaf>()
	for (const leaf of leaves) if (leaf.item && !byName.has(leaf.obj.objectName)) byName.set(leaf.obj.objectName, leaf)
	const targetOf = (point: Extract<SlideObject, { type: 'connector' }>['options']['from']): { target: Target, name?: string } | undefined => {
		if (typeof point === 'string') {
			const leaf = byName.get(point)
			return leaf?.item && { name: point, target: { box: { x: (leaf.item.cx - leaf.item.w / 2) * EMU, y: (leaf.item.cy - leaf.item.h / 2) * EMU, w: leaf.item.w * EMU, h: leaf.item.h * EMU }, rotate: leaf.item.angle } }
		}
		return isCoord(point?.x) && isCoord(point?.y)
			? { target: { box: { x: coordToEmu(point.x, 'X', slide._presLayout), y: coordToEmu(point.y, 'Y', slide._presLayout), w: 0, h: 0 } } }
			: undefined
	}
	for (const connector of connectors) {
		const [from, to] = [targetOf(connector.options.from), targetOf(connector.options.to)]
		if (!from || !to || connector.decorative) continue
		const { start, end, fromSide, toSide } = getConnectorEnds(from.target, to.target, connector.options)
		const [a, b] = [{ x: start.x / EMU, y: start.y / EMU }, { x: end.x / EMU, y: end.y / EMU }]
		// Lines which run off the slide on purpose, like rules to the edge, are marked as decoration
		if ([a, b].some(point => point.x < -TOLERANCE || point.y < -TOLERANCE || point.x > width + TOLERANCE || point.y > height + TOLERANCE)) {
			issues.push({ severity: 'tip', rule: 'off-slide', object: connector.objectName, message: `The line starts or ends outside of the slide (which is ${format(width)} wide and ${format(height)} high). Change the position of what it joins, or use \`decorative: true\` when it is meant to run off the slide` })
		}
		// A line leaves in the direction its side faces, which is another one for an object which is turned
		const turned = (side: typeof fromSide, degrees = 0): typeof fromSide => (['top', 'right', 'bottom', 'left'] as const)[((['top', 'right', 'bottom', 'left'].indexOf(side) + Math.round(degrees / 90)) % 4 + 4) % 4]
		const path = getConnectorPath(connector.options.type ?? 'straight', start, end, turned(fromSide, from.target.rotate), turned(toSide, to.target.rotate)).map(point => ({ x: point.x / EMU, y: point.y / EMU }))
		if (path.some(point => point.x < -TOLERANCE || point.y < -TOLERANCE || point.x > width + TOLERANCE || point.y > height + TOLERANCE) && path.length > 2) {
			issues.push({ severity: 'tip', rule: 'off-slide', object: connector.objectName, message: `The ${connector.options.type} line goes outside of the slide on its way (the slide is ${format(width)} wide and ${format(height)} high). Move the objects it joins, or choose other \`fromSide\` and \`toSide\`` })
		}
		const crossed = content.find(({ obj, frame }) => !obj.decorative && obj.objectName !== from.name && obj.objectName !== to.name && path.slice(1).some((point, idx) => crosses(path[idx], point, frame)))
		if (crossed) {
			issues.push({
				severity: 'tip',
				rule: 'overlap',
				object: connector.objectName,
				message: `The line goes through "${crossed.obj.objectName}". Move one of them, or choose another \`fromSide\` and \`toSide\`${connector.options.type === 'elbow' ? '' : ', or use an `elbow` line'}, unless this is intended`,
			})
		}
	}
	return issues
}

/** Pixels per inch of an image which has no size of its own on the slide */
const PPI = 96
const naturalSizes = new Map<string, { w: number, h: number } | null>()

/**
 * Size (inches) of an image file on this computer: the start of the file is read, which has the size. Nothing for URLs, for other runtimes than Node.js,
 * and for files which do not exist (yet), which includes files which a `mediaLoader` serves
 */
function getFileSize (source: string): { w: number, h: number } | undefined {
	if (/^https?:/i.test(source) || !isNodeRuntime()) return undefined
	const key = `file:${source}`
	if (naturalSizes.has(key)) return naturalSizes.get(key) ?? undefined
	let size: { w: number, h: number } | null = null
	try {
		const fs = (process as unknown as { getBuiltinModule?: (name: string) => typeof import('node:fs') }).getBuiltinModule?.('node:fs')
		if (fs) {
			const handle = fs.openSync(/^file:/i.test(source) ? new URL(source) : source, 'r')
			try {
				const buffer = new Uint8Array(65536)
				const read = fs.readSync(handle, buffer, 0, buffer.length, 0)
				const info = readImageInfo(buffer.subarray(0, read))
				if (info?.width && info.height) {
					const [w, h] = (info.orientation ?? 1) >= 5 ? [info.height, info.width] : [info.width, info.height]
					size = { w: w / PPI, h: h / PPI }
				}
			} finally { fs.closeSync(handle) }
		}
	} catch { size = null }
	if (naturalSizes.size > 200) naturalSizes.clear()
	naturalSizes.set(key, size)
	return size ?? undefined
}

/** Size (inches) of an image given as a base64 `data` URL, and `undefined` for any other */
function getNaturalSize (slide: SlideBase, relId: number): { w: number, h: number } | undefined {
	const rel = slide._rels[relId - 1]
	const source = rel && 'media' in rel ? rel.media.source : undefined
	if (typeof source !== 'string') return undefined
	if (!source.startsWith('data:')) return getFileSize(source)
	// The start of the file has what is needed, so a large picture is not decoded over and over
	const key = `${source.length}:${source.slice(0, 400)}`
	if (naturalSizes.has(key)) return naturalSizes.get(key) ?? undefined
	let size: { w: number, h: number } | null = null
	const match = /^data:[^;,]*(?:;[^;,]*)*;base64,([\s\S]*)$/.exec(source)
	if (match) {
		try {
			const info = readImageInfo(Uint8Array.from(atob(match[1].slice(0, 400000)), char => char.charCodeAt(0)))
			if (info?.width && info.height) {
				const [w, h] = (info.orientation ?? 1) >= 5 ? [info.height, info.width] : [info.width, info.height]
				size = { w: w / PPI, h: h / PPI }
			}
		} catch { size = null }
	}
	if (naturalSizes.size > 200) naturalSizes.clear()
	naturalSizes.set(key, size)
	return size ?? undefined
}

/** Where an object is, as far as its options tell */
export function getFrame (slide: SlideBase, obj: Exclude<SlideObject, { type: 'group' }>): Frame | undefined {
	if (obj.type === 'connector') return undefined
	const layout = slide._presLayout
	// A slide master is its own layout
	const slideLayout: SlideLayout = slide._slideLayout ?? (slide as SlideLayout)
	const placeholder = obj.placeholder ? slideLayout._placeholders.get(obj.placeholder)?.options : undefined
	const options: PositionProps = obj.options
	const get = (key: 'x' | 'y' | 'w' | 'h', fallback?: PositionProps['x']): number | undefined => {
		const value = options[key] ?? placeholder?.[key] ?? fallback
		return isCoord(value) ? coordToEmu(value, key === 'x' || key === 'w' ? 'X' : 'Y', layout) / EMU : undefined
	}

	let frame: Frame
	switch (obj.type) {
		case 'text': frame = { x: get('x', 0) ?? 0, y: get('y', 0) ?? 0, w: get('w', obj.runs ? '75%' : undefined), h: get('h') }; break
		case 'image': {
			frame = { x: get('x', 0) ?? 0, y: get('y', 0) ?? 0, w: get('w'), h: get('h') }
			// An image without a size has the size of its file, as far as a picture in the code (`data`) tells. A file which `path` refers to is only read when the presentation is created
			const natural = frame.w === undefined || frame.h === undefined ? getNaturalSize(slide, obj.relId) : undefined
			if (natural) {
				const scale = frame.w !== undefined ? Math.abs(frame.w) / natural.w : frame.h !== undefined ? Math.abs(frame.h) / natural.h : Math.min(1, layout.width / EMU / natural.w, layout.height / EMU / natural.h)
				frame = { ...frame, w: frame.w ?? natural.w * scale, h: frame.h ?? natural.h * scale }
			}
			break
		}
		case 'chart': frame = { x: get('x', 1) ?? 1, y: get('y', 1) ?? 1, w: get('w', '50%'), h: get('h', '50%') }; break
		case 'media': {
			const w = get('w', 3.2) ?? 3.2
			frame = { x: get('x', 0) ?? 0, y: get('y', 0) ?? 0, w, h: get('h') ?? Math.abs(w) * 9 / 16 }
			break
		}
		case 'table': {
			const [top, , , left] = getTableMargins(obj.options, slideLayout)
			const columnCount = countColumns(obj.rows, obj.columnCount)
			// The width of the table itself, of its placeholder, or what is left of the slide
			const shared = get('w') ?? getTableWidth(obj.options, layout, slideLayout, options.x ?? placeholder?.x)
			frame = {
				x: get('x', left) ?? left,
				y: get('y', top) ?? top,
				w: getTableWidth({ ...obj.options, w: Math.abs(shared) }, layout, slideLayout, undefined, columnCount),
				h: estimateTableHeight(obj.rows, obj.options, layout, slideLayout, Math.abs(shared), columnCount),
			}
			break
		}
	}
	// A negative size means that the object extends to the other side
	if (frame.w !== undefined && frame.w < 0) Object.assign(frame, { x: frame.x + frame.w, w: -frame.w })
	if (frame.h !== undefined && frame.h < 0) Object.assign(frame, { y: frame.y + frame.h, h: -frame.h })
	return frame
}
