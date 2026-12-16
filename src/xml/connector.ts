/** Creates connectors: lines between two objects, which PowerPoint keeps attached when one of them moves */

import type { ConnectorObject, ConnectorPoint, ConnectorSide, ShapeName, SlideObject } from '../types'
import { lineXml } from '../utils/color'
import { closest, listNames, warn } from '../utils/misc'
import { coordToEmu, EMU, percentToXml } from '../utils/units'
import { el } from '../utils/xml'
import { rotatePoint, type Box, type Frame, type Point, type XmlContext } from './context'

export interface Target {
	box: Box
	id?: number
	obj?: SlideObject
	rotate?: number
	frame?: Frame
}

/** Shapes having a connection site in the middle of each side, in this order */
const SITES: ConnectorSide[] = ['top', 'left', 'bottom', 'right']
const CLOCKWISE: ConnectorSide[] = ['top', 'right', 'bottom', 'left']
/** @returns the side which is where `side` would be after turning it (degrees, clockwise, to the nearest quarter turn) */
const turnSide = (side: ConnectorSide, degrees: number): ConnectorSide => CLOCKWISE[(((CLOCKWISE.indexOf(side) + Math.round(degrees / 90)) % 4) + 4) % 4]
const FOUR_SITES: ShapeName[] = [
	'rect', 'roundRect', 'diamond', 'foldedCorner', 'plaque', 'flowChartAlternateProcess', 'flowChartDecision', 'flowChartInternalStorage',
	'flowChartPredefinedProcess', 'flowChartPreparation', 'flowChartProcess', 'flowChartTerminator',
]
/** These have another site between every two of them */
const EIGHT_SITES: ShapeName[] = ['ellipse', 'flowChartConnector', 'flowChartOr', 'flowChartSummingJunction']

/** Distance between an object and a line which goes around it */
const DETOUR = EMU / 4
const MIN_SIZE = 12700

export const PRESETS = { straight: 'straightConnector1', elbow: 'bentConnector', curved: 'curvedConnector' } as const

export function createConnector (ctx: XmlContext, { options, objectName }: ConnectorObject, identity: string): { xml: string, box: Box } {
	const from = findTarget(ctx, options.from, objectName)
	const to = findTarget(ctx, options.to, objectName)
	const { fromSide, toSide, start, end } = getConnectorEnds(from, to, options)
	// A line leaves in the direction its side faces, which is another one for an object which is turned
	const { transform, preset, adjust } = route(options.type ?? 'straight', start, end, turnSide(fromSide, from.rotate ?? 0), turnSide(toSide, to.rotate ?? 0))

	const xml = el('p:cxnSp', null,
		el('p:nvCxnSpPr', null,
			identity,
			el('p:cNvCxnSpPr', null, siteXml('a:stCxn', from, fromSide), siteXml('a:endCxn', to, toSide)),
			'<p:nvPr/>'),
		el('p:spPr', null,
			transform,
			el('a:prstGeom', { prst: preset }, el('a:avLst', null, adjust !== undefined && el('a:gd', { name: 'adj1', fmla: `val ${adjust}` }))),
			lineXml(options.line ?? {})))
	return { xml, box: { x: Math.min(start.x, end.x), y: Math.min(start.y, end.y), w: Math.abs(end.x - start.x), h: Math.abs(end.y - start.y) } }
}

/** Where a line starts and ends, and the sides of the objects which it leaves from and arrives at (EMU) */
export function getConnectorEnds (from: Target, to: Target, options: Pick<ConnectorObject['options'], 'fromSide' | 'toSide'>): { fromSide: ConnectorSide, toSide: ConnectorSide, start: Point, end: Point } {
	const fromSide = options.fromSide ?? getFacingSide(from, to)
	const toSide = options.toSide ?? getFacingSide(to, from)
	return { fromSide, toSide, start: getSidePoint(from, fromSide), end: getSidePoint(to, toSide) }
}

/**
 * The corners of a line, as PowerPoint draws it (EMU). Straight lines have two. Elbow lines turn at right angles, in the way `route()` sets them up.
 * Curved lines are drawn through the same corners, rounded off, so they are returned as a smoothed version of them
 */
export function getConnectorPath (type: keyof typeof PRESETS, start: Point, end: Point, fromSide: ConnectorSide, toSide: ConnectorSide): Point[] {
	if (type === 'straight') return [start, end]
	const isVertical = (side: ConnectorSide): boolean => side === 'top' || side === 'bottom'
	const startsVertical = isVertical(fromSide)
	const [dx, dy] = [end.x - start.x, end.y - start.y]
	const along = startsVertical ? dy : dx
	// A bend in the direction which the line leaves in: one turn, or two when it arrives in the same direction (three parts)
	let corners: Point[]
	if (startsVertical === isVertical(toSide)) {
		let middle = along / 2
		if (fromSide === toSide) {
			const isForward = fromSide === 'right' || fromSide === 'bottom'
			middle = isForward ? Math.max(0, along) + DETOUR : Math.min(0, along) - DETOUR
		}
		corners = startsVertical
			? [start, { x: start.x, y: start.y + middle }, { x: end.x, y: start.y + middle }, end]
			: [start, { x: start.x + middle, y: start.y }, { x: start.x + middle, y: end.y }, end]
	} else {
		corners = [start, startsVertical ? { x: start.x, y: end.y } : { x: end.x, y: start.y }, end]
	}
	if (type === 'elbow') return corners
	// Corner cutting (Chaikin) comes close to the curve
	let path = corners
	for (let round = 0; round < 3; round++) {
		path = [path[0], ...path.slice(0, -1).flatMap((point, idx): Point[] => {
			const next = path[idx + 1]
			return [{ x: point.x * 0.75 + next.x * 0.25, y: point.y * 0.75 + next.y * 0.25 }, { x: point.x * 0.25 + next.x * 0.75, y: point.y * 0.25 + next.y * 0.75 }]
		}), path[path.length - 1]]
	}
	return path
}

function findTarget (ctx: XmlContext, target: string | ConnectorPoint, name: string): Target {
	if (typeof target === 'string') {
		const placed = ctx.placed.get(target)
		if (placed) {
			if (ctx.duplicates.has(target)) warn(`${name} refers to "${target}", which is the \`objectName\` of more than one object. It is attached to the first one`)
			return placed
		}
		const names = [...ctx.placed.keys()]
		const hint = closest(target, names)
		throw new Error(`${name} refers to "${target}", but there is no object with this \`objectName\`.${hint ? ` Did you mean "${hint}"?` : ''} (available: ${listNames(names) || 'none'})`)
	}
	const layout = ctx.slide._presLayout
	return { box: { x: coordToEmu(target.x, 'X', layout), y: coordToEmu(target.y, 'Y', layout), w: 0, h: 0 } }
}

/** Side of an object which is closest to another one */
function getFacingSide (target: Target, { box: other }: Target): ConnectorSide {
	const { box } = target
	// The sides of an object which is turned are somewhere else
	if ((target.rotate ?? 0) % 360 !== 0) {
		const center = { x: other.x + other.w / 2, y: other.y + other.h / 2 }
		const distance = (side: ConnectorSide): number => {
			const point = getSidePoint(target, side)
			return Math.hypot(point.x - center.x, point.y - center.y)
		}
		return SITES.reduce((best, side) => (distance(side) < distance(best) ? side : best))
	}
	const gapX = Math.max(other.x - (box.x + box.w), box.x - (other.x + other.w))
	const gapY = Math.max(other.y - (box.y + box.h), box.y - (other.y + other.h))
	if (gapX >= gapY) return other.x + other.w / 2 >= box.x + box.w / 2 ? 'right' : 'left'
	return other.y + other.h / 2 >= box.y + box.h / 2 ? 'bottom' : 'top'
}

function getSidePoint ({ box, rotate = 0 }: Target, side: ConnectorSide): Point {
	const center = { x: box.x + box.w / 2, y: box.y + box.h / 2 }
	const offset = { top: { x: 0, y: -box.h / 2 }, right: { x: box.w / 2, y: 0 }, bottom: { x: 0, y: box.h / 2 }, left: { x: -box.w / 2, y: 0 } }[side]
	// Sides rotate together with their object
	const { x, y } = rotatePoint(offset, rotate)
	return { x: Math.round(center.x + x), y: Math.round(center.y + y) }
}

/** Attach the line. This only works for objects of which the connection sites are known */
function siteXml (tag: 'a:endCxn' | 'a:stCxn', { id, obj, frame }: Target, side: ConnectorSide): string {
	if (id === undefined || (obj?.type !== 'text' && obj?.type !== 'image')) return ''
	const shape = obj.type === 'text' ? obj.shape : obj.options.shape ?? (obj.options.rounding ? 'ellipse' : 'rect')
	// Sites belong to the frame of the shape. A photo which is stored on its side has a frame which is turned within its box
	const { flipH, flipV } = frame ?? obj.options
	const own = turnSide(side, -(frame?.rotate ?? 0))
	const isMirrored = own === 'top' || own === 'bottom' ? flipV : flipH
	const idx = (SITES.indexOf(own) + (isMirrored ? 2 : 0)) % 4
	if (FOUR_SITES.includes(shape)) return el(tag, { id, idx })
	if (EIGHT_SITES.includes(shape)) return el(tag, { id, idx: idx * 2 })
	return ''
}

/**
 * Determine which shape the line has, and how to mirror and rotate it.
 * Connectors start in the top left corner going right, and end in the bottom right corner
 */
function route (type: keyof typeof PRESETS, start: Point, end: Point, fromSide: ConnectorSide, toSide: ConnectorSide): { transform: string, preset: string, adjust?: number } {
	const isVertical = (side: ConnectorSide): boolean => side === 'top' || side === 'bottom'
	const [dx, dy] = [end.x - start.x, end.y - start.y]
	const transformXml = (x: number, y: number, w: number, h: number, attrs: { rot?: number, flipH?: boolean, flipV?: boolean }): string =>
		el('a:xfrm', { rot: attrs.rot, flipH: attrs.flipH || undefined, flipV: attrs.flipV || undefined }, el('a:off', { x: Math.round(x), y: Math.round(y) }), el('a:ext', { cx: w, cy: h }))

	if (type === 'straight') {
		return { preset: PRESETS.straight, transform: transformXml(Math.min(start.x, end.x), Math.min(start.y, end.y), Math.abs(dx), Math.abs(dy), { flipH: dx < 0, flipV: dy < 0 }) }
	}

	const startsVertical = isVertical(fromSide)
	// One bend is enough when the line ends in another direction
	const preset = `${PRESETS[type]}${startsVertical === isVertical(toSide) ? 3 : 2}`
	// Along the direction in which the line starts, and across
	const along = startsVertical ? dy : dx
	const across = startsVertical ? dx : dy
	let length = Math.abs(along)

	// Lines between the same side of two objects go around them
	let adjust: number | undefined
	if (fromSide === toSide) {
		const isForward = fromSide === 'right' || fromSide === 'bottom'
		const detour = isForward ? Math.max(0, along) + DETOUR : Math.min(0, along) - DETOUR
		length = Math.max(MIN_SIZE, length)
		adjust = percentToXml((detour / (along < 0 ? -length : length)) * 100)
	}

	if (!startsVertical) {
		return { preset, adjust, transform: transformXml(Math.min(start.x, end.x), Math.min(start.y, end.y), length, Math.abs(across), { flipH: along < 0, flipV: across < 0 }) }
	}
	// Rotate by a quarter turn around the center, as PowerPoint does
	const center = { x: start.x + dx / 2, y: start.y + dy / 2 }
	const isDown = along >= 0
	return {
		preset,
		adjust,
		transform: transformXml(center.x - length / 2, center.y - Math.abs(across) / 2, length, Math.abs(across), { rot: (isDown ? 90 : 270) * 60000, flipV: isDown ? across > 0 : across < 0 }),
	}
}
