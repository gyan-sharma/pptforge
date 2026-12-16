/** Reads the path data of SVG images (the `d` of a `<path>`), so drawings and icons can be shapes */

import type { ShapePoint } from '../types'
import { describe } from './misc'

/** A drawing of an icon has a few hundred characters, and a detailed map some thousands */
const MAX_LENGTH = 200000
const MAX_POINTS = 20000

/** Number of values which each command takes */
const VALUES: Record<string, number> = { M: 2, L: 2, H: 1, V: 1, C: 6, S: 4, Q: 4, T: 2, A: 7, Z: 0 }
const EXAMPLE = 'Use the path data of an SVG image, such as \'M 0 0 L 10 0 L 10 10 Z\''

type Position = [x: number, y: number]

/**
 * Curves which together are an arc of an ellipse, as SVG describes one: by its ends
 * @see https://www.w3.org/TR/SVG2/implnote.html#ArcImplementationNotes
 */
function arcToCurves ([x1, y1]: Position, rx: number, ry: number, rotation: number, isLarge: boolean, isClockwise: boolean, [x2, y2]: Position): Array<[Position, Position, Position]> {
	const angle = (rotation * Math.PI) / 180
	const [cos, sin] = [Math.cos(angle), Math.sin(angle)]
	// Half of the way between the ends, as seen by the ellipse
	const [dx, dy] = [(x1 - x2) / 2, (y1 - y2) / 2]
	const [px, py] = [cos * dx + sin * dy, -sin * dx + cos * dy]
	// An ellipse which is too small to reach both ends is made larger
	const scale = Math.sqrt(Math.max(1, (px * px) / (rx * rx) + (py * py) / (ry * ry)))
	const [a, b] = [Math.abs(rx) * scale, Math.abs(ry) * scale]

	const numerator = a * a * b * b - a * a * py * py - b * b * px * px
	const factor = (isLarge === isClockwise ? -1 : 1) * Math.sqrt(Math.max(0, numerator) / (a * a * py * py + b * b * px * px))
	const [cx, cy] = [(factor * a * py) / b, (-factor * b * px) / a]
	const center: Position = [cos * cx - sin * cy + (x1 + x2) / 2, sin * cx + cos * cy + (y1 + y2) / 2]

	const start = Math.atan2((py - cy) / b, (px - cx) / a)
	let sweep = Math.atan2((-py - cy) / b, (-px - cx) / a) - start
	if (isClockwise && sweep < 0) sweep += 2 * Math.PI
	if (!isClockwise && sweep > 0) sweep -= 2 * Math.PI

	// A curve follows a quarter of a circle closely, and less of it even better
	const count = Math.max(1, Math.ceil(Math.abs(sweep) / (Math.PI / 2) - 1e-9))
	const step = sweep / count
	const handle = (4 / 3) * Math.tan(step / 4)
	const at = (theta: number, direction: number): Position => {
		const [x, y] = [a * (Math.cos(theta) - direction * handle * Math.sin(theta)), b * (Math.sin(theta) + direction * handle * Math.cos(theta))]
		return [cos * x - sin * y + center[0], sin * x + cos * y + center[1]]
	}
	return Array.from({ length: count }, (_, idx) => {
		const [from, to] = [start + idx * step, start + (idx + 1) * step]
		return [at(from, 1), at(to, -1), idx === count - 1 ? [x2, y2] : at(to, 0)]
	})
}

/** How positions of the drawing become inches of the shape */
function readViewBox (viewBox: unknown, size: { width: number, height: number }): { left: number, top: number, scaleX: number, scaleY: number } {
	if (viewBox === undefined || viewBox === null) return { left: 0, top: 0, scaleX: 1, scaleY: 1 }
	const box = Array.isArray(viewBox) ? viewBox.map(Number) : []
	const [left, top, width, height] = box.length === 2 ? [0, 0, ...box] : box
	if (![2, 4].includes(box.length) || !box.every(Number.isFinite) || !(width > 0 && height > 0)) {
		throw new Error(`\`viewBox\` should be the width and height of the drawing, such as [24, 24], or the four numbers of the \`viewBox\` of an SVG image, not ${describe(viewBox)}`)
	}
	return { left, top, scaleX: size.width / width, scaleY: size.height / height }
}

/**
 * Read `svgPath`
 * @param viewBox - part of the drawing which is stretched over the shape. Without one, positions are inches
 * @param size - size of the shape (inches)
 * @returns points in inches from the top left corner of the shape
 */
export function readSvgPath (path: unknown, viewBox: unknown, size: { width: number, height: number }): ShapePoint[] {
	if (typeof path !== 'string' || !path.trim()) throw new Error(`\`svgPath\` should be text, not ${describe(path)}. ${EXAMPLE}`)
	if (path.length > MAX_LENGTH) throw new Error(`\`svgPath\` cannot have more than ${MAX_LENGTH} characters, and this one has ${path.length}`)

	const { left, top, scaleX, scaleY } = readViewBox(viewBox, size)
	const toPoint = ([x, y]: Position): { x: number, y: number } => ({ x: (x - left) * scaleX, y: (y - top) * scaleY })

	const points: ShapePoint[] = []
	const add = (point: ShapePoint): void => {
		if (points.length >= MAX_POINTS) throw new Error(`\`svgPath\` cannot have more than ${MAX_POINTS} lines and curves`)
		points.push(point)
	}
	const cubic = (first: Position, second: Position, end: Position): void => {
		const [{ x: x1, y: y1 }, { x: x2, y: y2 }] = [toPoint(first), toPoint(second)]
		add({ ...toPoint(end), curve: { type: 'cubic', x1, y1, x2, y2 } })
	}

	let pos = 0
	const skip = (): void => {
		while (pos < path.length && /[\s,]/.test(path[pos])) pos++
	}
	const NUMBER = /[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?/y
	const readNumber = (command: string): number => {
		skip()
		NUMBER.lastIndex = pos
		const match = NUMBER.exec(path)
		if (!match) throw new Error(`\`svgPath\` should have ${VALUES[command.toUpperCase()]} numbers after each "${command}", but has ${describe(path.slice(pos, pos + 12))} at position ${pos}. ${EXAMPLE}`)
		pos = NUMBER.lastIndex
		return Number(match[0])
	}
	/** The two choices of an arc are often written without anything in between: `a5 5 0 015 5` */
	const readFlag = (command: string): boolean => {
		skip()
		if (path[pos] !== '0' && path[pos] !== '1') throw new Error(`\`svgPath\` should have 0 or 1 for the two choices of "${command}", but has ${describe(path.slice(pos, pos + 12))} at position ${pos}`)
		return path[pos++] === '1'
	}

	let current: Position = [0, 0]
	let start: Position = [0, 0]
	/** Handle of the last curve, which the short forms (S and T) mirror */
	let handle: { kind: 'C' | 'Q', at: Position } | undefined
	let command = ''

	for (skip(); pos < path.length; skip()) {
		if (/[a-zA-Z]/.test(path[pos])) {
			command = path[pos++]
			if (!(command.toUpperCase() in VALUES)) throw new Error(`\`svgPath\` has an unknown command "${command}" at position ${pos - 1}. ${EXAMPLE}`)
		}
		else if (!command) throw new Error(`\`svgPath\` should start with "M" and a position. ${EXAMPLE}`)
		// More numbers after a move are lines
		else if (command.toUpperCase() === 'Z') throw new Error(`\`svgPath\` has ${describe(path.slice(pos, pos + 12))} after "${command}" at position ${pos}, where a command should be. ${EXAMPLE}`)
		if (points.length === 0 && command.toUpperCase() !== 'M') throw new Error(`\`svgPath\` should start with "M" and a position, not "${command}". ${EXAMPLE}`)

		const kind = command.toUpperCase()
		const isRelative = command !== kind
		const [baseX, baseY] = isRelative ? current : [0, 0]
		const readPosition = (): Position => [baseX + readNumber(command), baseY + readNumber(command)]
		let nextHandle: typeof handle

		switch (kind) {
			case 'M':
				current = start = readPosition()
				add({ ...toPoint(current), moveTo: true })
				command = isRelative ? 'l' : 'L'
				break
			case 'L':
				current = readPosition()
				add(toPoint(current))
				break
			case 'H':
				current = [baseX + readNumber(command), current[1]]
				add(toPoint(current))
				break
			case 'V':
				current = [current[0], baseY + readNumber(command)]
				add(toPoint(current))
				break
			case 'C':
			case 'S': {
				const first: Position = kind === 'C' ? readPosition() : handle?.kind === 'C' ? [2 * current[0] - handle.at[0], 2 * current[1] - handle.at[1]] : current
				const second = readPosition()
				const end = readPosition()
				cubic(first, second, end)
				nextHandle = { kind: 'C', at: second }
				current = end
				break
			}
			case 'Q':
			case 'T': {
				const control: Position = kind === 'Q' ? readPosition() : handle?.kind === 'Q' ? [2 * current[0] - handle.at[0], 2 * current[1] - handle.at[1]] : current
				const end = readPosition()
				const { x: x1, y: y1 } = toPoint(control)
				add({ ...toPoint(end), curve: { type: 'quadratic', x1, y1 } })
				nextHandle = { kind: 'Q', at: control }
				current = end
				break
			}
			case 'A': {
				const [rx, ry, rotation] = [readNumber(command), readNumber(command), readNumber(command)]
				const [isLarge, isClockwise] = [readFlag(command), readFlag(command)]
				const end = readPosition()
				// Without a radius it is a line, and without a distance it is nothing
				if (rx === 0 || ry === 0) add(toPoint(end))
				else if (end[0] !== current[0] || end[1] !== current[1]) for (const curve of arcToCurves(current, rx, ry, rotation, isLarge, isClockwise, end)) cubic(...curve)
				current = end
				break
			}
			default:
				add({ close: true })
				current = start
				// Whatever follows starts where the outline started, as SVG does
				skip()
				if (pos < path.length && !/[mM]/.test(path[pos])) add({ ...toPoint(current), moveTo: true })
		}
		handle = nextHandle
	}
	if (points.length < 2) throw new Error(`\`svgPath\` should have at least one line or curve. ${EXAMPLE}`)
	return points
}
