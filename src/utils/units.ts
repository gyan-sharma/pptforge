import type { Coord, Margin, PresLayout } from '../types'
import { describe } from './misc'

/** English Metric Units per inch, the unit of every position and size in OOXML */
export const EMU = 914400
/** EMU per point */
export const ONEPT = 12700
/** Nothing in a presentation is further away than this (inches), and files cannot hold much larger numbers */
const MAX_INCHES = 100000
/** Largest margin (points, or inches for the ones of slides) */
const MAX_MARGIN = 4000

export type Sides = [top: number, right: number, bottom: number, left: number]

export const inchToEmu = (inches: number | string): number => Math.round(Number(inches) * EMU)
export const pointsToEmu = (points: number | string): number => Math.round((Number(points) || 0) * ONEPT)
/** Font sizes are measured in hundredths of a point */
export const fontSizeToXml = (points: number): number => Math.round(points * 100)
/** Percentages are measured in thousandths of a percent */
export const percentToXml = (percent: number): number => Math.round(percent * 1000)

/** Turn any angle into one from 0 up to (but not including) 360 degrees */
export function wrapDegrees (degrees: unknown): number {
	const angle = Number(degrees)
	return Number.isFinite(angle) ? ((angle % 360) + 360) % 360 : 0
}

/** Angles are measured in 60,000ths of a degree */
export function degreesToXml (degrees: number): number {
	const angle = Number(degrees)
	if (!Number.isFinite(angle)) return 0
	return Math.round((Math.abs(angle) > 360 ? angle % 360 : angle) * 60000)
}

export function isFiniteNumber (value: unknown): value is number {
	return typeof value === 'number' && Number.isFinite(value)
}

/** Read inches (`1.5`, or `'1.5'`) or a percentage (`'50%'`). Units such as `'100px'` are not understood, so they are not a coordinate */
function readCoord (value: unknown): { number: number, isPercent: boolean } | undefined {
	if (typeof value === 'number') return Number.isFinite(value) && Math.abs(value) <= MAX_INCHES ? { number: value, isPercent: false } : undefined
	if (typeof value !== 'string') return undefined

	const text = value.trim()
	const isPercent = text.endsWith('%')
	const digits = isPercent ? text.slice(0, -1).trim() : text
	const number = digits === '' ? NaN : Number(digits)
	return Number.isFinite(number) && Math.abs(number) <= MAX_INCHES ? { number, isPercent } : undefined
}

export const isCoord = (value: unknown): value is Coord => readCoord(value) !== undefined

export const COORD_HINT = 'Use inches (1.5) or a percentage of the slide (\'50%\')'

/**
 * Convert a coordinate to EMU
 * @param value - inches (`1.5`) or percentage of the slide (`'50%'`)
 * @param axis - percentages refer to the slide width (X) or height (Y)
 * @param fallback - inches used when there is no value
 */
export function coordToEmu (value: Coord | null | undefined, axis: 'X' | 'Y', layout: Pick<PresLayout, 'width' | 'height'>, fallback = 0): number {
	if (value === undefined || value === null) return inchToEmu(fallback)

	const coord = readCoord(value)
	if (!coord) throw new Error(`Invalid position or size: ${describe(value)}. ${COORD_HINT}`)
	return coord.isPercent ? Math.round((coord.number / 100) * (axis === 'X' ? layout.width : layout.height)) : inchToEmu(coord.number)
}

/** Convert a margin to its four sides (top, right, bottom, left) */
export function toSides (margin: Margin | null | undefined, fallback: Sides): Sides {
	const limit = (value: unknown): number => Math.min(MAX_MARGIN, Math.max(-MAX_MARGIN, Number(value) || 0))
	if (isFiniteNumber(margin)) return [limit(margin), limit(margin), limit(margin), limit(margin)]
	if (Array.isArray(margin)) return [0, 1, 2, 3].map(side => limit(margin[side])) as Sides
	return fallback
}
