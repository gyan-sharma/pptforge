import { DEF_FONT_COLOR } from '../constants'
import type { Color, GradientProps, ShadowProps, ShapeFillProps, ShapeLineProps, TextGlowProps } from '../types'
import { clamp, describe, oneOf, toBoolean, toNumber, warn } from './misc'
import { degreesToXml, percentToXml, pointsToEmu, wrapDegrees } from './units'
import { el, val } from './xml'

const THEME_COLORS = ['tx1', 'tx2', 'bg1', 'bg2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink']
/** EX: `accent1+40%` is 40% lighter, `accent1-25%` is 25% darker */
const SHADE = /^(\w+)\s*([+-])\s*(\d{1,3})%$/
const HEX_COLOR = /^#?([0-9a-f]{6})$/i
const HEX_COLOR_SHORT = /^#?([0-9a-f])([0-9a-f])([0-9a-f])$/i

/**
 * Normalise a color
 * @returns 6-digit uppercase hex or a theme color (which can have a shade), `undefined` when it is neither
 */
export function parseColor (color: unknown): string | undefined {
	const value = String(color ?? '').trim()
	const [, name, sign, percent] = SHADE.exec(value) ?? []
	if (THEME_COLORS.includes(value)) return value
	if (THEME_COLORS.includes(name) && Number(percent) <= 100) return `${name}${sign}${percent}%`
	return HEX_COLOR.exec(value)?.[1].toUpperCase() ?? HEX_COLOR_SHORT.exec(value)?.slice(1).map(digit => digit + digit).join('').toUpperCase()
}

/**
 * Create a color element
 * @param color - hex (`'FF3399'`), theme color (`'accent1'`) or shade (`'accent1+40%'`)
 * @param transparency - percent, from 0 (opaque) to 100 (invisible)
 */
export function colorXml (color: Color | undefined, transparency = 0): string {
	let value = parseColor(color)
	if (!value) {
		warn(`Invalid color: ${describe(color)}. Using "${DEF_FONT_COLOR}" (use 6-digit hex like 'FF3399', or \`pptx.SchemeColor\`)`)
		value = DEF_FONT_COLOR
	}
	const [, name, sign, percent] = SHADE.exec(value) ?? []
	// PowerPoint defines the shades in its color picker like this as well
	const shade = name && [
		val('a:lumMod', percentToXml(100 - Number(percent))),
		sign === '+' && val('a:lumOff', percentToXml(Number(percent))),
	]
	const alpha = transparency ? val('a:alpha', percentToXml(100 - clamp(transparency, 0, 100, 0))) : ''
	return el(name || THEME_COLORS.includes(value) ? 'a:schemeClr' : 'a:srgbClr', { val: name ?? value }, shade, alpha)
}

/**
 * Estimate what a color looks like
 * @param theme - hex value of each theme color
 * @returns red, green and blue (0-1), or `undefined` for an invalid color
 */
export function toRgb (color: Color | undefined, theme: Record<string, string>): number[] | undefined {
	const value = parseColor(color)
	if (!value) return undefined
	const [, name = value, sign, percent = 0] = SHADE.exec(value) ?? []
	const amount = Number(percent) / 100
	const hex = theme[name] ?? name
	return [0, 2, 4].map(start => parseInt(hex.slice(start, start + 2), 16) / 255).map(part => (sign === '+' ? part + (1 - part) * amount : part * (1 - amount)))
}

export function solidFillXml (color: Color | undefined, transparency = 0): string {
	return el('a:solidFill', null, colorXml(color, transparency))
}

/** Create the fill of a shape, text, table cell, background or line: a color, gradient or pattern */
export function fillXml (fill: Color | ShapeFillProps | null | undefined): string {
	if (!fill) return ''
	if (typeof fill === 'string') return solidFillXml(fill)
	if (typeof fill !== 'object' || Array.isArray(fill)) {
		warn(`Invalid fill: ${describe(fill)}. It is ignored (use a color like 'FF3399', or an object like { color: 'FF3399', transparency: 50 })`)
		return ''
	}
	if (fill.type === 'none') return '<a:noFill/>'
	if (fill.gradient) return gradientXml(fill.gradient, fill.transparency)
	if (fill.pattern) {
		const { type, color, background } = fill.pattern
		return el('a:pattFill', { prst: oneOf(type, PATTERNS, 'pct50', 'pattern.type') },
			el('a:fgClr', null, colorXml(color ?? fill.color, fill.transparency)),
			el('a:bgClr', null, colorXml(background ?? 'FFFFFF', fill.transparency)))
	}
	return fill.color ? solidFillXml(fill.color, fill.transparency) : ''
}

const PATTERNS = [
	'cross', 'dashDnDiag', 'dashHorz', 'dashUpDiag', 'dashVert', 'diagBrick', 'diagCross', 'divot', 'dkDnDiag', 'dkHorz', 'dkUpDiag', 'dkVert', 'dnDiag', 'dotDmnd', 'dotGrid',
	'horz', 'horzBrick', 'lgCheck', 'lgConfetti', 'lgGrid', 'ltDnDiag', 'ltHorz', 'ltUpDiag', 'ltVert', 'narHorz', 'narVert', 'openDmnd', 'pct5', 'pct10', 'pct20', 'pct25', 'pct30',
	'pct40', 'pct50', 'pct60', 'pct70', 'pct75', 'pct80', 'pct90', 'plaid', 'shingle', 'smCheck', 'smConfetti', 'smGrid', 'solidDmnd', 'sphere', 'trellis', 'upDiag', 'vert', 'wave',
	'wdDnDiag', 'wdUpDiag', 'weave', 'zigZag',
] as const

/** PowerPoint itself goes up to 10 */
const MAX_GRADIENT_STOPS = 100

function gradientXml (gradient: GradientProps, transparency?: number): string {
	const { stops } = gradient
	const type = oneOf(gradient.type, ['linear', 'radial', 'rectangular'], 'linear', 'gradient.type')
	const angle = toNumber(gradient.angle, 'gradient.angle', undefined, 0)
	if (!Array.isArray(stops) || stops.length < 2) throw new Error('A gradient requires at least two `stops`. Ex: `{ gradient: { stops: [\'FF3399\', \'3366FF\'] } }`')
	if (stops.length > MAX_GRADIENT_STOPS) throw new Error(`A gradient cannot have more than ${MAX_GRADIENT_STOPS} \`stops\`, and this one has ${stops.length}`)

	const stopsXml = stops
		.map((stop, idx) => {
			const item = typeof stop === 'object' && stop !== null ? stop : { color: stop }
			return { transparency, ...item, position: clamp(item.position, 0, 100, (idx / (stops.length - 1)) * 100) }
		})
		.sort((a, b) => a.position - b.position)
		.map(stop => el('a:gs', { pos: percentToXml(stop.position) }, colorXml(stop.color, stop.transparency)))

	return el('a:gradFill', { rotWithShape: 1 },
		el('a:gsLst', null, stopsXml),
		type === 'linear'
			? el('a:lin', { ang: degreesToXml(wrapDegrees(angle)), scaled: 0 })
			: el('a:path', { path: type === 'radial' ? 'circle' : 'rect' }, '<a:fillToRect l="50000" t="50000" r="50000" b="50000"/>'))
}

const DASHES = ['solid', 'dash', 'dashDot', 'dot', 'lgDash', 'lgDashDot', 'lgDashDotDot', 'sysDash', 'sysDashDot', 'sysDashDotDot', 'sysDot'] as const
export const dashXml = (dash: string | undefined): string => val('a:prstDash', oneOf(dash, DASHES, 'solid', 'dashType'))

const ARROWS = ['none', 'arrow', 'diamond', 'oval', 'stealth', 'triangle'] as const
const arrowXml = (tag: 'a:headEnd' | 'a:tailEnd', type: string | undefined): string => (type ? el(tag, { type: oneOf(type, ARROWS, 'none', 'arrowType') }) : '')

/** Create the outline of a shape or image */
export function lineXml (line: ShapeLineProps): string {
	if (line.type === 'none') return '<a:ln><a:noFill/></a:ln>'
	return el('a:ln', { w: pointsToEmu(toNumber(line.width, 'line.width', [0, 1584], 1)) },
		fillXml(line),
		dashXml(line.dashType),
		arrowXml('a:headEnd', line.beginArrowType),
		arrowXml('a:tailEnd', line.endArrowType))
}

/** Shadow used by text, shapes and images, unless overridden */
export const DEF_TEXT_SHADOW = { type: 'outer', blur: 8, offset: 4, angle: 270, color: '000000', opacity: 0.75, rotateWithShape: false } as const
/** Shadow used by chart bars, lines, etc., unless overridden */
export const DEF_CHART_SHADOW = { type: 'outer', blur: 3, offset: 1.8, angle: 90, color: '000000', opacity: 0.35, rotateWithShape: true } as const

/** Create an effect list containing a shadow. An empty list (no options or `none`) removes the one set by the theme */
export function shadowXml (shadow: ShadowProps | null | undefined, defaults: Required<ShadowProps>): string {
	if (!shadow || typeof shadow !== 'object' || shadow.type === 'none') return '<a:effectLst/>'

	const type = oneOf(shadow.type, ['outer', 'inner'], 'outer', 'shadow.type')
	const opacity = clamp(shadow.opacity, 0, 1, defaults.opacity)
	const attrs = {
		blurRad: pointsToEmu(clamp(shadow.blur, 0, 100, defaults.blur)),
		dist: pointsToEmu(clamp(shadow.offset, 0, 200, defaults.offset)),
		dir: degreesToXml(clamp(shadow.angle, 0, 359, defaults.angle)),
		// IMPORTANT: PowerPoint needs to repair files having these attributes on inner shadows
		...(type === 'outer' ? { algn: 'bl', rotWithShape: toBoolean(shadow.rotateWithShape) ?? defaults.rotateWithShape } : {}),
	}
	return el('a:effectLst', null, el(`a:${type}Shdw`, attrs, colorXml(shadow.color ?? defaults.color, (1 - opacity) * 100)))
}

export function glowXml (glow: TextGlowProps): string {
	return el('a:glow', { rad: pointsToEmu(toNumber(glow.size, 'glow.size', [0, 1000], 8)) }, colorXml(glow.color ?? 'FFFFFF', (1 - clamp(glow.opacity, 0, 1, 0.75)) * 100))
}
