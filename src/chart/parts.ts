/** Pieces of XML used all over a chart */

import { DEF_FONT_SIZE } from '../constants'
import type { BorderProps, Color, ChartLineCap } from '../types'
import { colorXml, dashXml, solidFillXml } from '../utils/color'
import { hasOwn, toNumber } from '../utils/misc'
import { degreesToXml, fontSizeToXml, pointsToEmu } from '../utils/units'
import { el, textEl, val } from '../utils/xml'

export interface ChartFont {
	bold?: boolean
	color?: Color
	fontFace?: string
	fontSize?: number
	italic?: boolean
	/** Degrees */
	rotate?: number
	lang?: string
}

const LINE_CAPS = { flat: 'flat', round: 'rnd', square: 'sq' } as const

/** Fonts and colors which are not specified follow the theme of the presentation */
export function fontXml (tag: 'a:defRPr' | 'a:rPr', { bold, color, fontFace, fontSize, italic }: ChartFont): string {
	return el(tag, { sz: fontSizeToXml(toNumber(fontSize, 'fontSize', [1, 4000], DEF_FONT_SIZE)), b: !!bold, i: !!italic },
		color && solidFillXml(color),
		fontFace && ['latin', 'ea', 'cs'].map(script => el(`a:${script}`, { typeface: String(fontFace) })))
}

// NOTE: Rotation is only set when asked for (0 included, which is horizontal), as the default is automatic
const bodyXml = ({ rotate }: ChartFont): string =>
	el('a:bodyPr', rotate === undefined || rotate === null ? null : { rot: degreesToXml(rotate), vert: 'horz' })

/** Style of labels, legends, etc. */
export function textStyleXml (font: ChartFont): string {
	return el('c:txPr', null, bodyXml(font), '<a:lstStyle/>',
		el('a:p', null, el('a:pPr', null, fontXml('a:defRPr', font)), el('a:endParaRPr', { lang: font.lang })))
}

/** Title of a chart or axis, placed automatically unless there is a position (fractions of the chart) */
export function titleXml (title: unknown, font: ChartFont & { align?: 'left' | 'center' | 'right' }, position?: { x: number, y: number }): string {
	const algn = font.align === 'left' ? 'l' : font.align === 'right' ? 'r' : undefined
	const paragraphs = String(title).split(/\r\n|\r|\n/).map(line =>
		el('a:p', null, el('a:pPr', { algn }, fontXml('a:defRPr', font)), el('a:r', null, fontXml('a:rPr', font), textEl('a:t', line))))

	return el('c:title', null,
		el('c:tx', null, el('c:rich', null, bodyXml(font), '<a:lstStyle/>', paragraphs)),
		position && el('c:layout', null, el('c:manualLayout', null, val('c:xMode', 'edge'), val('c:yMode', 'edge'), val('c:x', position.x), val('c:y', position.y))),
		val('c:overlay', 0))
}

/** Solid fill, unless the color is `transparent` */
export function chartFillXml (color: Color, opacity = 100): string {
	return color === 'transparent' ? '<a:noFill/>' : solidFillXml(color, 100 - opacity)
}

export function chartLineXml (options: { color: Color, size: number, cap?: ChartLineCap, dash?: string, opacity?: number }): string {
	const { color, cap = 'flat', dash = 'solid', opacity = 100 } = options
	const size = toNumber(options.size, 'line size', [0, 1584], 1)
	if (size === 0 || color === 'transparent') return '<a:ln><a:noFill/></a:ln>'
	return el('a:ln', { w: pointsToEmu(size), cap: hasOwn(LINE_CAPS, cap) ? LINE_CAPS[cap] : 'flat' }, el('a:solidFill', null, colorXml(color, 100 - opacity)), dashXml(dash), '<a:round/>')
}

export function borderXml (border: BorderProps | undefined): string {
	if (!border || border.type === 'none') return ''
	return chartLineXml({ color: border.color ?? '363636', size: border.pt ?? 1, dash: border.type === 'dash' ? 'dash' : 'solid' })
}
