/** Default text styles, which apply to anything without a style of its own */

import { el, val } from '../utils/xml'

interface LevelStyle {
	align?: 'ctr' | 'l'
	font: 'major' | 'minor'
	/** Font size by level (points). The last one applies to all remaining levels */
	sizes: number[]
	/** Bullets by level, like `sizes` */
	bullets?: string[]
	/** Space before paragraphs (percent of the line height) */
	spaceBefore?: number
}

const INDENTS = [342900, 285750, 228600]
const at = <T>(items: T[], idx: number): T => items[Math.min(idx, items.length - 1)]

/** Create `a:lvl1pPr` to `a:lvl9pPr` */
export function levelStylesXml ({ align = 'l', font, sizes, bullets, spaceBefore }: LevelStyle, levels = 9): string {
	const prefix = font === 'major' ? '+mj' : '+mn'
	return Array.from({ length: levels }, (_, level) => {
		const indent = bullets ? at(INDENTS, level) : undefined
		return el(`a:lvl${level + 1}pPr`, {
			marL: level * 457200 + (bullets ? INDENTS[0] : 0),
			indent: indent && -indent,
			algn: align,
			defTabSz: 914400,
			rtl: 0,
			eaLnBrk: 1,
			latinLnBrk: 0,
			hangingPunct: 1,
		},
		spaceBefore !== undefined && el('a:spcBef', null, val('a:spcPct', spaceBefore * 1000)),
		bullets ? '<a:buFont typeface="Arial" pitchFamily="34" charset="0"/>' + el('a:buChar', { char: at(bullets, level) }) : spaceBefore !== undefined && '<a:buNone/>',
		el('a:defRPr', { sz: at(sizes, level) * 100, kern: 1200 },
			'<a:solidFill><a:schemeClr val="tx1"/></a:solidFill>',
			['lt', 'ea', 'cs'].map((script, idx) => el(['a:latin', 'a:ea', 'a:cs'][idx], { typeface: `${prefix}-${script}` }))))
	}).join('')
}

export function masterTextStylesXml (): string {
	return el('p:txStyles', null,
		el('p:titleStyle', null, levelStylesXml({ align: 'ctr', font: 'major', sizes: [44], spaceBefore: 0 }, 1)),
		el('p:bodyStyle', null, levelStylesXml({ font: 'minor', sizes: [32, 28, 24, 20], bullets: ['•', '–', '•', '–', '»', '•'], spaceBefore: 20 })),
		el('p:otherStyle', null, '<a:defPPr><a:defRPr lang="en-US"/></a:defPPr>', levelStylesXml({ font: 'minor', sizes: [18] })))
}
