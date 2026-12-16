/** Creates the XML of text: body properties, paragraphs and runs */

import type { BulletProps, TextPropsOptions, TextRun } from '../types'
import { colorXml, fillXml, glowXml, solidFillXml } from '../utils/color'
import { hasOwn, inherit, oneOf, toBoolean, toNumber, warn } from '../utils/misc'
import { inchToEmu, pointsToEmu, toSides } from '../utils/units'
import { el, textEl, val } from '../utils/xml'
import { hyperlinkXml, isLinkAllowed, type XmlContext } from './context'

const ANCHORS = { top: 't', middle: 'ctr', bottom: 'b' } as const
const ALIGNMENTS = { left: 'l', center: 'ctr', right: 'r', justify: 'just' } as const
/** Other words for the same thing, as `center` and `middle` are easy to mix up */
const ALIGN_ALIASES: Record<string, keyof typeof ALIGNMENTS> = { middle: 'center', centre: 'center', justified: 'justify' }
const VALIGN_ALIASES: Record<string, keyof typeof ANCHORS> = { center: 'middle', centre: 'middle' }
/** Distance between bullet and text (points) */
const DEF_BULLET_INDENT = 27
/** Indentation per level when there is no bullet, same as PowerPoint */
const LEVEL_INDENT = 457200
const DEF_BULLET = '•'
/** Largest font size of PowerPoint (points) */
export const MAX_FONT_SIZE = 4000
/** Largest space before, after and between lines (points) */
const MAX_SPACING = 1584

const UNDERLINES = ['dash', 'dashHeavy', 'dashLong', 'dashLongHeavy', 'dbl', 'dotDash', 'dotDashHeavy', 'dotDotDash', 'dotDotDashHeavy', 'dotted', 'dottedHeavy', 'heavy', 'none', 'sng', 'wavy', 'wavyDbl', 'wavyHeavy'] as const
const NUMBER_TYPES = [
	'alphaLcParenBoth', 'alphaLcParenR', 'alphaLcPeriod', 'alphaUcParenBoth', 'alphaUcParenR', 'alphaUcPeriod', 'arabicParenBoth', 'arabicParenR', 'arabicPeriod', 'arabicPlain',
	'romanLcParenBoth', 'romanLcParenR', 'romanLcPeriod', 'romanUcParenBoth', 'romanUcParenR', 'romanUcPeriod',
] as const
const VERTICAL = ['eaVert', 'horz', 'mongolianVert', 'vert', 'vert270', 'wordArtVert', 'wordArtVertRtl'] as const

/** @returns `l`, `ctr`, `r` or `just` */
export function alignXml (align: unknown): typeof ALIGNMENTS[keyof typeof ALIGNMENTS] | undefined {
	const alias = typeof align === 'string' && hasOwn(ALIGN_ALIASES, align) ? ALIGN_ALIASES[align] : align
	const name = oneOf(alias, ['left', 'center', 'right', 'justify'], undefined, 'align')
	return name && ALIGNMENTS[name]
}

/** @returns `t`, `ctr` or `b` */
export function anchorXml (valign: unknown): typeof ANCHORS[keyof typeof ANCHORS] | undefined {
	const alias = typeof valign === 'string' && hasOwn(VALIGN_ALIASES, valign) ? VALIGN_ALIASES[valign] : valign
	const name = oneOf(alias, ['top', 'middle', 'bottom'], undefined, 'valign')
	return name && ANCHORS[name]
}

/** @returns font size in hundredths of a point */
export function fontSizeXml (fontSize: unknown): number | undefined {
	// The smallest size would be there without being seen, so nothing at all is not corrected to that
	if (typeof fontSize === 'number' && fontSize <= 0) {
		warn(`\`fontSize\` should be 1 to ${MAX_FONT_SIZE} points, so ${fontSize} is ignored`)
		return undefined
	}
	const size = toNumber(fontSize, 'fontSize', [1, MAX_FONT_SIZE])
	return size === undefined ? undefined : Math.round(size * 100)
}

/** Fonts are set for all scripts, as the text decides which one applies */
const fontXml = (fontFace: unknown): string[] | false => fontFace !== undefined && fontFace !== null && fontFace !== '' && ['latin', 'ea', 'cs'].map(script => el(`a:${script}`, { typeface: String(fontFace) }))

/** Names which fonts give to their weights, as in `Figtree SemiBold`. 400 is the regular face, and 700 is the bold of `bold: true` */
const WEIGHT_NAMES: Record<number, string> = { 100: 'Thin', 200: 'ExtraLight', 300: 'Light', 500: 'Medium', 600: 'SemiBold', 800: 'ExtraBold', 900: 'Black' }

/** Name of the font face for `fontWeight`: `Figtree` and `600` give `Figtree SemiBold` */
function weightFace (opts: TextPropsOptions): { face: unknown, bold: unknown } {
	const { fontFace, fontWeight, bold } = opts
	if (fontWeight === undefined || fontWeight === null) return { face: fontFace, bold }
	const weight = toNumber(fontWeight, 'fontWeight', [100, 900])
	if (weight === undefined) return { face: fontFace, bold }
	const rounded = Math.round(weight / 100) * 100
	if (rounded !== weight) warn(`\`fontWeight\` is ${weight}. Use 100, 200, 300, 400, 500, 600, 700, 800 or 900`)
	if (fontFace === undefined || fontFace === null || fontFace === '') {
		if (rounded !== 400 && rounded !== 700) warn(`\`fontWeight: ${rounded}\` needs a \`fontFace\`, because a weight such as semibold is the name of a font face. It is ignored`)
		return { face: fontFace, bold: rounded >= 700 ? true : rounded === 400 ? false : bold }
	}
	if (rounded === 400) return { face: fontFace, bold: false }
	if (rounded === 700) return { face: fontFace, bold: true }
	return { face: `${String(fontFace)} ${WEIGHT_NAMES[rounded] ?? ''}`.trim(), bold: false }
}

// Runs =============================================================================================

/** Create run properties: `a:rPr` for runs, `a:endParaRPr` for empty lines, and `a:defRPr` for defaults */
export function runPropsXml (ctx: XmlContext, tag: 'a:defRPr' | 'a:endParaRPr' | 'a:rPr', opts: TextPropsOptions): string {
	const { underline, strike } = opts
	const { face, bold } = weightFace(opts)
	const hyperlink = tag === 'a:rPr' && isLinkAllowed(ctx, opts.hyperlink) ? opts.hyperlink : undefined
	const underlineStyle = underline && typeof underline === 'object'
		? oneOf(underline.style, UNDERLINES, 'sng', 'underline.style')
		: underline ? 'sng' : underline === false ? 'none' : undefined
	const charSpacing = toNumber(opts.charSpacing, 'charSpacing', [-MAX_FONT_SIZE, MAX_FONT_SIZE])
	const baseline = toNumber(opts.baseline, 'baseline', [-1000, 1000])

	const attrs = {
		lang: String(opts.lang ?? ctx.lang),
		sz: fontSizeXml(opts.fontSize),
		b: toBoolean(bold),
		i: toBoolean(opts.italic),
		u: underlineStyle ?? (hyperlink ? 'sng' : undefined),
		strike: strike === true ? 'sngStrike' : strike === false ? 'noStrike' : oneOf(strike, ['sngStrike', 'dblStrike', 'noStrike'], undefined, 'strike'),
		// IMPORTANT: Kerning undoes the effect of character spacing
		kern: charSpacing ? 0 : undefined,
		spc: charSpacing ? Math.round(charSpacing * 100) : undefined,
		baseline: baseline ? Math.round(baseline * 1000) : opts.subscript ? -40000 : opts.superscript ? 30000 : undefined,
	}
	const fill = opts.textFill ? fillXml(opts.textFill) : opts.color || opts.transparency ? solidFillXml(opts.color ?? 'tx1', opts.transparency) : ''
	// Links have the color of the theme, unless this extension tells otherwise
	const linkColor = fill && '<a:extLst><a:ext uri="{A12FA001-AC4F-418D-AE19-62706E023703}"><ahyp:hlinkClr xmlns:ahyp="http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor" val="tx"/></a:ext></a:extLst>'

	return el(tag, attrs,
		opts.outline && el('a:ln', { w: pointsToEmu(toNumber(opts.outline.size, 'outline.size', [0, MAX_SPACING], 0.75)) }, solidFillXml(opts.outline.color ?? 'FFFFFF')),
		fill,
		opts.glow && el('a:effectLst', null, glowXml(opts.glow)),
		opts.highlight && el('a:highlight', null, colorXml(opts.highlight)),
		typeof underline === 'object' && underline?.color && el('a:uFill', null, solidFillXml(underline.color)),
		fontXml(face),
		hyperlinkXml(ctx, hyperlink, linkColor))
}

// Paragraphs =======================================================================================

/** More tab stops than this do not fit on a line */
const MAX_TAB_STOPS = 100

/** The rest of a list item which started in another text box: it lines up with the text of the list, and has no bullet of its own */
export interface ContinuedBullet extends BulletProps { continued?: boolean }

function bulletXml (bullet: boolean | ContinuedBullet | undefined, level: number): { marL?: number, indent?: number, xml: string } {
	if (bullet === undefined || bullet === null) return { xml: '' }
	if (bullet === false) return { marL: level * LEVEL_INDENT, indent: 0, xml: '<a:buNone/>' }

	const options: ContinuedBullet = typeof bullet === 'object' ? bullet : {}
	const indent = pointsToEmu(toNumber(options.indent, 'bullet.indent', [0, 1000], DEF_BULLET_INDENT))
	if (options.continued) return { marL: indent * (level + 1), indent: 0, xml: '<a:buNone/>' }
	let character = DEF_BULLET
	if (options.characterCode) {
		const code = parseInt(options.characterCode, 16)
		if (/^[0-9a-f]{4,6}$/i.test(options.characterCode) && code <= 0x10ffff) character = String.fromCodePoint(code)
		else warn(`Invalid \`bullet.characterCode\`: "${String(options.characterCode)}". Use a hexadecimal Unicode value, such as '25BA'`)
	}

	return {
		marL: indent * (level + 1),
		indent: -indent,
		xml: [
			options.color ? el('a:buClr', null, colorXml(options.color)) : '',
			oneOf(options.type, ['bullet', 'number'], 'bullet', 'bullet.type') === 'number'
				? '<a:buFont typeface="+mj-lt"/>' + el('a:buAutoNum', {
					type: oneOf(options.numberType, NUMBER_TYPES, 'arabicPeriod', 'bullet.numberType'),
					startAt: Math.round(toNumber(options.numberStartAt, 'bullet.numberStartAt', [1, 32767], 1)),
				})
				: '<a:buFont typeface="Arial"/>' + el('a:buChar', { char: character }),
		].join(''),
	}
}

/** Create paragraph properties. The order of elements is fixed: PowerPoint ignores anything out of order */
function paragraphPropsXml (tag: string, opts: TextPropsOptions, level: number, ...children: string[]): string {
	const bullet = bulletXml(opts.bullet, level)
	const isParagraph = tag === 'a:pPr'
	const attrs = {
		marL: bullet.marL,
		lvl: isParagraph && level > 0 ? level : undefined,
		indent: bullet.indent,
		algn: alignXml(opts.align),
		rtl: opts.rtlMode || undefined,
	}
	const spacing = (name: string, option: 'lineSpacing' | 'paraSpaceAfter' | 'paraSpaceBefore'): string | false => {
		const points = toNumber(opts[option], option, [0, MAX_SPACING])
		return points !== undefined && el(name, null, val('a:spcPts', Math.round(points * 100)))
	}
	const multiple = opts.lineSpacing ? undefined : toNumber(opts.lineSpacingMultiple, 'lineSpacingMultiple', [0, 132])
	const allStops = Array.isArray(opts.tabStops) ? opts.tabStops : []
	if (allStops.length > MAX_TAB_STOPS) warn(`\`tabStops\` has ${allStops.length} positions, of which the first ${MAX_TAB_STOPS} are used`)
	const tabStops = allStops.slice(0, MAX_TAB_STOPS)

	const xml = el(tag, attrs,
		opts.lineSpacing ? spacing('a:lnSpc', 'lineSpacing') : !!multiple && el('a:lnSpc', null, val('a:spcPct', Math.round(multiple * 100000))),
		spacing('a:spcBef', 'paraSpaceBefore'),
		spacing('a:spcAft', 'paraSpaceAfter'),
		bullet.xml,
		tabStops.length > 0 && el('a:tabLst', null, tabStops.map(stop => el('a:tab', {
			pos: inchToEmu(toNumber(stop?.position, 'tabStops.position', [0, 200], 0)),
			algn: oneOf(stop?.alignment, ['l', 'r', 'ctr', 'dec'], 'l', 'tabStops.alignment'),
		}))),
		...children)
	return isParagraph && xml === '<a:pPr/>' ? '' : xml
}

const getLevel = (opts: TextPropsOptions): number => Math.min(8, Math.max(0, Math.round(Number(opts.indentLevel) || 0)))

/** Default style of a placeholder, at every level */
export function listStyleXml (ctx: XmlContext, opts: TextPropsOptions): string {
	// The bullets of the slide master only apply when asked for
	const options = { ...opts, bullet: opts.bullet ?? false, hyperlink: undefined }
	return el('a:lstStyle', null, Array.from({ length: 9 }, (_, level) => paragraphPropsXml(`a:lvl${level + 1}pPr`, options, level, runPropsXml(ctx, 'a:defRPr', options))))
}

/** Group runs into paragraphs. Besides line-breaks, a bullet or another alignment also starts a new one */
function toParagraphs (runs: TextRun[], defaultAlign: TextPropsOptions['align']): TextRun[][] {
	const paragraphs: TextRun[][] = []
	let current: TextRun[] | undefined
	for (const run of runs) {
		const { align, bullet } = run.options
		const previous = current?.[current.length - 1].options
		// A paragraph has the alignment of its first text. Text without characters only ends the line it is on, so it does not decide
		const lead = current?.find(item => item.text !== '') ?? current?.find(item => item.options.align !== undefined)
		const isOtherAlign = !!lead && (run.text !== '' || align !== undefined) && (align ?? defaultAlign) !== (lead.options.align ?? defaultAlign)
		if (!current || !previous || previous.breakLine || bullet || isOtherAlign) paragraphs.push(current = [])
		current.push(run)
	}
	return paragraphs.length > 0 ? paragraphs : [[{ text: '', options: {} }]]
}

/**
 * Create `a:p` elements
 * @param defaults - options applying to all runs, unless they have their own
 */
export function paragraphsXml (ctx: XmlContext, runs: TextRun[], defaults: TextPropsOptions): string {
	// Line-breaks belong to a single run, and links have the color of the theme unless they have their own
	const textDefaults = { ...defaults, breakLine: undefined, softBreakBefore: undefined }
	const linkDefaults = { ...textDefaults, color: undefined, transparency: undefined }

	return toParagraphs(runs, defaults.align).map(paragraph => {
		const items = paragraph.map(({ text, options }) => {
			const isLink = isLinkAllowed(ctx, options.hyperlink ?? defaults.hyperlink)
			return { text, options: inherit<TextPropsOptions>(isLink ? linkDefaults : textDefaults, options) }
		})
		// The paragraph has the look of the first text which has characters
		const first = (items.find(item => item.text !== '') ?? items[0]).options
		const last = items[items.length - 1].options

		return el('a:p', null,
			paragraphPropsXml('a:pPr', first, getLevel(first)),
			items.map(({ text, options }, idx) => [
				idx > 0 && options.softBreakBefore && el('a:br', null, runPropsXml(ctx, 'a:rPr', { ...options, hyperlink: undefined })),
				// Empty lines get their height from `endParaRPr` below
				text !== '' && el('a:r', null, runPropsXml(ctx, 'a:rPr', options), textEl('a:t', text)),
			]),
			el('a:endParaRPr', { lang: String(last.lang ?? ctx.lang), sz: fontSizeXml(last.fontSize) }, fontXml(weightFace(last).face)))
	}).join('')
}

/** Create a paragraph without text, which every text body needs at least one of */
export const emptyParagraphXml = (ctx: Pick<XmlContext, 'lang'>): string => el('a:p', null, el('a:endParaRPr', { lang: ctx.lang }))

// Body =============================================================================================

/**
 * @param isPlaceholder - placeholders only override what is set, as they inherit everything else
 * @param fontScale - how much smaller the text has to be to fit its box (0-1), for `fit: 'shrink'`
 */
export function bodyPropsXml (opts: TextPropsOptions, isPlaceholder: boolean, fontScale = 1): string {
	const hasMargin = opts.margin !== undefined && opts.margin !== null
	const [top, right, bottom, left] = toSides(opts.margin, [0, 0, 0, 0]).map(pointsToEmu)
	const columns = toNumber(opts.columns, 'columns', [1, 16])
	const columnSpacing = toNumber(opts.columnSpacing, 'columnSpacing', [0, MAX_SPACING])
	const fit = oneOf(opts.fit, ['none', 'shrink', 'resize'], 'none', 'fit')
	const attrs = {
		vert: oneOf(opts.vert, VERTICAL, undefined, 'vert'),
		wrap: opts.wrap === false ? 'none' : isPlaceholder ? undefined : 'square',
		...(hasMargin ? { lIns: left, tIns: top, rIns: right, bIns: bottom } : {}),
		rtlCol: isPlaceholder ? undefined : 0,
		numCol: columns === undefined ? undefined : Math.round(columns),
		spcCol: columnSpacing === undefined ? undefined : pointsToEmu(columnSpacing),
		anchor: anchorXml(opts.valign) ?? (isPlaceholder ? undefined : 'ctr'),
	}
	// PowerPoint only works out the scale when the text is edited: until then, it uses this one
	const autofit = el('a:normAutofit', { fontScale: fontScale < 1 ? Math.round(fontScale * 100) * 1000 : undefined })
	return el('a:bodyPr', attrs, fit === 'shrink' ? autofit : fit === 'resize' ? '<a:spAutoFit/>' : '')
}
