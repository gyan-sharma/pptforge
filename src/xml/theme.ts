import type { ThemeProps } from '../types'
import { parseColor } from '../utils/color'
import { describe, isPlainObject, warn, within } from '../utils/misc'
import { checkOptions } from '../utils/options'
import { el, NS, XML_HEADER } from '../utils/xml'

/** Tag and default of the colors of a theme */
const THEME_COLORS = {
	dark1: ['dk1', '000000'],
	light1: ['lt1', 'FFFFFF'],
	dark2: ['dk2', '44546A'],
	light2: ['lt2', 'E7E6E6'],
	accent1: ['accent1', '4472C4'],
	accent2: ['accent2', 'ED7D31'],
	accent3: ['accent3', 'A5A5A5'],
	accent4: ['accent4', 'FFC000'],
	accent5: ['accent5', '5B9BD5'],
	accent6: ['accent6', '70AD47'],
	hyperlink: ['hlink', '0563C1'],
	followedHyperlink: ['folHlink', '954F72'],
} as const
/** Follow the colors of the operating system, such as high contrast modes */
const SYSTEM_COLORS: Record<string, string> = { dark1: 'windowText', light1: 'window' }

/** Fonts for text which the main font does not support, by script */
const SCRIPT_FONTS = 'Ethi:Nyala|Beng:Vrinda|Gujr:Shruti|Knda:Tunga|Guru:Raavi|Cans:Euphemia|Cher:Plantagenet Cherokee|Yiii:Microsoft Yi Baiti|Tibt:Microsoft Himalaya|' +
	'Thaa:MV Boli|Deva:Mangal|Telu:Gautami|Taml:Latha|Syrc:Estrangelo Edessa|Orya:Kalinga|Mlym:Kartika|Laoo:DokChampa|Sinh:Iskoola Pota|Mong:Mongolian Baiti|' +
	'Uigh:Microsoft Uighur|Geor:Sylfaen|Armn:Arial|Bugi:Leelawadee UI|Bopo:Microsoft JhengHei|Java:Javanese Text|Lisu:Segoe UI|Mymr:Myanmar Text|Nkoo:Ebrima|' +
	'Olck:Nirmala UI|Osma:Ebrima|Phag:Phagspa|Syrn:Estrangelo Edessa|Syrj:Estrangelo Edessa|Syre:Estrangelo Edessa|Sora:Nirmala UI|Tale:Microsoft Tai Le|' +
	'Talu:Microsoft New Tai Lue|Tfng:Ebrima'
const TITLE_FONTS = 'Jpan:游ゴシック Light|Hang:맑은 고딕|Hans:等线 Light|Hant:新細明體|Arab:Times New Roman|Hebr:Times New Roman|Thai:Angsana New|Khmr:MoolBoran|Viet:Times New Roman|'
const BODY_FONTS = 'Jpan:游ゴシック|Hang:맑은 고딕|Hans:等线|Hant:新細明體|Arab:Arial|Hebr:Arial|Thai:Cordia New|Khmr:DaunPenh|Viet:Arial|'

function fontXml (tag: 'a:majorFont' | 'a:minorFont', font: string, scriptFonts: string): string {
	return el(tag, null, el('a:latin', { typeface: font }), '<a:ea typeface=""/><a:cs typeface=""/>',
		(scriptFonts + SCRIPT_FONTS).split('|').map(item => {
			const [script, typeface] = item.split(':')
			return el('a:font', { script, typeface })
		}))
}

const HEX_COLOR = /^[0-9A-F]{6}$/
const FILL = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'

/** Create a gradient between 3 variations of a color. EX: `lumMod:110 satMod:105` */
function gradientXml (...stops: string[]): string {
	return el('a:gradFill', { rotWithShape: 1 },
		el('a:gsLst', null, stops.map((stop, idx) => el('a:gs', { pos: idx * 50000 }, el('a:schemeClr', { val: 'phClr' }, stop.split(' ').map(item => {
			const [name, percent] = item.split(':')
			return el(`a:${name}`, { val: Number(percent) * 1000 })
		}))))),
		'<a:lin ang="5400000" scaled="0"/>')
}

/** Looks which users can pick in PowerPoint. This is the one of its default theme */
const FORMATS = el('a:fmtScheme', { name: 'Office' },
	el('a:fillStyleLst', null, FILL,
		gradientXml('lumMod:110 satMod:105 tint:67', 'lumMod:105 satMod:103 tint:73', 'lumMod:105 satMod:109 tint:81'),
		gradientXml('satMod:103 lumMod:102 tint:94', 'satMod:110 lumMod:100 shade:100', 'lumMod:99 satMod:120 shade:78')),
	el('a:lnStyleLst', null, [6350, 12700, 19050].map(w => el('a:ln', { w, cap: 'flat', cmpd: 'sng', algn: 'ctr' }, FILL, '<a:prstDash val="solid"/><a:miter lim="800000"/>'))),
	'<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst>' +
	'<a:outerShdw blurRad="57150" dist="19050" dir="5400000" algn="ctr" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="63000"/></a:srgbClr></a:outerShdw>' +
	'</a:effectLst></a:effectStyle></a:effectStyleLst>',
	el('a:bgFillStyleLst', null, FILL,
		'<a:solidFill><a:schemeClr val="phClr"><a:tint val="95000"/><a:satMod val="170000"/></a:schemeClr></a:solidFill>',
		gradientXml('tint:93 satMod:150 shade:98 lumMod:102', 'tint:98 satMod:130 shade:90 lumMod:103', 'shade:63 satMod:120')))

/** @returns the colors which were given for the theme, if any */
function getCustomColors (theme: ThemeProps | undefined): Record<string, unknown> {
	const colors: unknown = isPlainObject(theme) ? theme.colors : undefined
	return isPlainObject(colors) ? colors : {}
}

/** @returns hex value of every color, by the name which is used to refer to it */
export function getThemeColors (theme: ThemeProps): Record<string, string> {
	const names: Record<string, string> = { dk1: 'tx1', lt1: 'bg1', dk2: 'tx2', lt2: 'bg2' }
	return Object.fromEntries(Object.entries(THEME_COLORS).map(([key, [tag, defaultColor]]) => {
		const custom = parseColor(getCustomColors(theme)[key]) ?? ''
		return [names[tag] ?? tag, HEX_COLOR.test(custom) ? custom : defaultColor]
	}))
}

/** @returns the text of an option of the theme, or what is used without it */
function toText (value: unknown, name: string, fallback: string): string {
	if (value === undefined || value === null) return fallback
	if (typeof value === 'string' && value.trim()) return value.trim()
	warn(`\`${name}\` should be text, not ${describe(value)}. Using "${fallback}"`)
	return fallback
}

export function createThemeXml (source: ThemeProps = {}): string {
	return within('`pptx.theme`', () => {
		if (!isPlainObject(source)) throw new Error(`It should be an object such as \`{ headFontFace: 'Georgia', colors: { accent1: '2F6FED' } }\`, not ${describe(source)}`)
		const theme: ThemeProps = source
		checkOptions(theme, 'ThemeProps', 'theme')
		const custom = getCustomColors(theme)
		if (theme.colors !== undefined && theme.colors !== custom) warn(`\`colors\` should be an object such as \`{ accent1: '2F6FED' }\`, not ${describe(theme.colors)}. It is ignored`)

		const name = toText(theme.name, 'name', 'Office Theme')
		const colors = Object.entries(THEME_COLORS).map(([key, [tag, defaultColor]]) => {
			const value = custom[key]
			if (value === undefined || value === null || value === '') {
				return el(`a:${tag}`, null, key in SYSTEM_COLORS ? el('a:sysClr', { val: SYSTEM_COLORS[key], lastClr: defaultColor }) : el('a:srgbClr', { val: defaultColor }))
			}
			const color = parseColor(value) ?? ''
			if (!HEX_COLOR.test(color)) warn(`\`colors.${key}\` is not a color: ${describe(value)}. Using "${defaultColor}" (use 6-digit hex like 'FF3399')`)
			return el(`a:${tag}`, null, el('a:srgbClr', { val: HEX_COLOR.test(color) ? color : defaultColor }))
		})

		return XML_HEADER + el('a:theme', { 'xmlns:a': NS.a, name },
			el('a:themeElements', null,
				el('a:clrScheme', { name }, colors),
				el('a:fontScheme', { name },
					fontXml('a:majorFont', toText(theme.headFontFace, 'headFontFace', 'Calibri Light'), TITLE_FONTS),
					fontXml('a:minorFont', toText(theme.bodyFontFace, 'bodyFontFace', 'Calibri'), BODY_FONTS)),
				FORMATS),
			'<a:objectDefaults/><a:extraClrSchemeLst/>')
	})
}
