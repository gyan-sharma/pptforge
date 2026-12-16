/** Finds options which do not exist, as a typo like `fontsize` would otherwise be ignored without a word */

import { OPTION_NAMES, type OptionsType } from '../option-names'
import { closest, describe, isPlainObject, warn } from './misc'

export type { OptionsType }

type Definition = readonly [names: string, nested?: Readonly<Record<string, OptionsType>>]

/** What options are called elsewhere (in lower case), and the names they could stand for here */
const SYNONYMS = new Map<string, string[]>([
	['width', ['w']], ['height', ['h']], ['left', ['x']], ['top', ['y']],
	['opts', ['options']], ['option', ['options']], ['props', ['options']], ['style', ['options']],
	['size', ['fontSize', 'w']], ['font', ['fontFace']], ['fontfamily', ['fontFace']], ['fontname', ['fontFace']], ['fontcolor', ['color']], ['textcolor', ['color']],
	['fontweight', ['bold']], ['fontstyle', ['italic']], ['textalign', ['align']], ['halign', ['align']], ['verticalalign', ['valign']],
	['backgroundcolor', ['fill', 'background']], ['bgcolor', ['fill', 'background']], ['bg', ['background', 'fill']], ['background', ['fill']], ['fillcolor', ['fill']],
	['border', ['line']], ['stroke', ['line']], ['bordercolor', ['line', 'border']], ['borderwidth', ['line', 'border']],
	['alt', ['altText']], ['description', ['altText']], ['name', ['objectName', 'title']], ['id', ['objectName']],
	['link', ['hyperlink']], ['href', ['hyperlink', 'url']], ['url', ['hyperlink', 'path', 'link']], ['src', ['path']], ['source', ['path']], ['file', ['path', 'fileName']],
	['rotation', ['rotate']], ['angle', ['rotate']], ['opacity', ['transparency']], ['alpha', ['transparency']], ['radius', ['rectRadius']],
	['master', ['masterName']], ['layout', ['masterName']], ['section', ['sectionTitle']], ['filename', ['fileName']], ['type', ['outputType']],
	['data', ['values']], ['value', ['values']], ['label', ['labels']], ['categories', ['labels']], ['colors', ['chartColors']], ['legend', ['showLegend']],
	['header', ['headerRow']], ['colwidths', ['colW']], ['columnwidths', ['colW']], ['rowheight', ['rowH']],
	['dk1', ['dark1']], ['tx1', ['dark1']], ['text1', ['dark1']], ['lt1', ['light1']], ['bg1', ['light1']], ['background1', ['light1']],
	['dk2', ['dark2']], ['tx2', ['dark2']], ['text2', ['dark2']], ['lt2', ['light2']], ['bg2', ['light2']], ['background2', ['light2']],
	['hlink', ['hyperlink']], ['folhlink', ['followedHyperlink']], ['headfont', ['headFontFace']], ['headingfont', ['headFontFace']], ['titlefont', ['headFontFace']], ['bodyfont', ['bodyFontFace']],
])

/** @returns the name which was probably meant */
function getHint (key: string, names: Set<string>): string | undefined {
	return SYNONYMS.get(key.toLowerCase())?.find(name => names.has(name)) ?? closest(key, names)
}

const namesByType = new Map<OptionsType, Set<string>>()

function getNames (type: OptionsType): Set<string> {
	let names = namesByType.get(type)
	if (!names) namesByType.set(type, names = new Set((OPTION_NAMES[type] as Definition)[0].split(' ')))
	return names
}

/**
 * Warn about options which do not exist, at any depth
 * @param where - what the options belong to. EX: `addText()`
 * @param reported - warnings so far, as the cells of a table (for example) tend to have the same mistake
 */
export function checkOptions (options: unknown, type: OptionsType, where: string, reported = new Set<string>()): void {
	if (!isPlainObject(options)) return
	const names = getNames(type)
	const nested = (OPTION_NAMES[type] as Definition)[1]

	for (const key of Object.keys(options)) {
		if (!names.has(key)) {
			const hint = getHint(key, names)
			report(`${where}: unknown option \`${key}\`${hint ? `. Did you mean \`${hint}\`?` : ', which is ignored'}`, reported)
			continue
		}
		const childType = nested?.[key]
		if (!childType) continue
		const value = options[key]
		for (const item of Array.isArray(value) ? value.flat() : [value]) checkOptions(item, childType, `${where} \`${key}\``, reported)
	}
}

/**
 * Check something which holds a text and its options, such as `{ text: 'Hello', options: { bold: true } }`.
 * Options next to the text, instead of in `options`, are a common mistake
 */
export function checkTextItem (item: Record<string, unknown>, type: 'TableCell' | 'TextProps', where: string, reported: Set<string>): void {
	const optionNames = getNames(type === 'TableCell' ? 'TableCellProps' : 'TextPropsOptions')
	for (const key of Object.keys(item)) {
		if (key === 'text' || key === 'options') continue
		const hint = optionNames.has(key) ? `. Put it in \`options\`: { text: …, options: { ${key}: ${describe(item[key])} } }` : ', which is ignored (only `text` and `options` are used)'
		report(`${where}: unknown option \`${key}\`${hint}`, reported)
	}
}

function report (message: string, reported: Set<string>): void {
	if (reported.has(message)) return
	reported.add(message)
	warn(message)
}

/** Use the options when they are an object (or missing). Anything else is a mistake which is better found right away */
export function toOptions<T extends object> (options: T | null | undefined, where: string): T {
	if (options === undefined || options === null) return {} as T
	if (typeof options !== 'object' || Array.isArray(options)) throw new Error(`${where}: options should be an object like \`{ … }\`, not ${describe(options)}`)
	return options
}
