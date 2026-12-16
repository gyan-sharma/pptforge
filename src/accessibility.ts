/**
 * Finds content which is hard to use with a screen reader or low vision
 * @see https://support.microsoft.com/office/rules-for-the-accessibility-checker-651e08f2-0fc3-4e10-aaca-74b4a67101c1
 */

import { DEF_FONT_SIZE } from './constants'
import { getFrame, isDrawn } from './layout-check'
import type Slide from './slide'
import type { AccessibilityIssue, Color, Section, ShapeFillProps, SlideBase, SlideLayout, SlideObject, TextPropsOptions, TextRun, ThemeProps } from './types'
import { toRgb } from './utils/color'
import { inherit, muted } from './utils/misc'
import { EMU } from './utils/units'
import { TEXT_FONT_SIZE } from './xml/objects'
import { getThemeColors } from './xml/theme'

type Issue = Pick<AccessibilityIssue, 'message' | 'object' | 'rule' | 'severity'>

/** Names of sections which say nothing about their content, such as the ones PowerPoint comes up with */
const DEFAULT_SECTION_NAME = /^(default section|untitled section|section \d+)$/i
/** Symbols, such as a colored dot, have nothing to read */
const READABLE = /[\p{L}\p{N}]/u
/** A description which is the name of a file, and nothing else */
const FILE_NAME = /^\S+\.(bmp|gif|jpe?g|png|svg|tiff?|webp|mp[34]|mov|wav)$/i

/**
 * `pptx.decorativeShapes`: shapes and connectors without text or a description are decoration, so they need no `altText` one by one.
 * Safe to repeat, and only ever adds `decorative`
 */
export function markDecorativeShapes (slides: Slide[], layouts: SlideLayout[], enabled: boolean): void {
	if (!enabled) return
	const mark = (obj: SlideObject): void => {
		if (obj.type === 'group') return obj.children.forEach(mark)
		const isShape = (obj.type === 'text' && !getText(obj.runs)) || obj.type === 'connector'
		if (isShape && !obj.decorative && !obj.altText?.trim()) obj.decorative = true
	}
	for (const holder of [...slides, ...layouts]) holder._objects.forEach(mark)
}

export function checkAccessibility (slides: Slide[], layouts: SlideLayout[], sections: Section[], theme: ThemeProps): AccessibilityIssue[] {
	const colors = getThemeColors(theme)
	const titles = slides.map(getTitle)
	// What a slide master shows is on all of its slides, so it is reported once
	const used = layouts.filter(layout => slides.some(slide => slide._slideLayout === layout))

	// What is wrong with the options themselves is reported when they are added, and when the file is created
	return muted(() => [
		...checkSections(sections),
		...used.flatMap(layout => checkMaster(layout, colors).map(issue => ({ ...issue, master: layout._name }))),
		...slides.flatMap((slide, idx) => [
			...checkTitle(titles, idx),
			...slide._objects.flatMap((obj, position) => checkObject(obj, slide, colors, false, () => getBackdrop(slide, position))),
		].map(issue => ({ ...issue, slide: idx + 1 }))),
	])
}

/**
 * The color behind an object without a fill of its own: the one of the slide, as long as nothing else is below the object
 * @param position - of the object on its slide
 * @returns `undefined` when there is more than one color, or when there is no telling
 */
function getBackdrop (slide: Slide, position: number): Color | undefined {
	const background = slide.background ?? slide._slideLayout.background
	if (background?.path || background?.data) return undefined
	const color = background ? getOpaqueColor(background) : 'bg1'

	const [width, height] = [slide._presLayout.width / EMU, slide._presLayout.height / EMU]
	/** @returns left, top, right and bottom. What the options do not tell is taken to be as large as it can be */
	const getArea = (obj: SlideObject): number[] | undefined => {
		if (obj.type === 'connector') return undefined
		const frame = obj.type === 'group' ? undefined : getFrame(slide, obj)
		const isTurned = obj.type !== 'group' && 'rotate' in obj.options && !!Number(obj.options.rotate)
		if (!frame || isTurned) return [0, 0, width, height]
		return [frame.x, frame.y, frame.w === undefined ? width : frame.x + frame.w, frame.h === undefined ? height : frame.y + frame.h]
	}
	/** Whether an object hides the slide below it. Text and shapes only do so when they are filled */
	const isSolid = (obj: SlideObject): boolean => {
		if (obj.type === 'connector') return false
		if (obj.type !== 'text') return true
		if (obj.placeholderInfo) return false
		const inherited = obj.placeholder ? slide._slideLayout._placeholders.get(obj.placeholder)?.options.fill : undefined
		return isDrawn(obj.options.fill ?? inherited)
	}

	const own = getArea(slide._objects[position])
	if (!own || color === undefined) return undefined
	const isCovered = [...slide._slideLayout._objects, ...slide._objects.slice(0, position)].some(other => {
		const area = isSolid(other) ? getArea(other) : undefined
		return !!area && area[0] < own[2] && own[0] < area[2] && area[1] < own[3] && own[1] < area[3]
	})
	return isCovered ? undefined : color
}

function checkSections (sections: Section[]): Issue[] {
	const titles = sections.map(({ title }) => title)
	return sections.flatMap(({ title, isDefault }, idx): Issue[] => {
		if (isDefault) {
			return [{ severity: 'error', rule: 'section-name', message: 'Some slides are not in a section, which is where people using a screen reader get lost. Add them with `addSlide({ sectionTitle })`, after `addSection()`' }]
		}
		if (DEFAULT_SECTION_NAME.test(title)) return [{ severity: 'error', rule: 'section-name', message: `Section "${title}" needs a name which describes its slides` }]
		if (titles.indexOf(title) < idx) return [{ severity: 'tip', rule: 'section-name', message: `There is more than one section named "${title}"` }]
		return []
	})
}

const getText = (runs: TextRun[] | null): string => (runs ?? []).map(({ text }) => text).join(' ').trim()

function getTitle (slide: Slide): string {
	const placeholder = [...slide._slideLayout._placeholders].find(([, { placeholderInfo }]) => placeholderInfo?.type === 'title')?.[0]
	const obj = placeholder === undefined ? undefined : slide._objects.find(item => item.placeholder === placeholder)
	return obj ? (obj.type === 'text' ? getText(obj.runs) : '') : String(slide.title ?? '').trim()
}

function checkTitle (titles: string[], idx: number): Issue[] {
	if (!titles[idx]) return [{ severity: 'error', rule: 'slide-title', message: 'The slide has no title. Set `slide.title`, or fill the title placeholder of its slide master' }]
	const first = titles.indexOf(titles[idx])
	return first < idx ? [{ severity: 'tip', rule: 'slide-title', message: `Slide ${first + 1} has the same title` }] : []
}

/**
 * What a slide master shows is the background of its slides: people see it, but screen readers skip it.
 * So it needs to be readable, while a description is of no use there
 */
function checkMaster (layout: SlideLayout, colors: Record<string, string>): Issue[] {
	const objects = layout._objects.filter(obj => !(obj.type === 'text' && obj.placeholderInfo))
	const issues = objects.flatMap(obj => checkObject(obj, layout, colors, true))
	// Text, and anything which was given a description, was probably meant to be read
	const unread = objects.filter(obj => !obj.decorative && (obj.altText?.trim() || (obj.type === 'text' && READABLE.test(getText(obj.runs))) || obj.type === 'chart'))
	if (unread.length > 0) {
		const names = unread.slice(0, 3).map(obj => `"${obj.objectName}"`).join(', ') + (unread.length > 3 ? ` and ${unread.length - 3} more` : '')
		issues.push({ severity: 'tip', rule: 'master-content', message: `Screen readers skip what is on a slide master (${names}). Add it to the slides themselves when it is more than decoration, or use a placeholder` })
	}
	return issues
}

/**
 * @param isBackground - whether the object is part of a slide master
 * @param getBehind - gives the color behind the object, when that is known
 */
function checkObject (obj: SlideObject, slide: SlideBase, colors: Record<string, string>, isBackground = false, getBehind?: () => Color | undefined): Issue[] {
	const object = obj.objectName
	const issues: Issue[] = []
	const report = (severity: Issue['severity'], rule: Issue['rule'], message: string): void => {
		issues.push({ severity, rule, object, message })
	}

	// Tables are read cell by cell, and text speaks for itself
	const needsDescription = !isBackground && obj.type !== 'table' && !obj.decorative && !(obj.type === 'text' && getText(obj.runs))
	// Groups are described as a whole, or by what they contain
	if (obj.type === 'group' && !obj.decorative && !obj.altText) return obj.children.flatMap(child => checkObject(child, slide, colors, isBackground))
	// What is in a group with a description is not read, but people still have to be able to see it
	if (obj.type === 'group') issues.push(...obj.children.flatMap(child => checkObject(child, slide, colors, true)).filter(({ rule }) => rule === 'contrast'))
	if (needsDescription && !obj.altText?.trim()) report('error', 'alt-text', 'Describe it with `altText`, or use `decorative: true` when it has no meaning')
	else if (!isBackground && obj.altText && FILE_NAME.test(obj.altText.trim())) report('error', 'alt-text', `\`altText\` should describe what it shows, instead of being a file name: "${obj.altText}"`)

	/** Color behind the object: `null` until it is asked for, as most text has a fill or is not checked at all */
	let behind: Color | undefined | null = null
	/** @param defaultSize - font size of text without one (points) */
	const checkContrast = (runs: TextRun[] | null, fill: Color | ShapeFillProps | undefined, defaults: TextRun['options'], defaultSize: number): void => {
		// Without a fill, what is behind the object shows
		const hasFill = !!fill && !(typeof fill === 'object' && fill.type === 'none')
		if (!hasFill && behind === null) behind = getBehind?.()
		const background = hasFill ? getOpaqueColor(fill) : behind ?? undefined
		const ratios = background === undefined ? [] : (runs ?? []).filter(({ text }) => READABLE.test(text)).flatMap(({ options }) => {
			const { fontSize = defaultSize, bold, hyperlink, textFill, transparency } = inherit(defaults, options)
			// Links have the color of the theme, unless the link itself has another one
			const color = hyperlink ? options.color ?? 'hlink' : options.color ?? defaults.color ?? slide.color ?? 'tx1'
			const [front, back] = [toRgb(color, colors), toRgb(background, colors)]
			if (!front || !back || textFill || transparency) return []
			// The limits of WCAG 2 (level AA)
			return [{ ratio: getContrast(front, back), limit: fontSize >= 18 || (bold && fontSize >= 14) ? 3 : 4.5 }]
		})
		const worst = ratios.filter(({ ratio, limit }) => ratio < limit).sort((a, b) => a.ratio - b.ratio)[0]
		if (worst) report('warning', 'contrast', `Text and background have a contrast of ${worst.ratio.toFixed(1)}:1, which should be ${worst.limit}:1 or more`)
	}

	if (obj.type === 'text') {
		// Text in a placeholder looks like the placeholder, unless it has its own options
		const inherited: TextPropsOptions = (obj.placeholder ? slide._slideLayout?._placeholders.get(obj.placeholder)?.options : undefined) ?? {}
		const options = inherit(inherited, obj.options)
		// A link of a shape is for the shape as a whole, so its text keeps its own color
		const isButton = obj.runs === null || !!obj.options.shape
		checkContrast(obj.runs, options.fill, isButton ? { ...options, hyperlink: undefined } : options, TEXT_FONT_SIZE)
	}
	if (obj.type === 'table') {
		const cells = obj.rows.flat()
		// NOTE: The rest of a table has the header of its first part, or none when that is not repeated
		if (!obj.options.headerRow && !obj.isContinued && !isBackground) report('error', 'table-header', 'Use `headerRow: true` when the first row has headings')
		if (cells.some(({ options }) => Number(options.colspan) > 1 || Number(options.rowspan) > 1)) report('warning', 'table-structure', 'Merged cells make it hard to keep track of the position in a table')
		for (const cell of cells) {
			const count = issues.length
			const options = inherit(obj.options as typeof cell.options, cell.options)
			checkContrast(cell.runs, options.fill, options, DEF_FONT_SIZE)
			if (issues.length > count) break
		}
	}
	return issues
}

/** @returns the color when it is the only one, and nothing shines through */
function getOpaqueColor (fill: Color | ShapeFillProps | undefined): Color | undefined {
	if (!fill || typeof fill === 'string') return fill || undefined
	return fill.gradient || fill.pattern || fill.transparency || fill.type === 'none' ? undefined : fill.color
}

/** Contrast ratio as defined by WCAG 2, from 1 to 21 */
function getContrast (a: number[], b: number[]): number {
	const [light, dark] = [a, b]
		.map(color => color.map(part => (part <= 0.04045 ? part / 12.92 : ((part + 0.055) / 1.055) ** 2.4)))
		.map(([red, green, blue]) => 0.2126 * red + 0.7152 * green + 0.0722 * blue)
		.sort((first, second) => second - first)
	return (light + 0.05) / (dark + 0.05)
}
