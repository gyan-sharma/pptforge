/**
 * Validates chart data and options, and applies defaults, so the code generating XML only has to deal with valid input
 */

import { CHART_COLORS, PIE_COLORS } from '../constants'
import type { BorderProps, ChartGridLine, ChartName, ChartOptions, ChartSeries, Color, ComboChart, PresLayout, TrendlineProps } from '../types'
import { clamp, clone, closest, describe, isPlainObject, oneOf, toNumber, warn } from '../utils/misc'
import { checkOptions } from '../utils/options'
import { coordToEmu, EMU } from '../utils/units'

type DefaultedOptions =
	| 'barDir' | 'barGapDepthPct' | 'barGapWidthPct' | 'bar3DShape' | 'catGridLine' | 'chartColors' | 'displayBlanksAs' | 'legendPos'
	| 'lineDataSymbol' | 'lineDataSymbolLineSize' | 'lineDataSymbolSize' | 'lineSize' | 'radarStyle' | 'serGridLine' | 'valGridLine'
	| 'v3DPerspective' | 'v3DRotX' | 'v3DRotY'

export type NormalizedOptions = ChartOptions & Required<Pick<ChartOptions, DefaultedOptions>>

export interface NormalizedSeries {
	/** Position among all series of the chart, including those of other types in a combo chart */
	index: number
	name: string
	values: Array<number | null>
	sizes: Array<number | null>
	color: Color
	/** Whether the color is the one given for this series, as opposed to one of `chartColors` */
	hasOwnColor: boolean
	pointColors?: Array<Color | null | undefined>
	/** Text of scatter labels */
	labels: string[]
	/** Text of labels which replace the value */
	dataLabels?: Array<string | null>
	trendline?: TrendlineProps
}

/** Part of a chart which has one type. Only combo charts have more than one */
export interface ChartPart {
	type: ChartName
	series: NormalizedSeries[]
	options: NormalizedOptions
	/** Options given for this part only. The ones of a part using a secondary axis apply to that axis */
	ownOptions: ChartOptions
	/** Whether `chartColors` apply to these series only, as opposed to the ones of the whole combo chart */
	hasOwnColors: boolean
}

export interface SerializedChart {
	/** Name of the object, for messages */
	name?: string
	type: ChartName | 'combo'
	parts: ChartPart[]
	/** Category labels by level, starting with the innermost one. Dates are the numbers Excel uses for them */
	categories: Array<Array<string | number>>
	/** Whether the categories are dates (or numbers to show as such), which are spread along the axis by their value */
	isDateAxis: boolean
	/** X values of scatter and bubble charts */
	xValues: Array<number | null>
	xName: string
	options: NormalizedOptions
	/** Size of the chart (inches) */
	width: number
	height: number
}

export const isXY = (type: SerializedChart['type']): boolean => type === 'scatter' || type === 'bubble' || type === 'bubble3D'
export const isPie = (type: SerializedChart['type']): boolean => type === 'pie' || type === 'doughnut'
export const isStacked = ({ barGrouping }: ChartOptions): boolean => barGrouping === 'stacked' || barGrouping === 'percentStacked'

const CHART_NAMES: ChartName[] = ['area', 'bar', 'bar3D', 'bubble', 'bubble3D', 'doughnut', 'line', 'pie', 'radar', 'scatter']
const COMBO_TYPES: ChartName[] = ['area', 'bar', 'line']
/** Types of charts which can show their values in a table below them */
const DATA_TABLE_TYPES: ChartName[] = ['area', 'bar', 'bar3D', 'line']
/** What these charts are called elsewhere */
const CHART_ALIASES = new Map<string, ChartName>([['column', 'bar'], ['donut', 'doughnut'], ['bar3d', 'bar3D'], ['bubble3d', 'bubble3D']])
const SERIES_EXAMPLE = 'Ex: `[{ name: \'Sales\', labels: [\'Q1\', \'Q2\'], values: [10, 20] }]`'
/** Excel does not chart more values than this per series */
const MAX_VALUES = 32000
/** Excel has this limit as well */
const MAX_SERIES = 255
/** Every series repeats the categories, so the size of a chart is the number of series times the number of categories */
const MAX_POINTS = 1000000
/** Levels of labels, such as months within quarters within years */
const MAX_LABEL_LEVELS = 8

function toChartName (type: unknown): ChartName {
	if (CHART_NAMES.includes(type as ChartName)) return type as ChartName
	const name = typeof type === 'string' ? CHART_ALIASES.get(type.toLowerCase()) ?? CHART_NAMES.find(item => item.toLowerCase() === type.toLowerCase()) : undefined
	if (name) return name
	const hint = typeof type === 'string' ? closest(type, CHART_NAMES) : undefined
	throw new Error(`Unknown chart type: ${describe(type)}.${hint ? ` Did you mean "${hint}"?` : ''} Use one of \`pptx.ChartType\`: ${CHART_NAMES.join(', ')}`)
}

export function normalizeChart (type: ChartName | ComboChart[], data: ChartSeries[] | undefined, options: ChartOptions | undefined, layout: PresLayout): SerializedChart {
	const isCombo = Array.isArray(type)
	const reported = new Set<string>()
	const charts = (isCombo ? type : [{ type, data }]).map((chart: { type: ChartName, data?: ChartSeries[], options?: ChartOptions }, idx) => {
		if (!isPlainObject(chart)) throw new Error(`addChart(): chart ${idx + 1} of the combo chart should be an object like \`{ type: 'bar', data: [...] }\`, not ${describe(chart)}`)
		if (isCombo) checkOptions(chart, 'ComboChart', 'addChart() combo chart', reported)
		const chartType = toChartName(chart.type)
		if (isCombo && !COMBO_TYPES.includes(chartType)) throw new Error(`Combo charts can consist of: ${COMBO_TYPES.join(', ')} (and not: ${chartType})`)
		if (!Array.isArray(chart.data) || chart.data.length === 0) throw new Error(`addChart() requires an array with at least one series. ${SERIES_EXAMPLE}`)
		if (chart.options !== undefined && chart.options !== null && !isPlainObject(chart.options)) throw new Error(`addChart(): \`options\` of chart ${idx + 1} of the combo chart should be an object like \`{ secondaryValAxis: true }\`, not ${describe(chart.options)}`)
		chart.data.forEach((series, seriesIdx) => {
			if (!isPlainObject(series)) throw new Error(`addChart(): series ${seriesIdx + 1} should be an object, not ${describe(series)}. ${SERIES_EXAMPLE}`)
			checkOptions(series, 'ChartSeries', 'addChart() series', reported)
		})
		return { type: chartType, data: chart.data, options: chart.options }
	})
	if (charts.length === 0) throw new Error('addChart(): a combo chart requires at least one chart. Ex: `[{ type: \'bar\', data: [...] }, { type: \'line\', data: [...], options: { secondaryValAxis: true } }]`')
	const chartType = isCombo ? 'combo' : charts[0].type

	const allSeries = charts.flatMap(chart => chart.data)
	if (allSeries.length > MAX_SERIES) throw new Error(`addChart(): a chart cannot have more than ${MAX_SERIES} series, and this one has ${allSeries.length}`)
	// The first series of these charts holds the X values
	const xSeries = isXY(chartType) ? allSeries[0] : undefined
	if (xSeries && !Array.isArray(xSeries.values) && !ArrayBuffer.isView(xSeries.values)) {
		throw new Error(`addChart(): the first series of a ${chartType} chart holds the X values, so it requires \`values\`. Ex: \`[{ name: 'X', values: [1, 2, 3] }, { name: 'Y', values: [5, 3, 8] }]\``)
	}
	const normalizedOptions = normalizeOptions(chartType, options)
	// The categories are shared, so the format of one part is the format of all
	const catLabelFormatCode = normalizedOptions.catLabelFormatCode ?? charts.map(chart => chart.options?.catLabelFormatCode).find(code => typeof code === 'string')
	const { categories, isDateAxis } = xSeries ? { categories: [], isDateAxis: false } : getCategories(allSeries, { ...normalizedOptions, catLabelFormatCode })
	const longest = Math.max(categories[0]?.length ?? 0, ...allSeries.map(series => (Array.isArray(series.values) || ArrayBuffer.isView(series.values) ? (series.values as ArrayLike<unknown>).length : 0)))
	if (allSeries.length * longest > MAX_POINTS) {
		throw new Error(`addChart(): a chart cannot have more than ${MAX_POINTS} values, and this one has ${allSeries.length} series of ${longest}. Use fewer series, or fewer values and labels`)
	}
	// NOTE: Charts which are not combined have nothing to tell the axes apart, so there is only one
	if (!isCombo && (normalizedOptions.secondaryValAxis || normalizedOptions.secondaryCatAxis)) {
		warn('`secondaryValAxis` and `secondaryCatAxis` are for the parts of a combo chart, so they are ignored. Ex: `slide.addChart([{ type: \'bar\', data }, { type: \'line\', data, options: { secondaryValAxis: true } }])`')
		Object.assign(normalizedOptions, { secondaryValAxis: false, secondaryCatAxis: false })
	}

	let index = 0
	const parts = charts.map((chart): ChartPart => {
		// NOTE: Every option can be set for the chart as a whole, as well as for one of its parts
		const ownOptions = isCombo ? sanitizeOptions(clone(chart.options ?? {})) : {}
		// A part on the secondary axes has a scale of its own, so what is set for the chart as a whole is not its scale
		const shared = isCombo && usesOwnAxes(chart.options) ? Object.fromEntries(Object.entries(options ?? {}).filter(([key]) => !OWN_AXIS_OPTIONS.includes(key))) : options
		const partOptions = isCombo ? normalizeOptions(chart.type, { ...shared, ...withoutUndefined(chart.options) }) : normalizedOptions
		// The parts of a combo chart continue with the next color, unless they have their own
		const hasOwnColors = !isCombo || !!chart.options?.chartColors
		const series = chart.data.slice(xSeries ? 1 : 0).map((item, idx) => {
			const color = item.color ?? partOptions.chartColors[(hasOwnColors ? idx : index) % partOptions.chartColors.length]
			return normalizeSeries(item, index++, color, chart.type)
		})
		return { type: chart.type, series, options: partOptions, ownOptions, hasOwnColors }
	})
	if (index === 0) throw new Error('addChart(): scatter and bubble charts require a series with X values, followed by at least one with Y values. Ex: `[{ name: \'X\', values: [1, 2, 3] }, { name: \'Y\', values: [5, 3, 8] }]`')
	// A chart of which every part uses the secondary axes has no use for two sets of them
	if (isCombo && parts.every(part => part.options.secondaryValAxis || part.options.secondaryCatAxis)) {
		warn('Every part of the combo chart uses a secondary axis, so they all use the primary one instead. Leave `secondaryValAxis` out for one of them')
		for (const part of parts) Object.assign(part.options, { secondaryValAxis: false, secondaryCatAxis: false })
	}
	if (normalizedOptions.showDataTable && !parts.every(part => DATA_TABLE_TYPES.includes(part.type))) {
		warn(`\`showDataTable\` is for area, bar and line charts, so it is ignored for this ${chartType} chart`)
		normalizedOptions.showDataTable = false
	}
	if (chartType === 'pie' && parts[0].series.length > 1) warn(`A pie chart shows one series, so only "${parts[0].series[0].name}" is used. A \`doughnut\` chart has a ring for each of them`)

	const xValues = normalizeValues(xSeries?.values, 'values')
	if (xSeries) {
		// A point needs an X value, so what comes after the last one cannot be drawn
		const longer = parts.flatMap(part => part.series).find(series => series.values.length > xValues.length)
		if (longer) warn(`Series "${longer.name}" has ${longer.values.length} values, but the first series, which has the X values, has ${xValues.length}. Only the first ${xValues.length} are shown`)
	}

	return {
		type: chartType,
		parts,
		categories,
		isDateAxis,
		xValues,
		xName: String(xSeries?.name || 'X-Values'),
		options: normalizedOptions,
		width: Math.abs(coordToEmu(options?.w ?? '50%', 'X', layout)) / EMU,
		height: Math.abs(coordToEmu(options?.h ?? '50%', 'Y', layout)) / EMU,
	}
}

const usesOwnAxes = (options: ChartOptions | undefined): boolean => !!(options?.secondaryValAxis || options?.secondaryCatAxis)

/**
 * Options which belong to one axis. The secondary axis measures something else than the primary one,
 * so it only takes these from the part of the chart which uses it, or from the 2nd item of `valAxes` and `catAxes`
 */
export const OWN_AXIS_OPTIONS = [
	'catAxisCrossesAt', 'catAxisMaxVal', 'catAxisMinVal', 'catAxisTitle', 'showCatAxisTitle',
	'valAxisCrossesAt', 'valAxisDisplayUnit', 'valAxisDisplayUnitLabel', 'valAxisLabelFormatCode', 'valAxisLogScaleBase', 'valAxisMajorUnit', 'valAxisMaxVal', 'valAxisMinorUnit', 'valAxisMinVal', 'valAxisTitle', 'showValAxisTitle',
]

export const withoutUndefined = <T extends object>(options: T | undefined): Partial<T> =>
	Object.fromEntries(Object.entries(options ?? {}).filter(([, value]) => value !== undefined && value !== null)) as Partial<T>

/** Make sure that a list is one, as anything else having a `length` could ask for a billion values */
function toList<T> (list: unknown, option: string): T[] | undefined {
	if (list === undefined || list === null) return undefined
	const items = ArrayBuffer.isView(list) && !(list instanceof DataView) ? Array.from(list as unknown as ArrayLike<T>) : list
	if (!Array.isArray(items)) throw new Error(`addChart(): \`${option}\` of a series should be an array, not ${describe(list)}. ${SERIES_EXAMPLE}`)
	if (items.length > MAX_VALUES) throw new Error(`addChart(): \`${option}\` of a series has ${items.length} items, which is more than the ${MAX_VALUES} a chart can show`)
	return items as T[]
}

function normalizeSeries (series: ChartSeries, index: number, color: Color, type: ChartName): NormalizedSeries {
	const name = series.name === undefined || series.name === null ? `Series ${index + 1}` : String(series.name)
	if (!Array.isArray(series.values) && !ArrayBuffer.isView(series.values)) {
		throw new Error(`addChart(): series "${name}" requires \`values\`: an array of numbers. ${SERIES_EXAMPLE}`)
	}
	const values = normalizeValues(series.values, 'values')
	const labels = toList<string | number | Array<string | number>>(series.labels, 'labels') ?? []
	const innerLabels = Array.isArray(labels[0]) ? labels[0] : labels as Array<string | number>
	const isBubble = type === 'bubble' || type === 'bubble3D'
	return {
		index,
		name,
		values,
		// Bubbles without a size are all the same
		sizes: series.sizes === undefined || series.sizes === null ? (isBubble ? values.map(value => (value === null ? null : 1)) : []) : normalizeValues(series.sizes, 'sizes'),
		color,
		hasOwnColor: series.color !== undefined && series.color !== null,
		// NOTE: There is nothing to color or label past the last value
		pointColors: toList<Color | null | undefined>(series.pointColors, 'pointColors')?.slice(0, values.length),
		labels: innerLabels.map(String),
		dataLabels: toList<string | null>(series.dataLabels, 'dataLabels')?.slice(0, values.length).map(label => (label === null || label === undefined ? null : String(label))),
		trendline: typeof series.trendline === 'string' ? { type: series.trendline } : clone(series.trendline),
	}
}

function normalizeValues (values: unknown, option: string): Array<number | null> {
	return (toList<unknown>(values, option) ?? []).map(value => {
		if (value === null || value === undefined || value === '') return null
		const number = typeof value === 'number' || typeof value === 'string' ? Number(value) : NaN
		if (!Number.isFinite(number)) throw new Error(`Invalid chart value: ${describe(value)}. Use numbers, or \`null\` for gaps`)
		return number
	})
}

// Dates ============================================================================================

const MS_PER_DAY = 86400000
/** Excel counts days from here */
const EXCEL_EPOCH = Date.UTC(1899, 11, 30)
/** 1 March 1900 and 31 December 9999 */
const [FIRST_SERIAL, LAST_SERIAL] = [61, 2958465]
const ISO_DATE = /^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?(?:Z|[+-]\d{2}:?\d{2})?)?$/

/**
 * Convert a date to the number Excel uses for it
 * @returns `undefined` when it is not a date
 */
function toExcelDate (value: unknown): number | undefined {
	if (value instanceof Date) {
		if (Number.isNaN(value.getTime())) return undefined
		// A date without a time was either made from text (which is midnight in UTC), or from numbers (midnight in the local time zone)
		return toSerial(toWallClock(value))
	}
	// Text is the date as written, whatever the time zone
	const match = typeof value === 'string' ? ISO_DATE.exec(value.trim()) : null
	if (!match) return undefined
	const [year, month, day, hours, minutes, seconds] = match.slice(1).map(part => Number(part ?? 0))
	const date = new Date(Date.UTC(year, month - 1, day, hours, minutes, seconds))
	// There is no 31st of June
	if (date.getUTCMonth() !== month - 1 || date.getUTCDate() !== day) return undefined
	return toSerial(date.getTime())
}

/**
 * The moment at which UTC shows what the clock of the caller showed.
 * A date without a time was either made from text (which is midnight in UTC), or from numbers (midnight in the local time zone)
 */
function toWallClock (date: Date): number {
	const isUtcDate = date.getTime() % MS_PER_DAY === 0
	return date.getTime() - (isUtcDate ? 0 : date.getTimezoneOffset() * 60000)
}

/** Excel has no dates before 1900 (and counts a day too many in its first two months) or after 9999 */
function toSerial (time: number): number | undefined {
	const serial = (time - EXCEL_EPOCH) / MS_PER_DAY
	return serial >= FIRST_SERIAL && serial < LAST_SERIAL + 1 ? serial : undefined
}

/**
 * @returns the labels of the first series having any. Without labels, categories are numbered (like PowerPoint does)
 */
function getCategories (allSeries: ChartSeries[], options: ChartOptions): { categories: Array<Array<string | number>>, isDateAxis: boolean } {
	const count = Math.max(0, ...allSeries.map(series => (Array.isArray(series.values) || ArrayBuffer.isView(series.values) ? (series.values as ArrayLike<unknown>).length : 0)))
	const labels = toList<unknown>(allSeries.find(series => Array.isArray(series.labels) && series.labels.length > 0)?.labels, 'labels')
	if (!labels) return { categories: [Array.from({ length: Math.min(count, MAX_VALUES) }, (_, idx) => idx + 1)], isDateAxis: false }

	if (Array.isArray(labels[0]) && labels.length > MAX_LABEL_LEVELS) throw new Error(`addChart(): \`labels\` has ${labels.length} levels, which is more than the ${MAX_LABEL_LEVELS} a chart can show`)
	const levels = (Array.isArray(labels[0]) ? labels.map(level => toList<unknown>(level, 'labels') ?? []) : [labels])
	const length = Math.min(MAX_VALUES, Math.max(count, ...levels.map(level => level.length)))

	// Dates and numbers can be spread along the axis by their value, which is what a number format asks for
	const hasFormat = options.catLabelFormatCode !== undefined && options.catLabelFormatCode !== null
	if (levels.length === 1) {
		const dates = levels[0].slice(0, length).map(label => (typeof label === 'number' && Number.isFinite(label) && hasFormat ? label : toExcelDate(label)))
		const hasDates = levels[0].every(label => label instanceof Date)
		if ((hasDates || hasFormat) && dates.every(date => date !== undefined)) {
			return { categories: [Array.from({ length }, (_, idx) => dates[idx] ?? '')], isDateAxis: true }
		}
		const other = describe(levels[0].find((_, idx) => dates[idx] === undefined))
		if (hasFormat) warn(`\`catLabelFormatCode\` is for categories which are dates or numbers, such as '2026-01-31' or \`new Date(2026, 0, 31)\`. It is ignored, as ${other} is neither`)
		else if (levels[0].some(label => label instanceof Date)) warn(`Dates as \`labels\` are spread along a time scale when all labels are dates from 1900 to 9999. They are shown as text, as ${other} is not`)
	} else if (hasFormat) {
		warn('`catLabelFormatCode` is for categories which are dates or numbers, so it is ignored for `labels` with several levels')
	}

	const toLabel = (label: unknown): string | number => {
		if (label === undefined || label === null) return ''
		// The day as the caller sees it, which is not the day in UTC for everyone
		if (label instanceof Date) {
			if (Number.isNaN(label.getTime())) return ''
			const shown = new Date(toWallClock(label))
			return [shown.getUTCFullYear(), shown.getUTCMonth() + 1, shown.getUTCDate()].map(part => String(part).padStart(2, '0')).join('-')
		}
		return typeof label === 'number' && Number.isFinite(label) ? label : String(label)
	}
	return { categories: levels.map(level => Array.from({ length }, (_, idx) => toLabel(level[idx]))), isDateAxis: false }
}

// Options ==========================================================================================

const FONT_SIZE = [1, 4000] as const
const ANGLE = [-360, 360] as const
const LINE = [0, 1584] as const
const SCALE = [-1e15, 1e15] as const

/** Options which are numbers, with their smallest and largest value */
const NUMBERS: Array<[names: string, range: readonly [number, number]]> = [
	['titleFontSize legendFontSize dataLabelFontSize dataTableFontSize catAxisLabelFontSize valAxisLabelFontSize serAxisLabelFontSize catAxisTitleFontSize valAxisTitleFontSize serAxisTitleFontSize', FONT_SIZE],
	['titleRotate catAxisLabelRotate valAxisLabelRotate catAxisTitleRotate valAxisTitleRotate serAxisTitleRotate', ANGLE],
	['catAxisLineSize valAxisLineSize lineSize lineDataSymbolLineSize', LINE],
	['catAxisMaxVal catAxisMinVal valAxisMaxVal valAxisMinVal', SCALE],
	['catAxisMajorUnit catAxisMinorUnit valAxisMajorUnit valAxisMinorUnit', [0, 1e15]],
	['catAxisLabelFrequency serAxisLabelFrequency', [1, 32767]],
	['valAxisLogScaleBase', [2, 1000]],
	['chartColorsOpacity', [0, 100]],
	['barOverlapPct', [-100, 100]],
	['holeSize', [1, 90]],
	['firstSliceAng', ANGLE],
]
const TICK_MARKS = ['none', 'inside', 'outside', 'cross'] as const
const LABEL_POSITIONS = ['none', 'low', 'high', 'nextTo'] as const
const ORIENTATIONS = ['minMax', 'maxMin'] as const
/** Options with a fixed set of values */
const CHOICES: Array<[names: string, values: readonly string[]]> = [
	['catAxisMajorTickMark catAxisMinorTickMark valAxisMajorTickMark valAxisMinorTickMark', TICK_MARKS],
	['catAxisLabelPos valAxisLabelPos serAxisLabelPos', LABEL_POSITIONS],
	['catAxisOrientation valAxisOrientation serAxisOrientation', ORIENTATIONS],
	['catAxisPosition', ['between', 'onTick']],
	['valAxisDisplayUnit', ['billions', 'hundredMillions', 'hundreds', 'hundredThousands', 'millions', 'tenMillions', 'tenThousands', 'thousands', 'trillions']],
	['titleAlign', ['left', 'center', 'right']],
	['dataLabelFormatScatter', ['custom', 'customXY', 'XY']],
	['lineCap', ['flat', 'round', 'square']],
]
const CROSSES = ['autoZero', 'min', 'max']

/** Remove the options which cannot be written to a file, and say so */
function sanitizeOptions<T extends ChartOptions> (options: T): T {
	const opts = options as Record<string, unknown>
	const set = (name: string, value: unknown): void => {
		if (value === undefined) Reflect.deleteProperty(opts, name)
		else opts[name] = value
	}
	for (const [names, range] of NUMBERS) for (const name of names.split(' ')) if (name in opts) set(name, toNumber(opts[name], name, range))
	for (const [names, values] of CHOICES) for (const name of names.split(' ')) if (name in opts) set(name, oneOf(opts[name], values, undefined, name))
	for (const name of ['catAxisCrossesAt', 'valAxisCrossesAt']) {
		if (name in opts && !CROSSES.includes(opts[name] as string)) set(name, toNumber(opts[name], name, SCALE))
	}
	// Names of fonts and number formats are text
	for (const name of Object.keys(opts)) {
		if (/(FontFace|FormatCode)$/.test(name) && opts[name] !== undefined && opts[name] !== null && typeof opts[name] !== 'string') {
			warn(`\`${name}\` should be text, not ${describe(opts[name])}. It is ignored`)
			set(name, undefined)
		}
	}
	for (const name of ['catAxisMajorUnit', 'catAxisMinorUnit', 'valAxisMajorUnit', 'valAxisMinorUnit']) if (opts[name] === 0) set(name, undefined)
	return checkAxisRanges(options)
}

/** An axis which starts above its end shows nothing, so such a start and end are removed */
export function checkAxisRanges<T extends ChartOptions> (options: T): T {
	for (const axis of ['catAxis', 'valAxis'] as const) {
		const [min, max] = [options[`${axis}MinVal`], options[`${axis}MaxVal`]]
		if (typeof min === 'number' && typeof max === 'number' && min >= max) {
			warn(`\`${axis}MinVal\` (${min}) should be less than \`${axis}MaxVal\` (${max}). Both are ignored`)
			Reflect.deleteProperty(options, `${axis}MinVal`)
			Reflect.deleteProperty(options, `${axis}MaxVal`)
		}
	}
	return options
}

function normalizeOptions (type: ChartName | 'combo', options: ChartOptions | null = {}): NormalizedOptions {
	const opts = sanitizeOptions(clone(options ?? {}))
	const defaultGridLine: ChartGridLine = type === 'scatter' ? { color: 'D9D9D9', size: 1 } : { style: 'none' }

	const barGrouping = normalizeGrouping(type, opts)
	const dataBorder = opts.dataBorder && completeBorder(opts.dataBorder, { color: 'F9F9F9', pt: 0.75 })
	const chartColors = Array.isArray(opts.chartColors) && opts.chartColors.length > 0 ? opts.chartColors : undefined
	if (opts.chartColors !== undefined && opts.chartColors !== null && !chartColors) warn(`\`chartColors\` should be an array of colors, such as ['2F6FED', '12A594'], not ${describe(opts.chartColors)}. Using the default colors`)
	const axisList = <T extends object>(list: T[] | undefined, name: string): T[] | undefined => {
		if (list === undefined || list === null) return undefined
		if (Array.isArray(list)) return list.map(item => (isPlainObject(item) ? sanitizeOptions(item as ChartOptions) as T : {} as T))
		warn(`\`${name}\` should be an array with the options of the primary and the secondary axis, not ${describe(list)}. It is ignored`)
		return undefined
	}

	return {
		...opts,
		barGrouping,
		barDir: oneOf(opts.barDir, ['col', 'bar'], 'col', 'barDir'),
		barGapDepthPct: clamp(opts.barGapDepthPct, 0, 500, 150),
		barGapWidthPct: clamp(opts.barGapWidthPct, 0, 500, isStacked({ barGrouping }) ? 50 : 150),
		bar3DShape: oneOf(opts.bar3DShape, ['box', 'cone', 'coneToMax', 'cylinder', 'pyramid', 'pyramidToMax'], 'box', 'bar3DShape'),
		catAxes: axisList(opts.catAxes, 'catAxes'),
		catGridLine: opts.catGridLine ?? defaultGridLine,
		chartColors: chartColors ?? (isPie(type) ? PIE_COLORS : CHART_COLORS),
		chartArea: opts.chartArea && { ...opts.chartArea, border: opts.chartArea.border && completeBorder(opts.chartArea.border) },
		dataBorder,
		dataLabelPosition: normalizeLabelPosition(type, { ...opts, barGrouping }),
		// NOTE: A `null` is a gap, as it is in PowerPoint
		displayBlanksAs: oneOf(opts.displayBlanksAs, ['gap', 'span', 'zero'], 'gap', 'displayBlanksAs'),
		legendPos: oneOf(opts.legendPos, ['b', 'l', 'r', 't', 'tr'], 'r', 'legendPos'),
		lineDataSymbol: oneOf(opts.lineDataSymbol, ['circle', 'dash', 'diamond', 'dot', 'none', 'plus', 'square', 'star', 'triangle', 'x'], 'circle', 'lineDataSymbol'),
		lineDataSymbolLineSize: opts.lineDataSymbolLineSize ?? 0.75,
		lineDataSymbolSize: Math.round(clamp(opts.lineDataSymbolSize, 2, 72, 6)),
		// The points of a scatter chart are not in any order, so a line between them is only drawn when asked for
		lineSize: opts.lineSize ?? (type === 'scatter' && opts.lineDataSymbol !== 'none' && !opts.lineSmooth && !(Array.isArray(opts.lineDash) && opts.lineDash.length > 0) ? 0 : 2),
		plotArea: opts.plotArea && { ...opts.plotArea, border: opts.plotArea.border && completeBorder(opts.plotArea.border) },
		radarStyle: oneOf(opts.radarStyle, ['standard', 'marker', 'filled'], 'standard', 'radarStyle'),
		serGridLine: opts.serGridLine ?? defaultGridLine,
		// Whoever gives a title or the position of the legend, wants to see it
		showLegend: opts.showLegend ?? (opts.legendPos !== undefined && opts.legendPos !== null),
		showTitle: opts.showTitle ?? (opts.title !== undefined && opts.title !== null && opts.title !== ''),
		valAxes: axisList(opts.valAxes, 'valAxes'),
		valGridLine: opts.valGridLine ?? (type === 'scatter' ? defaultGridLine : {}),
		v3DPerspective: Math.round(clamp(opts.v3DPerspective, 0, 240, 30)),
		v3DRotX: Math.round(clamp(opts.v3DRotX, -90, 90, 30)),
		v3DRotY: Math.round(clamp(opts.v3DRotY, 0, 360, 30)),
	}
}

function completeBorder (border: BorderProps, defaults = { color: '363636', pt: 1 }): BorderProps {
	return { ...border, color: border.color ?? defaults.color, pt: toNumber(border.pt, 'border.pt', LINE, defaults.pt) }
}

function normalizeGrouping (type: ChartName | 'combo', { barGrouping }: ChartOptions): ChartOptions['barGrouping'] {
	switch (type) {
		case 'area':
			return oneOf(barGrouping === 'clustered' ? undefined : barGrouping, ['standard', 'stacked', 'percentStacked'], 'standard', 'barGrouping')
		case 'bar':
			return oneOf(barGrouping === 'standard' ? undefined : barGrouping, ['clustered', 'stacked', 'percentStacked'], 'clustered', 'barGrouping')
		case 'line':
			return oneOf(barGrouping === 'clustered' ? undefined : barGrouping, ['standard', 'stacked', 'percentStacked'], 'standard', 'barGrouping')
		case 'bar3D':
			return oneOf(barGrouping, ['clustered', 'stacked', 'percentStacked', 'standard'], 'standard', 'barGrouping')
		default:
			return undefined
	}
}

/**
 * IMPORTANT: PowerPoint refuses to open files having a position which is not valid for the type of chart
 * @see https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/e2b1697c-7adc-463d-9081-3daef72f656f
 */
function normalizeLabelPosition (type: ChartName | 'combo', options: ChartOptions): ChartOptions['dataLabelPosition'] {
	const allowed = new Map<ChartName | 'combo', string[]>([
		['bar', isStacked(options) ? ['ctr', 'inBase', 'inEnd'] : ['ctr', 'inBase', 'inEnd', 'outEnd']],
		['bubble', ['b', 'ctr', 'l', 'r', 't']],
		['bubble3D', ['b', 'ctr', 'l', 'r', 't']],
		['line', ['b', 'ctr', 'l', 'r', 't']],
		['pie', ['bestFit', 'ctr', 'inEnd', 'outEnd']],
		['scatter', ['b', 'ctr', 'l', 'r', 't']],
	]).get(type)
	const position = options.dataLabelPosition
	if (position === undefined || position === null) return undefined
	// Every part of a combo chart checks this for itself, as what is possible depends on its type
	if (allowed?.includes(position) || type === 'combo') return position
	warn(`\`dataLabelPosition\` "${String(position)}" is not available for ${isStacked(options) ? 'stacked ' : ''}${type} charts, so it is ignored${allowed ? ` (options: ${allowed.join(', ')})` : ''}`)
	return undefined
}
