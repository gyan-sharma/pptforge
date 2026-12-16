/** Axes of a chart. The order of elements is fixed by the specification (CT_CatAx, CT_DateAx, CT_ValAx and CT_SerAx) */

import type { ChartGridLine, ChartOptions } from '../types'
import { oneOf, toNumber, warn } from '../utils/misc'
import { el, val } from '../utils/xml'
import { checkAxisRanges, isXY, OWN_AXIS_OPTIONS, withoutUndefined, type ChartPart, type NormalizedOptions, type SerializedChart } from './options'
import { chartLineXml, textStyleXml, titleXml, type ChartFont } from './parts'

/** Ids only need to be unique within a chart */
export const AXIS_IDS = {
	primary: { category: 111111101, value: 111111102 },
	secondary: { category: 111111103, value: 111111104 },
	series: 111111105,
}
type AxisGroup = 'primary' | 'secondary'

const TICK_MARKS = { none: 'none', inside: 'in', outside: 'out', cross: 'cross' }
/** Format of dates as categories, unless there is a `catLabelFormatCode` */
export const DATE_FORMAT = 'yyyy-mm-dd'

interface AxisStyle {
	id: number
	crossId: number
	position: 'b' | 'l' | 'r' | 't'
	scaling: string
	hidden?: boolean
	gridLines: string
	title?: string
	titleFont: ChartFont
	formatCode: string
	majorTickMark: keyof typeof TICK_MARKS
	minorTickMark: keyof typeof TICK_MARKS
	labelPos: string
	labelFont: ChartFont
	line: { show?: boolean, color?: string, size?: number, style?: string }
	crosses: number | string
}

/** Everything the 4 types of axes have in common. `extra` holds the elements which differ */
/** Mid grey of the theme text color, so axes and gridlines follow the theme of the presentation (`888888` in the default theme, and close to it) */
const AXIS_COLOR = 'tx1+50%'

function axisXml (tag: 'c:catAx' | 'c:dateAx' | 'c:serAx' | 'c:valAx', axis: AxisStyle, ...extra: Array<string | false | undefined>): string {
	return el(tag, null,
		val('c:axId', axis.id),
		el('c:scaling', null, axis.scaling),
		val('c:delete', !!axis.hidden),
		val('c:axPos', axis.position),
		axis.gridLines,
		axis.title !== undefined && titleXml(axis.title, axis.titleFont),
		el('c:numFmt', { formatCode: axis.formatCode, sourceLinked: 0 }),
		val('c:majorTickMark', TICK_MARKS[axis.majorTickMark] ?? 'out'),
		val('c:minorTickMark', TICK_MARKS[axis.minorTickMark] ?? 'none'),
		val('c:tickLblPos', axis.labelPos),
		el('c:spPr', null, axis.line.show === false
			? '<a:ln><a:noFill/></a:ln>'
			: chartLineXml({ color: axis.line.color ?? AXIS_COLOR, size: axis.line.size ?? 1, dash: axis.line.style })),
		textStyleXml(axis.labelFont),
		val('c:crossAx', axis.crossId),
		typeof axis.crosses === 'number' ? val('c:crossesAt', axis.crosses) : val('c:crosses', axis.crosses),
		...extra)
}

/** @param option - name to use in warnings */
function gridLineXml (tag: 'c:majorGridlines' | 'c:minorGridlines', line: ChartGridLine | undefined, option: string): string {
	if (line === undefined || line === null) return ''
	if (typeof line !== 'object' || Array.isArray(line)) {
		warn(`\`${option}\` should be an object like \`{ color: 'D9D9D9', size: 1 }\`, or \`{ style: 'none' }\` for no lines. It is ignored`)
		return ''
	}
	const style = oneOf(line.style, ['solid', 'dash', 'dot', 'none'], 'solid', `${option}.style`)
	const size = toNumber(line.size, `${option}.size`, [0, 1584], 1)
	if (style === 'none' || size <= 0) return ''
	return el(tag, null, el('c:spPr', null, chartLineXml({ color: line.color ?? AXIS_COLOR, size, cap: line.cap, dash: style })))
}

/** The title of an axis shows when there is one, unless told otherwise */
function axisTitle (show: boolean | undefined, title: unknown): string | undefined {
	const hasTitle = title !== undefined && title !== null && title !== ''
	return show ?? hasTitle ? String(hasTitle ? title : 'Axis Title') : undefined
}

function scalingXml (orientation = 'minMax', max?: number, min?: number, logBase?: number): string {
	// A logarithmic scale has no zero or negative numbers
	const fits = (value: number | undefined | null): value is number => value !== undefined && value !== null && (!logBase || value > 0)
	if (logBase && [max, min].some(value => value !== undefined && value !== null && value <= 0)) {
		warn('`valAxisMinVal` and `valAxisMaxVal` should be more than 0 for an axis with `valAxisLogScaleBase`. Ignored the one which is not')
	}
	return [
		logBase ? val('c:logBase', logBase) : '',
		val('c:orientation', orientation),
		fits(max) ? val('c:max', max) : '',
		fits(min) ? val('c:min', min) : '',
	].join('')
}

const TIME_UNITS = ['days', 'months', 'years']

function timeUnitXml (tag: string, unit: unknown, option: string): string {
	if (unit === undefined || unit === null || unit === '') return ''
	const name = String(unit).toLowerCase()
	if (TIME_UNITS.includes(name)) return val(tag, name)
	warn(`Unknown \`${option}\`: "${String(unit)}". It is ignored (options: ${TIME_UNITS.join(', ')})`)
	return ''
}

/** Horizontal axis of most charts: categories, dates, or the X values of scatter and bubble charts */
export function categoryAxisXml (chart: SerializedChart, opts: NormalizedOptions, group: AxisGroup): string {
	const isXYChart = isXY(chart.type)
	const isDate = chart.isDateAxis
	const axis: AxisStyle = {
		id: AXIS_IDS[group].category,
		crossId: AXIS_IDS[group].value,
		position: opts.barDir === 'col' ? 'b' : 'l',
		scaling: scalingXml(opts.catAxisOrientation, opts.catAxisMaxVal, opts.catAxisMinVal),
		hidden: opts.catAxisHidden,
		gridLines: gridLineXml('c:majorGridlines', opts.catGridLine, 'catGridLine') + gridLineXml('c:minorGridlines', opts.catMinorGridLine, 'catMinorGridLine'),
		title: axisTitle(opts.showCatAxisTitle, opts.catAxisTitle),
		titleFont: { color: opts.catAxisTitleColor, fontFace: opts.catAxisTitleFontFace, fontSize: opts.catAxisTitleFontSize, rotate: opts.catAxisTitleRotate },
		// NOTE: Categories which are text have no use for a number format
		formatCode: String((isDate || isXYChart ? opts.catLabelFormatCode : undefined) ?? (isDate ? DATE_FORMAT : 'General')),
		majorTickMark: opts.catAxisMajorTickMark ?? (chart.type === 'scatter' ? 'none' : 'outside'),
		minorTickMark: opts.catAxisMinorTickMark ?? 'none',
		labelPos: opts.catAxisLabelPos ?? (opts.barDir === 'col' ? 'low' : 'nextTo'),
		labelFont: {
			bold: opts.catAxisLabelFontBold,
			color: opts.catAxisLabelColor,
			fontFace: opts.catAxisLabelFontFace,
			fontSize: opts.catAxisLabelFontSize,
			italic: opts.catAxisLabelFontItalic,
			lang: opts.lang,
			rotate: opts.catAxisLabelRotate,
		},
		line: { show: opts.catAxisLineShow, color: opts.catAxisLineColor, size: opts.catAxisLineSize, style: opts.catAxisLineStyle },
		crosses: opts.valAxisCrossesAt ?? 'autoZero',
	}
	const majorUnit = opts.catAxisMajorUnit ? val('c:majorUnit', opts.catAxisMajorUnit) : ''
	const minorUnit = opts.catAxisMinorUnit ? val('c:minorUnit', opts.catAxisMinorUnit) : ''

	if (isXYChart) return axisXml('c:valAx', axis, val('c:crossBetween', 'midCat'), majorUnit, minorUnit)
	if (isDate) {
		return axisXml('c:dateAx', axis,
			val('c:auto', 1),
			val('c:lblOffset', 100),
			timeUnitXml('c:baseTimeUnit', opts.catAxisBaseTimeUnit, 'catAxisBaseTimeUnit'),
			majorUnit,
			timeUnitXml('c:majorTimeUnit', opts.catAxisMajorTimeUnit, 'catAxisMajorTimeUnit'),
			minorUnit,
			timeUnitXml('c:minorTimeUnit', opts.catAxisMinorTimeUnit, 'catAxisMinorTimeUnit'))
	}
	return axisXml('c:catAx', axis,
		val('c:auto', 1),
		val('c:lblAlgn', 'ctr'),
		val('c:lblOffset', 100),
		opts.catAxisLabelFrequency ? val('c:tickLblSkip', Math.round(opts.catAxisLabelFrequency)) : '',
		val('c:noMultiLvlLbl', !(opts.catAxisMultiLevelLabels ?? chart.categories.length > 1)))
}

/** @param parts - the parts of the chart which use this axis */
export function valueAxisXml (chart: SerializedChart, opts: NormalizedOptions, group: AxisGroup, parts: ChartPart[] = chart.parts): string {
	const isVertical = opts.barDir === 'col'
	const isPrimary = group === 'primary'
	// Areas start at the axis, but bars need some space there
	const startsAtAxis = chart.parts.some(part => part.type === 'area') && !chart.parts.some(part => part.type === 'bar')
	// The values of these are fractions of the total, which read better as percentages
	const isPercent = parts.length > 0 && parts.every(part => part.options.barGrouping === 'percentStacked')
	const axis: AxisStyle = {
		id: AXIS_IDS[group].value,
		crossId: AXIS_IDS[group].category,
		position: isVertical ? (isPrimary ? 'l' : 'r') : (isPrimary ? 'b' : 't'),
		scaling: scalingXml(opts.valAxisOrientation, opts.valAxisMaxVal, opts.valAxisMinVal, opts.valAxisLogScaleBase),
		hidden: opts.valAxisHidden,
		gridLines: gridLineXml('c:majorGridlines', opts.valGridLine, 'valGridLine') + gridLineXml('c:minorGridlines', opts.valMinorGridLine, 'valMinorGridLine'),
		title: axisTitle(opts.showValAxisTitle, opts.valAxisTitle),
		titleFont: { color: opts.valAxisTitleColor, fontFace: opts.valAxisTitleFontFace, fontSize: opts.valAxisTitleFontSize, rotate: opts.valAxisTitleRotate },
		formatCode: String(opts.valAxisLabelFormatCode ?? (isPercent ? '0%' : 'General')),
		majorTickMark: opts.valAxisMajorTickMark ?? (chart.type === 'scatter' ? 'none' : 'outside'),
		minorTickMark: opts.valAxisMinorTickMark ?? 'none',
		labelPos: opts.valAxisLabelPos ?? (isVertical ? 'nextTo' : 'low'),
		labelFont: {
			bold: opts.valAxisLabelFontBold,
			color: opts.valAxisLabelColor,
			fontFace: opts.valAxisLabelFontFace,
			fontSize: opts.valAxisLabelFontSize,
			italic: opts.valAxisLabelFontItalic,
			lang: opts.lang,
			rotate: opts.valAxisLabelRotate,
		},
		line: { show: opts.valAxisLineShow, color: opts.valAxisLineColor, size: opts.valAxisLineSize, style: opts.valAxisLineStyle },
		// The secondary axis is on the opposite side
		crosses: opts.catAxisCrossesAt ?? (isPrimary ? 'autoZero' : 'max'),
	}
	return axisXml('c:valAx', axis,
		val('c:crossBetween', isXY(chart.type) || (opts.catAxisPosition ? opts.catAxisPosition === 'onTick' : startsAtAxis) ? 'midCat' : 'between'),
		opts.valAxisMajorUnit ? val('c:majorUnit', opts.valAxisMajorUnit) : '',
		opts.valAxisMinorUnit ? val('c:minorUnit', opts.valAxisMinorUnit) : '',
		opts.valAxisDisplayUnit && el('c:dispUnits', null, val('c:builtInUnit', opts.valAxisDisplayUnit), opts.valAxisDisplayUnitLabel && '<c:dispUnitsLbl/>'))
}

/** Depth axis of 3D bar charts */
export function seriesAxisXml (opts: NormalizedOptions): string {
	return axisXml('c:serAx', {
		id: AXIS_IDS.series,
		// Like the category axis, it crosses the one with the values
		crossId: AXIS_IDS.primary.value,
		position: opts.barDir === 'col' ? 'b' : 'l',
		scaling: scalingXml(opts.serAxisOrientation),
		hidden: opts.serAxisHidden,
		gridLines: gridLineXml('c:majorGridlines', opts.serGridLine, 'serGridLine'),
		title: axisTitle(opts.showSerAxisTitle, opts.serAxisTitle),
		titleFont: { color: opts.serAxisTitleColor, fontFace: opts.serAxisTitleFontFace, fontSize: opts.serAxisTitleFontSize, rotate: opts.serAxisTitleRotate },
		formatCode: String(opts.serLabelFormatCode ?? 'General'),
		majorTickMark: 'outside',
		minorTickMark: 'none',
		labelPos: opts.serAxisLabelPos ?? (opts.barDir === 'col' ? 'low' : 'nextTo'),
		labelFont: {
			bold: opts.serAxisLabelFontBold,
			color: opts.serAxisLabelColor,
			fontFace: opts.serAxisLabelFontFace,
			fontSize: opts.serAxisLabelFontSize,
			italic: opts.serAxisLabelFontItalic,
			lang: opts.lang,
		},
		line: { show: opts.serAxisLineShow, color: opts.serAxisLineColor },
		crosses: 'autoZero',
	},
	opts.serAxisLabelFrequency ? val('c:tickLblSkip', Math.round(opts.serAxisLabelFrequency)) : '')
}

/** Secondary axes are used by one or more parts of a combo chart */
export const usesSecondaryAxes = (opts: ChartOptions): boolean => !!(opts.secondaryValAxis || opts.secondaryCatAxis)

/** Create the axes of a chart (pies and doughnuts have none) */
export function axesXml (chart: SerializedChart): string {
	const opts = chart.options
	const partsOf = (group: AxisGroup): ChartPart[] => chart.parts.filter(part => usesSecondaryAxes(part.options) === (group === 'secondary'))
	const hasSecondary = partsOf('secondary').length > 0

	const axisOptions = (group: AxisGroup): NormalizedOptions => {
		const idx = group === 'primary' ? 0 : 1
		// What is set for the parts of the chart using these axes (these have been validated already)
		const own = partsOf(group).map(part => Object.fromEntries(Object.keys(withoutUndefined(part.ownOptions)).map(key => [key, part.options[key as keyof ChartOptions]])))
		// Gridlines of a 2nd axis would not line up with those of the 1st one, so there are none unless asked for
		const base = group === 'primary'
			? opts
			: {
				...Object.fromEntries(Object.entries(opts).filter(([key]) => !OWN_AXIS_OPTIONS.includes(key))),
				valGridLine: { style: 'none' },
				catGridLine: { style: 'none' },
				valMinorGridLine: undefined,
				catMinorGridLine: undefined,
				// The categories are those of the primary axis, so they are only repeated when this axis has options of its own
				catAxisHidden: !opts.catAxes?.[1],
			}
		// What is set for one axis and what is set for the chart meet here, so this is where they are checked together
		return checkAxisRanges(Object.assign({}, base, ...own, withoutUndefined(opts.catAxes?.[idx]), withoutUndefined(opts.valAxes?.[idx])) as NormalizedOptions)
	}

	return [
		categoryAxisXml(chart, axisOptions('primary'), 'primary'),
		valueAxisXml(chart, axisOptions('primary'), 'primary', partsOf('primary')),
		chart.type === 'bar3D' ? seriesAxisXml(opts) : '',
		hasSecondary ? valueAxisXml(chart, axisOptions('secondary'), 'secondary', partsOf('secondary')) + categoryAxisXml(chart, axisOptions('secondary'), 'secondary') : '',
	].join('')
}
