/**
 * Creates `ppt/charts/chart*.xml`
 * IMPORTANT: The order of elements is fixed by the specification, and PowerPoint needs to repair files having another one
 * @see ISO/IEC 29500-1, 21.2 (DrawingML - Charts)
 */

import { CHART_COLORS, DEF_FONT_SIZE } from '../constants'
import type { Color } from '../types'
import { DEF_CHART_SHADOW, fillXml, shadowXml } from '../utils/color'
import { clamp, oneOf, toBoolean, toNumber, toUuid, warn } from '../utils/misc'
import { el, NS, textEl, val, XML_HEADER } from '../utils/xml'
import { axesXml, AXIS_IDS, DATE_FORMAT, usesSecondaryAxes } from './axes'
import { isPie, isStacked, type ChartPart, type NormalizedOptions, type NormalizedSeries, type SerializedChart } from './options'
import { borderXml, chartFillXml, chartLineXml, fontXml, textStyleXml, titleXml, type ChartFont } from './parts'
import { cellRange, headerCell, seriesColumns } from './workbook'

const LANG = /^[a-z]{2,3}(-[a-z0-9]{2,8})*$/i

/** @param lang - language of the presentation, which texts are in unless the chart has its own */
export function createChartXml (source: SerializedChart, lang: string): string {
	const withLang = <T extends NormalizedOptions>(options: T): T => ({ ...options, lang: typeof options.lang === 'string' && LANG.test(options.lang) ? options.lang : lang })
	const chart: SerializedChart = { ...source, options: withLang(source.options), parts: source.parts.map(part => ({ ...part, options: withLang(part.options) })) }
	const opts = chart.options
	const { layout, chartArea, plotArea } = opts
	const hasFrame = !!(chartArea?.fill || chartArea?.border)

	const titlePosition = opts.titlePos && { x: clamp(opts.titlePos.x / chart.width, 0, 1, 0), y: clamp(opts.titlePos.y / chart.height, 0, 1, 0) }
	const title = opts.showTitle && titleXml(opts.title ?? 'Chart Title', {
		align: opts.titleAlign,
		bold: opts.titleBold,
		color: opts.titleColor,
		fontFace: opts.titleFontFace,
		fontSize: opts.titleFontSize ?? 18,
		lang: opts.lang,
		rotate: opts.titleRotate,
	}, titlePosition)

	const view3D = chart.type === 'bar3D' && el('c:view3D', null,
		val('c:rotX', opts.v3DRotX), val('c:rotY', opts.v3DRotY), val('c:rAngAx', !!opts.v3DRAngAx), val('c:perspective', opts.v3DPerspective))

	const legend = opts.showLegend && el('c:legend', null,
		val('c:legendPos', opts.legendPos),
		val('c:overlay', 0),
		textStyleXml({ color: opts.legendColor, fontFace: opts.legendFontFace, fontSize: opts.legendFontSize, lang: opts.lang }))

	return XML_HEADER + el('c:chartSpace', { 'xmlns:c': NS.c, 'xmlns:a': NS.a, 'xmlns:r': NS.r },
		val('c:date1904', 0),
		val('c:roundedCorners', hasFrame && (chartArea?.roundedCorners ?? true)),
		el('c:chart', null,
			title,
			val('c:autoTitleDeleted', !title),
			view3D,
			el('c:plotArea', null,
				layout
					? el('c:layout', null, el('c:manualLayout', null,
						val('c:layoutTarget', 'inner'), val('c:xMode', 'edge'), val('c:yMode', 'edge'),
						val('c:x', clamp(layout.x, 0, 1, 0)), val('c:y', clamp(layout.y, 0, 1, 0)), val('c:w', clamp(layout.w, 0, 1, 1)), val('c:h', clamp(layout.h, 0, 1, 1))))
					: '<c:layout/>',
				chart.parts.map(part => partXml(chart, part)),
				!isPie(chart.type) && axesXml(chart),
				!!opts.showDataTable && dataTableXml(opts),
				el('c:spPr', null, fillXml(plotArea?.fill) || '<a:noFill/>', borderXml(plotArea?.border) || '<a:ln><a:noFill/></a:ln>')),
			legend,
			val('c:plotVisOnly', 1),
			val('c:dispBlanksAs', opts.displayBlanksAs)),
		el('c:spPr', null, fillXml(chartArea?.fill) || '<a:noFill/>', borderXml(chartArea?.border) || '<a:ln><a:noFill/></a:ln>'),
		textStyleXml({ lang: opts.lang }),
		// The embedded workbook is the only relationship of a chart
		el('c:externalData', { 'r:id': 'rId1' }, val('c:autoUpdate', 0)))
}

function dataTableXml (opts: NormalizedOptions): string {
	return el('c:dTable', null,
		val('c:showHorzBorder', toBoolean(opts.showDataTableHorzBorder) ?? true),
		val('c:showVertBorder', toBoolean(opts.showDataTableVertBorder) ?? true),
		val('c:showOutline', toBoolean(opts.showDataTableOutline) ?? true),
		val('c:showKeys', toBoolean(opts.showDataTableKeys) ?? true),
		el('c:spPr', null, '<a:noFill/>', chartLineXml({ color: 'D9D9D9', size: 0.75 })),
		textStyleXml({ fontSize: opts.dataTableFontSize, lang: opts.lang }))
}

// Types ============================================================================================

function partXml (chart: SerializedChart, part: ChartPart): string {
	const { type, options: opts, series } = part
	const ids = AXIS_IDS[usesSecondaryAxes(opts) ? 'secondary' : 'primary']
	const axes = val('c:axId', ids.category) + val('c:axId', ids.value)
	// A doughnut has a ring for each of the series, while a pie can only show one
	const seriesXml = (type === 'pie' ? series.slice(0, 1) : series).map(item => createSeriesXml(chart, part, item))
	const varyColors = val('c:varyColors', isPie(type))

	switch (type) {
		case 'area':
			return el('c:areaChart', null, val('c:grouping', opts.barGrouping ?? 'standard'), varyColors, seriesXml, axes)
		case 'bar':
			return el('c:barChart', null,
				val('c:barDir', opts.barDir), val('c:grouping', opts.barGrouping ?? 'clustered'), varyColors, seriesXml,
				val('c:gapWidth', Math.round(opts.barGapWidthPct)), val('c:overlap', isStacked(opts) ? 100 : Math.round(clamp(opts.barOverlapPct, -100, 100, 0))), axes)
		case 'bar3D':
			return el('c:bar3DChart', null,
				val('c:barDir', opts.barDir), val('c:grouping', opts.barGrouping ?? 'standard'), varyColors, seriesXml,
				val('c:gapWidth', Math.round(opts.barGapWidthPct)), val('c:gapDepth', Math.round(opts.barGapDepthPct)), val('c:shape', opts.bar3DShape), axes, val('c:axId', AXIS_IDS.series))
		case 'bubble':
		case 'bubble3D':
			return el('c:bubbleChart', null, varyColors, seriesXml, axes)
		case 'doughnut':
			return el('c:doughnutChart', null, varyColors, seriesXml, firstSliceXml(opts), val('c:holeSize', Math.round(clamp(opts.holeSize, 1, 90, 50))))
		case 'line':
			return el('c:lineChart', null, val('c:grouping', opts.barGrouping ?? 'standard'), varyColors, seriesXml, val('c:marker', 1), axes)
		case 'pie':
			return el('c:pieChart', null, varyColors, seriesXml, firstSliceXml(opts))
		case 'radar':
			return el('c:radarChart', null, val('c:radarStyle', opts.radarStyle), varyColors, seriesXml, axes)
		case 'scatter':
			return el('c:scatterChart', null, val('c:scatterStyle', 'lineMarker'), varyColors, seriesXml, axes)
	}
}

const firstSliceXml = (opts: NormalizedOptions): string => val('c:firstSliceAng', Math.round((((Number(opts.firstSliceAng) || 0) % 360) + 360) % 360))

// Series ===========================================================================================

function createSeriesXml (chart: SerializedChart, part: ChartPart, series: NormalizedSeries): string {
	const { type, options: opts } = part
	const columns = seriesColumns(chart, series)
	const header = val('c:idx', series.index) + val('c:order', series.index) + el('c:tx', null, stringRef('c:strRef', headerCell(columns.values), [series.name]))
	const style = el('c:spPr', null, seriesStyleXml(part, series))
	const points = dataPointsXml(chart, part, series)
	const labels = dataLabelsXml(chart, part, series) + trendlineXml(part, series)
	const marker = ['line', 'radar', 'scatter'].includes(type) ? markerXml(part, series.color) : ''

	if (type === 'scatter' || type === 'bubble' || type === 'bubble3D') {
		const count = chart.xValues.length
		const xy = [
			el('c:xVal', null, numberRef(cellRange(1, count), chart.xValues, count)),
			el('c:yVal', null, numberRef(cellRange(columns.values, count), series.values, count, opts.dataTableFormatCode)),
		]
		return type === 'scatter'
			? el('c:ser', null, header, style, marker, points, labels, xy, val('c:smooth', !!opts.lineSmooth))
			: el('c:ser', null, header, style, val('c:invertIfNegative', 0), points, labels, xy,
				el('c:bubbleSize', null, numberRef(cellRange(columns.sizes, count), series.sizes, count)), val('c:bubble3D', type === 'bubble3D'))
	}

	const count = chart.categories[0].length
	const data = el('c:cat', null, categoriesXml(chart, count)) + el('c:val', null, numberRef(cellRange(columns.values, count), series.values, count, opts.dataTableFormatCode))
	const isBar = type === 'bar' || type === 'bar3D'
	return el('c:ser', null, header, style, isBar && val('c:invertIfNegative', 0), marker, points, labels, data, type === 'line' && val('c:smooth', !!opts.lineSmooth))
}

function seriesStyleXml ({ type, options: opts, series }: ChartPart, item: NormalizedSeries): string {
	const shadow = opts.shadow ? shadowXml(opts.shadow, DEF_CHART_SHADOW) : ''
	// A list has one for each of the series
	const position = Math.max(0, series.findIndex(other => other.index === item.index))
	const lineDash = Array.isArray(opts.lineDash) ? opts.lineDash[position % opts.lineDash.length] : opts.lineDash
	const line = chartLineXml({ color: item.color, size: opts.lineSize, cap: opts.lineCap, dash: lineDash, opacity: opts.chartColorsOpacity })

	if (type === 'line' || type === 'scatter' || (type === 'radar' && opts.radarStyle !== 'filled')) return line + shadow
	return chartFillXml(item.color, opts.chartColorsOpacity) + (borderXml(opts.dataBorder) || (type === 'radar' ? line : '')) + shadow
}

function markerXml ({ type, options: opts }: ChartPart, color: Color): string {
	// Only the `marker` style of a radar chart has symbols
	if (opts.lineDataSymbol === 'none' || (type === 'radar' && opts.radarStyle !== 'marker')) return el('c:marker', null, val('c:symbol', 'none'))
	return el('c:marker', null,
		val('c:symbol', opts.lineDataSymbol),
		val('c:size', opts.lineDataSymbolSize),
		el('c:spPr', null, chartFillXml(color, opts.chartColorsOpacity), chartLineXml({ color: opts.lineDataSymbolLineColor ?? color, size: opts.lineDataSymbolLineSize })))
}

const TRENDLINES = { exponential: 'exp', linear: 'linear', logarithmic: 'log', movingAverage: 'movingAvg', polynomial: 'poly', power: 'power' } as const

function trendlineXml ({ type, options: opts }: ChartPart, { trendline, color }: NormalizedSeries): string {
	if (!trendline) return ''
	if (!['area', 'bar', 'bubble', 'line', 'scatter'].includes(type) || isStacked(opts)) {
		warn(`Ignored \`trendline\`: it is not available for ${isStacked(opts) ? 'stacked' : type} charts (only for area, bar, bubble, line and scatter charts which are not stacked)`)
		return ''
	}
	const forward = toNumber(trendline.forward, 'trendline.forward', [0, 1e6])
	const backward = toNumber(trendline.backward, 'trendline.backward', [0, 1e6])
	const name = oneOf(trendline.type, ['exponential', 'linear', 'logarithmic', 'movingAverage', 'polynomial', 'power'], 'linear', 'trendline.type')
	return el('c:trendline', null,
		// Without a name, PowerPoint makes one up from the type of line and the name of the series
		trendline.name !== undefined && trendline.name !== null && trendline.name !== '' && textEl('c:name', String(trendline.name)),
		el('c:spPr', null, chartLineXml({ color: trendline.color ?? color, size: trendline.width ?? 1.5, cap: 'round', dash: trendline.dashType ?? 'sysDot' })),
		val('c:trendlineType', TRENDLINES[name]),
		name === 'polynomial' && val('c:order', Math.round(clamp(trendline.order, 2, 6, 2))),
		name === 'movingAverage' && val('c:period', Math.round(clamp(trendline.period, 2, 255, 2))),
		!!forward && val('c:forward', forward),
		!!backward && val('c:backward', backward),
		val('c:dispRSqr', !!trendline.showRSquared),
		val('c:dispEq', !!trendline.showEquation))
}

/** Colors of individual values */
function getPointColors (chart: SerializedChart, { type, options: opts, series, hasOwnColors }: ChartPart, item: NormalizedSeries): Array<Color | undefined> {
	const { chartColors } = opts
	const invertedColors = Array.isArray(opts.invertedColors) && opts.invertedColors.length > 0 ? opts.invertedColors : undefined
	const pick = (colors: Color[], idx: number): Color => colors[idx % colors.length]
	const own = (item.pointColors ?? []).map(color => color ?? undefined)

	// Every slice has its own color
	if (isPie(type)) return chart.categories[0].map((_, idx) => own[idx] ?? pick(chartColors, idx))
	if ((type !== 'bar' && type !== 'bar3D') || !hasOwnColors || series.length !== 1) return own
	// So do the bars of a single series, when there are several colors to choose from (and it has none of its own)
	const isMultiColor = chartColors !== CHART_COLORS && chartColors.length > 1 && !item.hasOwnColor
	if (!isMultiColor && !invertedColors) return own
	return item.values.map((value, idx) => own[idx] ?? ((value ?? 0) < 0 && invertedColors ? pick(invertedColors, idx) : isMultiColor ? pick(chartColors, idx) : undefined))
}

function dataPointsXml (chart: SerializedChart, part: ChartPart, series: NormalizedSeries): string {
	const { type } = part
	return getPointColors(chart, part, series).map((color, idx) => {
		if (!color) return ''
		const isMarker = ['line', 'radar', 'scatter'].includes(type)
		const isBar = type === 'bar' || type === 'bar3D'
		return el('c:dPt', null,
			val('c:idx', idx),
			isBar && val('c:invertIfNegative', 0),
			isMarker && markerXml(part, color),
			val('c:bubble3D', type === 'bubble3D'),
			el('c:spPr', null, seriesStyleXml(part, { ...series, color: isMarker ? series.color : color })))
	}).join('')
}

// Labels ===========================================================================================

function dataLabelsXml (chart: SerializedChart, part: ChartPart, series: NormalizedSeries): string {
	const { type, options: opts } = part
	const pie = isPie(type)
	const hasScatterLabels = type === 'scatter' && opts.showLabel && opts.dataLabelFormatScatter !== 'XY'
	const labels: Array<string | null> = series.dataLabels ?? (hasScatterLabels ? series.labels : [])
	const withXY = hasScatterLabels && !series.dataLabels && opts.dataLabelFormatScatter === 'customXY'
	const font = {
		bold: opts.dataLabelFontBold,
		color: opts.dataLabelColor,
		fontFace: opts.dataLabelFontFace,
		fontSize: opts.dataLabelFontSize ?? DEF_FONT_SIZE,
		italic: opts.dataLabelFontItalic,
		lang: opts.lang,
	}
	const showXY = type === 'scatter' && !!opts.showLabel && opts.dataLabelFormatScatter === 'XY'
	// Whole numbers get a thousands separator, which would round any other number
	const isWhole = part.series.every(item => item.values.every(value => value === null || Number.isInteger(value)))
	const defaultFormat = pie && opts.showPercent && !opts.showValue ? '0%' : type === 'scatter' || pie || !isWhole ? 'General' : '#,##0'
	const style: LabelStyle = {
		numFmt: el('c:numFmt', { formatCode: String(opts.dataLabelFormatCode ?? defaultFormat), sourceLinked: 0 }),
		txPr: textStyleXml(font),
		position: opts.dataLabelPosition ? val('c:dLblPos', opts.dataLabelPosition) : '',
		flags: [
			val('c:showLegendKey', 0),
			val('c:showVal', !!opts.showValue || showXY),
			val('c:showCatName', (pie && !!opts.showLabel) || showXY),
			val('c:showSerName', !!opts.showSerName),
			val('c:showPercent', pie && !!opts.showPercent),
			val('c:showBubbleSize', 0),
		].join(''),
		font,
	}
	// The labels of slices have the color of their slice, not the one of the series
	const fills = opts.dataLabelBkgrdColors && pie ? getPointColors(chart, part, series) : []
	const pointLabels = Array.from({ length: Math.max(labels.length, fills.length) }, (_, idx) =>
		pointLabelXml(series, idx, labels[idx], fills[idx], style, withXY ? [chart.xValues[idx], series.values[idx]] : undefined))

	return el('c:dLbls', null,
		pointLabels,
		style.numFmt,
		opts.dataLabelBkgrdColors && !pie ? el('c:spPr', null, chartFillXml(series.color)) : '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>',
		style.txPr,
		style.position,
		style.flags,
		pie && val('c:showLeaderLines', !!opts.showLeaderLines))
}

/** What the labels of a series have in common */
interface LabelStyle {
	numFmt: string
	txPr: string
	position: string
	flags: string
	font: ChartFont
}

/**
 * Label of a single value: one with a text instead of the value, or with its own background
 * @param xy - X and Y value to show after the text
 */
function pointLabelXml (series: NormalizedSeries, idx: number, label: string | null | undefined, fill: Color | undefined, style: LabelStyle, xy?: Array<number | null>): string {
	const background = fill ? el('c:spPr', null, chartFillXml(fill)) : ''
	if (label === null || label === undefined) {
		return fill ? el('c:dLbl', null, val('c:idx', idx), style.numFmt, background, style.txPr, style.position, style.flags) : ''
	}
	// Points without text have no label, which allows for only labelling some of them
	const text = String(label)
	if (!text.trim()) return el('c:dLbl', null, val('c:idx', idx), val('c:delete', 1))

	// NOTE: These do not follow the style of the other labels, so they need their own
	const font = fontXml('a:rPr', style.font)
	const run = (content: string): string => el('a:r', null, font, textEl('a:t', content))
	// Ids only have to differ, so they are derived from the position, which gives the same file every time
	const field = (type: string, value: number | null): string => el('a:fld', { id: `{${toUuid(`${series.index}:${idx}:${type}`)}}`, type }, font, textEl('a:t', value ?? ''))
	const content = xy ? [run(`${text} (`), field('XVALUE', xy[0]), run(', '), field('YVALUE', xy[1]), run(')')] : run(text)

	return el('c:dLbl', null,
		val('c:idx', idx),
		el('c:tx', null, el('c:rich', null, '<a:bodyPr/><a:lstStyle/>', el('a:p', null, content))),
		background,
		style.position,
		val('c:showLegendKey', 0), val('c:showVal', 1), val('c:showCatName', 0), val('c:showSerName', 0), val('c:showPercent', 0), val('c:showBubbleSize', 0),
		xy && el('c:extLst', null, el('c:ext', { uri: '{CE6537A1-D6FC-4f65-9D91-7224C49458BB}', 'xmlns:c15': 'http://schemas.microsoft.com/office/drawing/2012/chart' }, '<c15:dlblFieldTable/>')))
}

// Data =============================================================================================

// Each reference also has a copy of the data, which is shown until the workbook is opened

function stringRef (tag: 'c:strRef', range: string, values: Array<string | number>): string {
	return el(tag, null, textEl('c:f', range), el('c:strCache', null, val('c:ptCount', values.length), pointsXml(values)))
}

function numberRef (range: string, values: Array<number | null>, count: number, formatCode = 'General'): string {
	return el('c:numRef', null, textEl('c:f', range), el('c:numCache', null, textEl('c:formatCode', formatCode), val('c:ptCount', count), pointsXml(values.slice(0, count))))
}

/** Empty values are gaps, which have no point at all */
function pointsXml (values: Array<string | number | null>): string {
	return values.map((value, idx) => (value === null || value === '' ? '' : el('c:pt', { idx }, textEl('c:v', value)))).join('')
}

function categoriesXml (chart: SerializedChart, count: number): string {
	const levels = chart.categories
	const range = cellRange(1, count, levels.length)

	if (levels.length > 1) {
		return el('c:multiLvlStrRef', null, textEl('c:f', range),
			el('c:multiLvlStrCache', null, val('c:ptCount', count), levels.map(level => el('c:lvl', null, pointsXml(level)))))
	}
	if (chart.isDateAxis) return numberRef(range, levels[0].map(value => (typeof value === 'number' ? value : null)), count, String(chart.options.catLabelFormatCode ?? DATE_FORMAT))
	return stringRef('c:strRef', range, levels[0])
}
