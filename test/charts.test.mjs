import assert from 'node:assert/strict'
import { afterEach, describe, it } from 'node:test'
import { count, matches, PPTForge, exportDeck, readWorkbook } from './helpers.mjs'

/** Collect warnings instead of writing them to the console */
function collect () {
	const warnings = []
	PPTForge.onWarning = (message) => warnings.push(message.replace(/^Slide 1, "Chart 1": /, ''))
	return warnings
}

afterEach(() => { PPTForge.onWarning = null })

/** Create a chart, and return its XML and the sheet with its data */
async function chart (...args) {
	const pptx = new PPTForge()
	pptx.addSlide().addChart(...args)
	const deck = await exportDeck(pptx)
	return { xml: deck.read('ppt/charts/chart1.xml'), sheet: await readWorkbook(deck) }
}
const SERIES = [{ name: 'a', labels: ['x', 'y'], values: [1, 2] }]
const axis = (xml, tag, num = 0) => [...xml.matchAll(new RegExp(`<c:${tag}>.*?</c:${tag}>`, 'g'))][num]?.[0] ?? ''

describe('dates as categories', () => {
	it('are placed by their value, whatever the time zone', async () => {
		const { xml, sheet } = await chart('line', [{ name: 'a', labels: [new Date(2026, 0, 31), new Date('2026-02-28'), new Date(2026, 2, 31, 12)], values: [1, 2, 3] }])
		assert.match(xml, /<c:cat><c:numRef><c:f>Sheet1!\$A\$2:\$A\$4<\/c:f><c:numCache><c:formatCode>yyyy-mm-dd<\/c:formatCode><c:ptCount val="3"\/>/)
		assert.deepEqual(matches(axis(xml, 'cat'), /<c:v>([^<]+)</g), ['46053', '46081', '46112.5'])
		assert.match(xml, /<c:dateAx>.*<c:numFmt formatCode="yyyy-mm-dd" sourceLinked="0"\/>.*<\/c:dateAx>/)
		assert.doesNotMatch(xml, /<c:catAx>/)
		// Excel shows these cells as dates
		assert.match(sheet, /<c r="A2" s="1"><v>46053<\/v><\/c><c r="B2"><v>1<\/v>/)
	})

	it('can be text or numbers, together with a format', async () => {
		const text = await chart('bar', [{ name: 'a', labels: ['2026-01-31', '2026-02-28T12:00:00Z'], values: [1, 2] }], { catLabelFormatCode: 'mmm yy', catAxisBaseTimeUnit: 'months' })
		assert.deepEqual(matches(axis(text.xml, 'cat'), /<c:v>([^<]+)</g), ['46053', '46081.5'])
		assert.match(text.xml, /<c:dateAx>.*<c:numFmt formatCode="mmm yy" sourceLinked="0"\/>.*<c:baseTimeUnit val="months"\/>/)
		const numbers = await chart('bar', [{ name: 'a', labels: [45000, 45001], values: [1, 2] }], { catLabelFormatCode: 'd mmm' })
		assert.match(numbers.xml, /<c:dateAx>/)
		// Without a format, text which looks like a date is just text
		const plain = await chart('bar', [{ name: 'a', labels: ['2026-01-31', '2026-02-28'], values: [1, 2] }])
		assert.match(plain.xml, /<c:catAx>/)
		assert.match(axis(plain.xml, 'cat'), /<c:strRef>.*<c:v>2026-01-31</)
	})

	it('are not made from other text', async () => {
		const warnings = collect()
		for (const labels of [['Jan', 'Feb'], ['2026-02-30', '2026-03-01'], ['2026-01-31', 'later']]) {
			const { xml } = await chart('bar', [{ name: 'a', labels, values: [1, 2] }], { catLabelFormatCode: 'mmm yy' })
			assert.match(xml, /<c:catAx>.*<c:numFmt formatCode="General"/)
			assert.match(axis(xml, 'cat'), /<c:strRef>/)
			assert.doesNotMatch(xml, /<c:dateAx>/)
		}
		assert.equal(warnings.length, 3)
		assert.match(warnings[0], /^`catLabelFormatCode` is for categories which are dates or numbers, .* It is ignored, as "Jan" is neither$/)
		assert.match(warnings[1], /"2026-02-30" is neither/)
	})

	it('are the day which was meant when they end up as text', async () => {
		const warnings = collect()
		// A total next to dates: the dates are text, and still the 1st and the 2nd wherever this runs
		const { xml } = await chart('bar', [{ name: 'a', labels: [new Date(2026, 0, 1), new Date('2026-01-02'), 'Total'], values: [1, 2, 3] }])
		assert.match(xml, /<c:catAx>/)
		assert.deepEqual(matches(axis(xml, 'cat'), /<c:v>([^<]+)</g), ['2026-01-01', '2026-01-02', 'Total'])
		assert.deepEqual(warnings.splice(0), ['Dates as `labels` are spread along a time scale when all labels are dates from 1900 to 9999. They are shown as text, as "Total" is not'])

		// Excel cannot count the days of these
		for (const labels of [[new Date(1900, 0, 15), new Date(2026, 0, 1)], [new Date(2026, 0, 1), new Date(12000, 0, 1)], [new Date(NaN), new Date(2026, 0, 1)]]) {
			assert.match((await chart('bar', [{ name: 'a', labels, values: [1, 2] }])).xml, /<c:catAx>/)
		}
		assert.equal(warnings.length, 3)
		const early = await chart('bar', [{ name: 'a', labels: ['1900-02-28', '1900-03-01'], values: [1, 2] }], { catLabelFormatCode: 'd mmm' })
		assert.match(early.xml, /<c:catAx>/)
		const first = await chart('bar', [{ name: 'a', labels: ['1900-03-01', '9999-12-31'], values: [1, 2] }], { catLabelFormatCode: 'd mmm' })
		assert.deepEqual(matches(axis(first.xml, 'cat'), /<c:v>([^<]+)</g), ['61', '2958465'])
	})

	it('take their format from any part of a combo chart', async () => {
		const data = [{ name: 'a', labels: ['2026-01-31', '2026-02-28'], values: [1, 2] }]
		const { xml } = await chart([{ type: 'bar', data }, { type: 'line', data, options: { catLabelFormatCode: 'mmm yy' } }])
		assert.match(xml, /<c:dateAx>/)
		assert.deepEqual(matches(axis(xml, 'cat'), /<c:v>([^<]+)</g), ['46053', '46081'])
	})
})

describe('chart data', () => {
	it('has to be complete', () => {
		collect()
		const slide = new PPTForge().addSlide()
		assert.throws(() => slide.addChart('scatter', [{ name: 'X' }, { name: 'Y', values: [1, 2] }]), /the first series of a scatter chart holds the X values, so it requires `values`/)
		assert.throws(() => slide.addChart([{ type: 'bar', data: [{ values: [1] }], options: 'stacked' }]), /`options` of chart 1 of the combo chart should be an object like `\{ secondaryValAxis: true \}`, not "stacked"/)
		assert.throws(() => slide.addChart('bar', [{ name: 'Sales', data: [1] }]), /series "Sales" requires `values`: an array of numbers/)
		assert.throws(() => slide.addChart('bar', [{ values: { length: 1e9 } }]), /requires `values`/)
		assert.throws(() => slide.addChart('bar', [{ values: 5 }]), /requires `values`/)
		assert.throws(() => slide.addChart('bar', [null]), /series 1 should be an object, not null/)
		assert.throws(() => slide.addChart('bar', 'data'), /at least one series/)
		assert.throws(() => slide.addChart('bar', [{ values: [1], labels: 'abc' }]), /`labels` of a series should be an array, not "abc"/)
		assert.throws(() => slide.addChart('bar', [{ values: [1], sizes: 3 }]), /`sizes` of a series should be an array/)
		assert.throws(() => slide.addChart('bar', [{ values: [{}] }]), /Invalid chart value: \{\}/)
		assert.throws(() => slide.addChart('bar', [{ values: [Infinity] }]), /Invalid chart value: Infinity/)
		assert.throws(() => slide.addChart('bar', [{ values: new Array(40000).fill(1) }]), /has 40000 items, which is more than the 32000 a chart can show/)
		assert.throws(() => slide.addChart('scatter', [{ values: [1] }]), /require a series with X values, followed by at least one with Y values/)
		assert.throws(() => slide.addChart([]), /a combo chart requires at least one chart/)
		assert.throws(() => slide.addChart(['bar']), /chart 1 of the combo chart should be an object/)
		assert.throws(() => slide.addChart('bar', [{ values: [1] }], 'title'), /options should be an object/)
	})

	it('accepts what can be read as numbers and text', async () => {
		const { xml, sheet } = await chart('bar', [{ name: 2026, labels: ['x', 2, null, new Date(NaN)], values: new Float64Array([1.5, 2, 3, 4]) }, { values: ['5', '', null, undefined] }], { title: 2026 })
		assert.match(xml, /<a:t>2026<\/a:t>/)
		assert.deepEqual(matches(axis(xml, 'cat'), /<c:v>([^<]*)</g), ['x', '2'])
		assert.deepEqual(matches(axis(xml, 'val'), /<c:v>([^<]+)</g), ['1.5', '2', '3', '4'])
		assert.deepEqual(matches(axis(xml, 'val', 1), /<c:v>([^<]+)</g), ['5'])
		assert.match(sheet, /<c r="B1" t="inlineStr"><is><t>2026<\/t>/)
	})

	it('names what it does not know', () => {
		const warnings = collect()
		const slide = new PPTForge().addSlide()
		assert.throws(() => slide.addChart('Line Chart', SERIES), /Unknown chart type: "Line Chart"\. Use one of `pptx\.ChartType`: area, bar, bar3D, bubble, bubble3D, doughnut, line, pie, radar, scatter/)
		assert.throws(() => slide.addChart([{ type: 'pie', data: SERIES }]), /Combo charts can consist of: area, bar, line \(and not: pie\)/)
		slide.addChart('BAR3D', SERIES).addChart('Bubble3d', [...SERIES, ...SERIES])
		assert.deepEqual(warnings, [])
	})
})

describe('chart options', () => {
	it('are checked, so a mistake cannot break the file', async () => {
		const warnings = collect()
		const { xml } = await chart('bar', SERIES, {
			valAxisLabelPos: 'left', valAxisOrientation: 'reverse', valAxisCrossesAt: 'zero', valAxisDisplayUnit: 'k', valAxisMaxVal: Infinity, valAxisMajorUnit: -5, dataLabelFontSize: 0,
			lineSize: -2, catAxisMajorTickMark: 'big', titleAlign: 'middle', legendPos: 'bottom', barDir: 'horizontal', showLegend: true, valGridLine: 'none', catAxisLabelRotate: 0, valAxes: 'both',
		})
		assert.match(xml, /<c:valAx>.*<c:tickLblPos val="nextTo"\/>.*<c:crosses val="autoZero"\/>/)
		assert.match(xml, /<c:legendPos val="r"\/>/)
		assert.match(xml, /<c:barDir val="col"\/>/)
		// Horizontal labels are not the same as labels which are turned automatically
		assert.match(xml, /<c:catAx>.*<c:txPr><a:bodyPr rot="0" vert="horz"\/>/)
		assert.doesNotMatch(xml, /Infinity|NaN|val="-5"|dispUnits|val="zero"|val="left"/)
		assert.deepEqual(warnings.map((message) => /`([\w.]+)`/.exec(message)[1]).sort(), [
			'barDir', 'catAxisMajorTickMark', 'dataLabelFontSize', 'legendPos', 'lineSize', 'titleAlign', 'valAxes', 'valAxisCrossesAt', 'valAxisDisplayUnit', 'valAxisLabelPos',
			'valAxisMajorUnit', 'valAxisMaxVal', 'valAxisOrientation', 'valGridLine',
		])
		assert.ok(warnings.includes('Unknown `valAxisLabelPos`: "left". It is ignored (options: none, low, high, nextTo)'))
		assert.ok(warnings.includes('`valAxisMajorUnit` should be 0 or more: using 0 instead of -5'))
	})

	it('ignore an axis which would start after its end', async () => {
		const warnings = collect()
		const { xml } = await chart('bar', SERIES, { valAxisMinVal: 10, valAxisMaxVal: 5 })
		assert.doesNotMatch(xml, /<c:(max|min) /)
		assert.deepEqual(warnings, ['`valAxisMinVal` (10) should be less than `valAxisMaxVal` (5). Both are ignored'])
		const log = await chart('bar', SERIES, { valAxisLogScaleBase: 10, valAxisMinVal: 0, valAxisMaxVal: 1000 })
		assert.match(log.xml, /<c:scaling><c:logBase val="10"\/><c:orientation val="minMax"\/><c:max val="1000"\/><\/c:scaling>/)
	})

	it('show a title, axis titles and legend when these are given', async () => {
		const shown = await chart('bar', SERIES, { title: 'Revenue', valAxisTitle: 'USD', catAxisTitle: 'Quarter', legendPos: 'b' })
		assert.deepEqual(matches(shown.xml, /<a:t>([^<]+)</g), ['Revenue', 'Quarter', 'USD'])
		assert.match(shown.xml, /<c:autoTitleDeleted val="0"\/>.*<c:legend><c:legendPos val="b"\/>/)
		const hidden = await chart('bar', SERIES, { title: 'Revenue', showTitle: false, valAxisTitle: 'USD', showValAxisTitle: false, legendPos: 'b', showLegend: false })
		assert.deepEqual(matches(hidden.xml, /<a:t>([^<]+)</g), [])
		assert.match(hidden.xml, /<c:autoTitleDeleted val="1"\/>/)
		assert.doesNotMatch(hidden.xml, /<c:legend>/)
		const plain = await chart('bar', SERIES)
		assert.doesNotMatch(plain.xml, /<c:title>|<c:legend>/)
	})

	it('have defaults which suit the type of chart', async () => {
		const percent = await chart('bar', [...SERIES, ...SERIES], { barGrouping: 'percentStacked' })
		assert.match(axis(percent.xml, 'valAx'), /<c:numFmt formatCode="0%" sourceLinked="0"\/>/)
		assert.match(axis((await chart('bar', SERIES)).xml, 'valAx'), /<c:numFmt formatCode="General"/)

		const whole = await chart('bar', [{ values: [1500, 2] }], { showValue: true })
		assert.match(whole.xml, /<c:dLbls><c:numFmt formatCode="#,##0" sourceLinked="0"\/>/)
		// A thousands separator would round these
		const decimals = await chart('bar', [{ values: [1.5, 2] }], { showValue: true })
		assert.match(decimals.xml, /<c:dLbls><c:numFmt formatCode="General" sourceLinked="0"\/>/)

		assert.match((await chart('line', SERIES)).xml, /<c:dispBlanksAs val="gap"\/>/)

		// Only one of the styles of a radar chart has symbols
		assert.equal(count((await chart('radar', SERIES)).xml, /<c:symbol val="none"\/>/), 1)
		assert.equal(count((await chart('radar', SERIES, { radarStyle: 'marker' })).xml, /<c:symbol val="circle"\/>/), 1)

		// The points of a scatter chart are separate, unless a line is asked for
		const points = await chart('scatter', [{ name: 'X', values: [1, 2] }, { name: 'Y', values: [3, 4] }], { valAxisLabelFormatCode: '0.0' })
		assert.match(points.xml, /<c:ser>.*?<c:spPr><a:ln><a:noFill\/><\/a:ln><\/c:spPr><c:marker><c:symbol val="circle"\/>/)
		assert.deepEqual(matches(points.xml, /<c:valAx>.*?<c:numFmt formatCode="([^"]+)"/g), ['General', '0.0'])
		// A dashed or smooth line is a line which was asked for
		for (const options of [{ lineDash: ['dash'] }, { lineSmooth: true }, { lineSize: 1 }]) {
			const lines = await chart('scatter', [{ name: 'X', values: [1, 2] }, { name: 'Y', values: [3, 4] }], options)
			assert.match(lines.xml, /<c:ser>.*?<c:spPr><a:ln w="\d+"[^>]*><a:solidFill>/, JSON.stringify(options))
		}
		const lines = await chart('scatter', [{ name: 'X', values: [1, 2] }, { name: 'Y', values: [3, 4] }], { lineSize: 2 })
		assert.match(lines.xml, /<c:ser>.*?<c:spPr><a:ln w="25400"/)

		// Bubbles without a size are all the same
		const bubbles = await chart('bubble', [{ name: 'X', values: [1, 2] }, { name: 'Y', values: [3, null] }])
		assert.deepEqual(matches(axis(bubbles.xml, 'bubbleSize'), /<c:v>([^<]+)</g), ['1'])
	})

	it('support minor gridlines and units', async () => {
		const { xml } = await chart('bar', SERIES, { valMinorGridLine: { color: 'EEEEEE', size: 0.5 }, catMinorGridLine: { style: 'dot' }, valAxisMajorUnit: 1, valAxisMinorUnit: 0.5 })
		assert.match(axis(xml, 'valAx'), /<c:majorGridlines>.*<\/c:majorGridlines><c:minorGridlines><c:spPr><a:ln w="6350" cap="flat"><a:solidFill><a:srgbClr val="EEEEEE"\/>/)
		assert.match(axis(xml, 'valAx'), /<c:majorUnit val="1"\/><c:minorUnit val="0.5"\/>/)
		assert.match(axis(xml, 'catAx'), /<c:minorGridlines>.*<a:prstDash val="dot"\/>/)
	})

	it('only show a table of the data where PowerPoint can', async () => {
		const warnings = collect()
		assert.match((await chart('bar', SERIES, { showDataTable: true })).xml, /<c:dTable>/)
		assert.doesNotMatch((await chart('pie', SERIES, { showDataTable: true })).xml, /<c:dTable>/)
		assert.deepEqual(warnings, ['`showDataTable` is for area, bar and line charts, so it is ignored for this pie chart'])
	})

	it('are on or off, whatever was given for them', async () => {
		const warnings = collect()
		const { xml } = await chart('bar', SERIES, { showDataTable: true, showDataTableKeys: 'no', showDataTableOutline: 0, showDataTableHorzBorder: NaN, showDataTableVertBorder: 'false', shadow: { type: 'outer', rotateWithShape: 'yes' }, titleFontFace: { name: 'Arial' }, title: 'Sales', dataLabelFormatCode: 5, showValue: true })
		assert.match(xml, /<c:dTable><c:showHorzBorder val="0"\/><c:showVertBorder val="0"\/><c:showOutline val="0"\/><c:showKeys val="1"\/>/)
		assert.match(xml, /rotWithShape="1"/)
		// A name which is no text would be written as "[object Object]"
		assert.doesNotMatch(xml, /object Object/)
		assert.deepEqual(warnings, ['`titleFontFace` should be text, not {"name":"Arial"}. It is ignored', '`dataLabelFormatCode` should be text, not 5. It is ignored'])
	})

	it('leave out what there is no value for', async () => {
		const { xml } = await chart('bar', [{ name: 'a', values: [1, 2], pointColors: ['FF0000', '00FF00', '0000FF', 'FFFF00'], dataLabels: ['one', 'two', 'three'], trendline: { type: 'linear', name: '' } }], { showValue: true })
		assert.deepEqual(matches(xml, /<c:dPt><c:idx val="(\d)"\/>/g), ['0', '1'])
		assert.deepEqual(matches(xml, /<c:dLbl><c:idx val="(\d)"\/>/g), ['0', '1'])
		// PowerPoint names a line without a name after its series
		assert.match(xml, /<c:trendline><c:spPr>/)
	})
})

describe('chart colors', () => {
	it('of negative values leave the other values alone', async () => {
		const own = await chart('bar', [{ name: 'a', values: [1, -2, 3], color: '0000FF' }], { invertedColors: ['FF0000'] })
		assert.deepEqual(matches(own.xml, /<c:dPt><c:idx val="(\d)"\/>/g), ['1'])
		assert.match(own.xml, /<c:dPt><c:idx val="1"\/>.*?<a:srgbClr val="FF0000"\/>/)
		assert.match(own.xml, /<c:ser>.*?<c:spPr><a:solidFill><a:srgbClr val="0000FF"\/>/)
		// Several colors for one series are one per bar
		const varied = await chart('bar', [{ name: 'a', values: [1, -2, 3] }], { chartColors: ['111111', '222222', '333333'], invertedColors: ['FF0000'] })
		assert.deepEqual(matches(varied.xml, /<c:dPt>.*?<a:srgbClr val="(\w+)"\/>/g), ['111111', 'FF0000', '333333'])
		// A color of its own is for the whole series
		const single = await chart('bar', [{ name: 'a', values: [1, 2], color: '0000FF' }], { chartColors: ['111111', '222222'] })
		assert.doesNotMatch(single.xml, /<c:dPt>/)
	})

	it('of single values can be left to the series', async () => {
		const { xml } = await chart('line', [{ name: 'a', values: [1, 2, 3], pointColors: [null, 'FF0000'] }, { name: 'b', values: [1, 2, 3], pointColors: ['00FF00'] }], { lineDash: ['dash', 'sysDot'] })
		const series = [axis(xml, 'ser'), axis(xml, 'ser', 1)]
		assert.deepEqual(series.map((item) => matches(item, /<c:dPt><c:idx val="(\d)"\/>/g)), [['1'], ['0']])
		// The line of a series keeps its style at these points
		assert.deepEqual(series.map((item) => [...new Set(matches(item, /<c:ser>.*<c:dPt>.*?<\/c:marker><c:bubble3D val="0"\/><c:spPr><a:ln [^>]+>.*?<a:prstDash val="(\w+)"/g))]), [['dash'], ['sysDot']])
	})

	it('are also those of lines and their symbols when translucent', async () => {
		const { xml } = await chart('line', SERIES, { chartColorsOpacity: 40, chartColors: ['2F6FED'] })
		assert.match(xml, /<c:ser>.*?<c:spPr><a:ln [^>]+><a:solidFill><a:srgbClr val="2F6FED"><a:alpha val="40000"\/>/)
		assert.match(xml, /<c:marker>.*?<c:spPr><a:solidFill><a:srgbClr val="2F6FED"><a:alpha val="40000"\/>/)
	})

	it('give every slice its own label background', async () => {
		const { xml } = await chart('pie', [{ name: 'a', labels: ['x', 'y', 'z'], values: [1, 2, 3], dataLabels: [null, 'Two'] }], { dataLabelBkgrdColors: true, showPercent: true, chartColors: ['111111', '222222', '333333'] })
		assert.deepEqual(matches(xml, /<c:dLbl><c:idx val="\d"\/>.*?<c:spPr><a:solidFill><a:srgbClr val="(\w+)"\/>/g), ['111111', '222222', '333333'])
		assert.match(xml, /<c:dLbl><c:idx val="1"\/><c:tx>.*?<a:t>Two<\/a:t>.*?<\/c:tx><c:spPr>/)
		assert.match(xml, /<c:dLbl><c:idx val="0"\/><c:numFmt formatCode="0%" sourceLinked="0"\/><c:spPr>.*?<c:showPercent val="1"\/>/)
	})
})

describe('charts with several series', () => {
	it('have a ring for each one in a doughnut, and one pie', async () => {
		const warnings = collect()
		const data = [{ name: 'a', labels: ['x', 'y'], values: [1, 2] }, { name: 'b', values: [3, 4] }]
		const doughnut = await chart('doughnut', data, { holeSize: 40 })
		assert.equal(count(doughnut.xml, /<c:ser>/), 2)
		assert.deepEqual(matches(doughnut.xml, /<c:val><c:numRef><c:f>([^<]+)</g), ['Sheet1!$B$2:$B$3', 'Sheet1!$C$2:$C$3'])
		assert.deepEqual(warnings, [])
		const pie = await chart('pie', data)
		assert.equal(count(pie.xml, /<c:ser>/), 1)
		assert.deepEqual(warnings, ['A pie chart shows one series, so only "a" is used. A `doughnut` chart has a ring for each of them'])
	})

	it('give a secondary axis the options of the chart which uses it', async () => {
		const { xml } = await chart([
			{ type: 'bar', data: [{ name: 'Revenue', labels: ['Q1', 'Q2'], values: [10, 20] }], options: { valAxisTitle: 'Revenue' } },
			{ type: 'line', data: [{ name: 'Growth', labels: ['Q1', 'Q2'], values: [0.1, 0.2] }], options: { secondaryValAxis: true, valAxisTitle: 'Growth', valAxisLabelFormatCode: '0%', valAxisMaxVal: 1 } },
		], { valAxisMaxVal: 50, valAxisLabelFontSize: 9 })
		const [primary, secondary] = [axis(xml, 'valAx'), axis(xml, 'valAx', 1)]
		assert.match(primary, /<c:max val="50"\/>.*<c:axPos val="l"\/><c:majorGridlines>.*<a:t>Revenue<\/a:t>.*<c:numFmt formatCode="General"/)
		assert.match(secondary, /<c:max val="1"\/>.*<c:axPos val="r"\/><c:title>.*<a:t>Growth<\/a:t>.*<c:numFmt formatCode="0%".*<c:crosses val="max"\/>/)
		// The look of the axes is shared
		for (const item of [primary, secondary]) assert.match(item, /<a:defRPr sz="900"/)
		// Every axis is used by a chart, and crosses one which exists
		const ids = matches(xml, /<c:(?:catAx|valAx)><c:axId val="(\d+)"/g)
		assert.equal(ids.length, 4)
		for (const id of matches(xml, /<c:(?:axId|crossAx) val="(\d+)"/g)) assert.ok(ids.includes(id), id)
	})

	it('check the scale of each axis by itself', async () => {
		const warnings = collect()
		// The line has its own axis, on which 1 is the top whatever the range of the bars is
		const own = await chart([{ type: 'bar', data: SERIES }, { type: 'line', data: SERIES, options: { secondaryValAxis: true, valAxisMaxVal: 1 } }], { valAxisMinVal: 100, valAxisMaxVal: 1000, valAxisLabelFormatCode: '$0' })
		assert.match(axis(own.xml, 'valAx'), /<c:max val="1000"\/><c:min val="100"\/>.*<c:numFmt formatCode="\$0"/)
		assert.match(axis(own.xml, 'valAx', 1), /<c:scaling><c:orientation val="minMax"\/><c:max val="1"\/><\/c:scaling>.*<c:numFmt formatCode="General"/)
		assert.deepEqual(warnings, [])

		// A start which comes from one place and an end from another are checked together
		const mixed = await chart('bar', SERIES, { valAxisMinVal: 0, valAxes: [{ valAxisMaxVal: -5 }] })
		assert.match(axis(mixed.xml, 'valAx'), /<c:scaling><c:orientation val="minMax"\/><\/c:scaling>/)
		assert.deepEqual(warnings, ['`valAxisMinVal` (0) should be less than `valAxisMaxVal` (-5). Both are ignored'])
	})

	it('show a second category axis when it has options of its own', async () => {
		const parts = [{ type: 'bar', data: SERIES }, { type: 'line', data: SERIES, options: { secondaryValAxis: true, secondaryCatAxis: true } }]
		assert.match(axis((await chart(parts)).xml, 'catAx', 1), /<c:delete val="1"\/>/)
		const shown = await chart(parts, { catAxes: [{}, { catAxisTitle: 'Second', showCatAxisTitle: true }] })
		assert.match(axis(shown.xml, 'catAx', 1), /<c:delete val="0"\/>.*<a:t>Second<\/a:t>/)
		assert.match(axis(shown.xml, 'catAx'), /<c:delete val="0"\/>/)
	})

	it('check the position of labels for each part of a combo chart', async () => {
		const warnings = collect()
		const { xml } = await chart([{ type: 'bar', data: SERIES }, { type: 'line', data: SERIES }], { showValue: true, dataLabelPosition: 'outEnd' })
		assert.match(/<c:barChart>.*<\/c:barChart>/.exec(xml)[0], /<c:dLblPos val="outEnd"\/>/)
		assert.doesNotMatch(/<c:lineChart>.*<\/c:lineChart>/.exec(xml)[0], /<c:dLblPos/)
		assert.deepEqual(warnings, ['`dataLabelPosition` "outEnd" is not available for line charts, so it is ignored (options: b, ctr, l, r, t)'])
	})

	it('keep the scale of the chart away from a secondary axis', async () => {
		const { xml } = await chart([
			{ type: 'bar', data: SERIES },
			{ type: 'line', data: SERIES, options: { secondaryValAxis: true } },
		], { valAxisMaxVal: 50, valAxisMinVal: 0, valAxisMajorUnit: 10, valAxisTitle: 'Revenue', valAxes: [{}, { valAxisMaxVal: 5, valGridLine: undefined }] })
		assert.match(axis(xml, 'valAx'), /<c:max val="50"\/><c:min val="0"\/>.*<a:t>Revenue<\/a:t>.*<c:majorUnit val="10"\/>/)
		assert.match(axis(xml, 'valAx', 1), /<c:scaling><c:orientation val="minMax"\/><c:max val="5"\/><\/c:scaling>/)
		assert.doesNotMatch(axis(xml, 'valAx', 1), /<c:title>|<c:majorUnit|<c:majorGridlines>/)
	})

	it('use the primary axes when a secondary one would be the only one', async () => {
		const warnings = collect()
		const single = await chart('bar', SERIES, { secondaryValAxis: true })
		const all = await chart([{ type: 'bar', data: SERIES, options: { secondaryValAxis: true } }, { type: 'line', data: SERIES, options: { secondaryValAxis: true } }])
		for (const { xml } of [single, all]) assert.deepEqual(matches(xml, /<c:(?:catAx|valAx)><c:axId val="(\d+)"/g), ['111111101', '111111102'])
		assert.equal(warnings.length, 2)
		assert.match(warnings[0], /^`secondaryValAxis` and `secondaryCatAxis` are for the parts of a combo chart, so they are ignored/)
		assert.match(warnings[1], /^Every part of the combo chart uses a secondary axis/)
	})
})

describe('chart files', () => {
	it('are the same every time', async () => {
		const build = () => chart('scatter', [{ name: 'X', values: [1, 2] }, { name: 'Y', values: [3, 4], labels: ['a', 'b'] }], { showLabel: true, dataLabelFormatScatter: 'customXY' })
		const [first, second] = [await build(), await build()]
		assert.equal(first.xml, second.xml)
		const ids = matches(first.xml, /<a:fld id="\{([^}]+)\}"/g)
		assert.equal(ids.length, 4)
		assert.equal(new Set(ids).size, 4)
		for (const id of ids) assert.match(id, /^[0-9A-F]{8}-[0-9A-F]{4}-4[0-9A-F]{3}-[89AB][0-9A-F]{3}-[0-9A-F]{12}$/)
	})

	it('tell which chart a warning is about, also when exporting', async () => {
		const warnings = []
		PPTForge.onWarning = (message) => warnings.push(message)
		const pptx = new PPTForge()
		pptx.addSlide()
		pptx.addSlide().addChart('bar', SERIES, { objectName: 'Sales', valGridLine: { color: 'nope' }, catGridLine: { color: 'nope' } })
		await exportDeck(pptx)
		assert.deepEqual(warnings, ['Slide 2, "Sales": Invalid color: "nope". Using "000000" (use 6-digit hex like \'FF3399\', or `pptx.SchemeColor`)'])
	})
})

describe('values which cannot be shown', () => {
	it('are reported for a scatter series which is longer than the X values', async () => {
		const warnings = collect()
		const { xml } = await chart('scatter', [{ name: 'X', values: [1, 2] }, { name: 'Y', values: [5, 6, 7, 8] }])
		assert.match(xml, /<c:yVal>.*?<c:ptCount val="2"\/>/)
		assert.deepEqual(warnings, ['Series "Y" has 4 values, but the first series, which has the X values, has 2. Only the first 2 are shown'])
	})

	it('leave a table cell empty, with one warning', async () => {
		const warnings = []
		PPTForge.onWarning = (message) => warnings.push(message)
		const pptx = new PPTForge()
		pptx.addSlide().addTable([[1, 0 / 0, Infinity]], { x: 1, y: 1, w: 6 })
		const deck = await exportDeck(pptx)
		assert.doesNotMatch(deck.read('ppt/slides/slide1.xml'), /NaN|Infinity/)
		assert.equal(warnings.length, 1)
		assert.match(warnings[0], /not a number/)
	})
})

describe('text and sizes which were lost', () => {
	it('keeps the line break of text copied from Word or PowerPoint', async () => {
		const pptx = new PPTForge()
		pptx.addSlide().addText('line1\u000Bline2\nnext', { x: 1, y: 1, w: 3, h: 1 })
		const xml = (await exportDeck(pptx)).read('ppt/slides/slide1.xml')
		assert.match(xml, /<a:t>line1<\/a:t><\/a:r><a:br>.*?<\/a:br><a:r>.*?<a:t>line2<\/a:t>/)
		assert.equal(count(xml, '<a:p>'), 2)
	})

	it('uses the new size of a layout which is defined again while it is in use', async () => {
		const pptx = new PPTForge()
		pptx.defineLayout({ name: 'A', width: 10, height: 5 })
		pptx.layout = 'A'
		pptx.defineLayout({ name: 'A', width: 8, height: 6 })
		pptx.addSlide()
		assert.deepEqual(pptx.presLayout, { name: 'A', width: 8, height: 6 })
		assert.match((await exportDeck(pptx)).read('ppt/presentation.xml'), /<p:sldSz cx="7315200" cy="5486400"/)
	})
})
