import assert from 'node:assert/strict'
import { describe, it } from 'node:test'
import { collectWarnings, count, exportDeck, matches, PNG, PPTForge, readWorkbook } from './helpers.mjs'

/** Objects whose nested values all throw when modified */
function deepFreeze (value) {
	if (value && typeof value === 'object') Object.values(value).forEach(deepFreeze)
	return Object.freeze(value)
}

describe('options', () => {
	it('are never modified, so they can be shared between objects', async () => {
		const pptx = new PPTForge()
		const text = deepFreeze({ x: 1, y: 1, underline: true, align: 'center', objectName: 'A & B', shadow: { type: 'outer', color: '#FF0000', angle: 45.4 }, hyperlink: { url: 'https://example.com' } })
		const runs = deepFreeze([{ text: 'a', options: { bold: true } }, { text: 'b\nc' }])
		const rows = deepFreeze([[{ text: 'a', options: { colspan: 2, border: { color: 'FF0000' } } }], ['b', { text: [{ text: 'c', options: { hyperlink: { slide: 1 } } }] }]])
		const table = deepFreeze({ x: 1, y: 1, w: 5, border: { color: 'CCCCCC' } })
		const chart = deepFreeze({ x: 1, y: 1, w: 4, h: 3, lineDataSymbolLineSize: 1, objectName: 'A & B', shadow: { type: 'none' } })
		const image = deepFreeze({ data: PNG, x: 1, y: 1, hyperlink: { url: 'https://example.com/image' } })
		const shape = deepFreeze({ x: 1, y: 1, w: 1, h: 1, line: { color: 'FF0000' } })
		const background = deepFreeze({ data: PNG })

		for (let idx = 0; idx < 2; idx++) {
			const slide = pptx.addSlide()
			if (idx === 1) slide.addImage({ data: PNG }) // shifts relationship ids
			slide.background = background
			slide.addText('text', text)
			slide.addText(runs, text)
			slide.addTable(rows, table)
			slide.addChart('line', [{ name: 'a', labels: ['x'], values: [1] }], chart)
			slide.addImage(image)
			slide.addShape('rect', shape)
		}

		const deck = await exportDeck(pptx)
		for (const num of [1, 2]) {
			assert.match(deck.slide(num), /name="A &amp; B"/)
			assert.doesNotMatch(deck.slide(num), /&amp;amp;/)
		}
		const charts = deck.names.filter((name) => /charts\/chart\d+\.xml$/.test(name)).map((name) => deck.read(name))
		assert.equal(charts.length, 2)
		assert.equal(charts[0], charts[1])
	})

	it('apply text margins in top, right, bottom, left order', async () => {
		const pptx = new PPTForge()
		pptx.addSlide().addText('text', { x: 1, y: 1, margin: [1, 2, 3, 4] })
		assert.match((await exportDeck(pptx)).slide(), /lIns="50800" tIns="12700" rIns="25400" bIns="38100"/)
	})
})

describe('shadows', () => {
	it('support inner and outer types, and no shadow', async () => {
		const pptx = new PPTForge()
		const slide = pptx.addSlide()
		for (const type of ['inner', 'outer', 'none']) {
			slide.addText('text', { x: 1, y: 1, shadow: { type, angle: 0, opacity: 0 } })
			slide.addImage({ data: PNG, shadow: { type } })
			slide.addChart('bar', [{ name: 'a', labels: ['x'], values: [1] }], { shadow: { type } })
		}
		const deck = await exportDeck(pptx)
		const xml = deck.names.filter((name) => /slides\/slide1|charts\/chart/.test(name) && name.endsWith('.xml')).map(deck.read).join('')
		assert.doesNotMatch(xml, /noneShdw/)
		assert.doesNotMatch(xml, /innerShdw [^>]*(sx|algn|rotWithShape)=/) // not part of the spec for inner shadows
		assert.match(xml, /dir="0"[^>]*><a:srgbClr val="000000"><a:alpha val="0"\/>/)
	})
})

describe('tables', () => {
	it('fill the slide by default, whatever the layout', async () => {
		for (const [layout, width] of [['LAYOUT_16x9', 8229600], ['LAYOUT_WIDE', 11277600]]) {
			const pptx = new PPTForge()
			pptx.layout = layout
			pptx.addSlide().addTable([['a', 'b']])
			const cols = [...(await exportDeck(pptx)).slide().matchAll(/gridCol w="(\d+)"/g)].map((match) => Number(match[1]))
			assert.deepEqual(cols, [width / 2, width / 2])
		}
	})

	it('accept empty and missing cells', async () => {
		const pptx = new PPTForge()
		pptx.addSlide().addTable([['', null, undefined, 0, { text: '' }]])
		assert.equal(count((await exportDeck(pptx)).slide(), /<a:tc>/), 5)
	})

	it('continue on new slides with repeated headers', async () => {
		const pptx = new PPTForge()
		const slide = pptx.addSlide()
		const rows = [['ID', 'Name'], ...Array.from({ length: 60 }, (_, idx) => [idx + 1, { text: `Row ${idx + 1}`, options: { hyperlink: { url: `https://example.com/${idx + 1}` } } }])]
		slide.addTable(rows, { autoPage: true, autoPageRepeatHeader: true })
		assert.ok(pptx.slides.length > 1)
		assert.equal(slide.newAutoPagedSlides.length, pptx.slides.length - 1)

		const deck = await exportDeck(pptx)
		const slides = pptx.slides.map((_, idx) => deck.slide(idx + 1))
		slides.forEach((xml) => assert.equal(count(xml, />ID</g), 1))
		assert.equal(slides.reduce((sum, xml) => sum + count(xml, /hlinkClick/g), 0), 60)
	})

	it('keep rows and merged cells in one piece', async () => {
		const pptx = new PPTForge()
		const rows = Array.from({ length: 30 }, (_, idx) => [[`${idx} ${'word '.repeat(80)}`, { text: 'two rows', options: { rowspan: 2 } }], [`${idx} b`]]).flat()
		pptx.addSlide().addTable(rows, { autoPage: true, colW: [7, 2] })
		const deck = await exportDeck(pptx)
		for (let num = 1; num <= pptx.slides.length; num++) {
			const xml = deck.slide(num)
			assert.equal(count(xml, / rowSpan="2"/), count(xml, / vMerge="1"/))
			assert.equal(count(xml, /<a:tr /) % 2, 0)
		}
	})

	it('split a row which does not fit on any slide', () => {
		const pptx = new PPTForge()
		pptx.addSlide().addTable([['word '.repeat(3000)]], { autoPage: true })
		assert.ok(pptx.slides.length > 1)
	})

	it('insert new slides right after the one with the table', async () => {
		const pptx = new PPTForge()
		const slide = pptx.addSlide()
		pptx.addSlide().addText('last')
		const rows = Array.from({ length: 60 }, (_, idx) => [idx])
		slide.addTable(rows, { autoPage: true, w: 4 }).addTable(rows, { autoPage: true, x: 5, w: 4 })
		const { slides } = pptx
		assert.equal(slides.length, slide.newAutoPagedSlides.length + 2) // both tables continue on the same slides
		assert.match((await exportDeck(pptx)).slide(slides.length), />last</)
	})

	it('keep the slide master when paging', (t) => {
		const warn = t.mock.method(console, 'warn', () => {})
		const rows = Array.from({ length: 60 }, (_, idx) => [`Row ${idx + 1}`])

		const plain = new PPTForge()
		plain.addSlide().addTable(rows, { autoPage: true })
		assert.ok(plain.slides.length > 1)

		const branded = new PPTForge()
		branded.defineSlideMaster({ title: 'BRAND', background: { color: 'F4F6FB' } })
		branded.addSlide({ masterName: 'BRAND' }).addTable(rows, { autoPage: true })
		assert.ok(branded.slides.length > 1)
		branded.slides.forEach((slide) => assert.equal(slide._slideLayout._name, 'BRAND'))

		assert.equal(warn.mock.callCount(), 0)
	})

	it('continue next to each other, also when their columns say how wide they are', () => {
		const rows = Array.from({ length: 40 }, (_, idx) => [idx, 'text'])
		for (const size of [{ w: 4 }, { colW: [2, 2] }, { colW: 2 }]) {
			const pptx = new PPTForge()
			const slide = pptx.addSlide().addTable(rows, { x: 0.5, autoPage: true, ...size })
			const count = pptx.slides.length
			assert.ok(count > 1)
			slide.addTable(rows, { x: 5.5, autoPage: true, ...size })
			assert.equal(pptx.slides.length, count, JSON.stringify(size))
		}
	})

	it('leave one line on a slide which has little room, and go on where there is more', async () => {
		const pptx = new PPTForge()
		pptx.addSlide().addTable([['word '.repeat(400), 'b'], ['c', 'd']], { autoPage: true, y: 5, w: 9 })
		assert.equal(pptx.slides.length, 3)
		const deck = await exportDeck(pptx)
		assert.ok(count(deck.slide(1), /word /) < 30)
		assert.ok(count(deck.slide(2), /word /) > 100)
	})

	it('keep rows without cells, and count rows as high as they are set', async (t) => {
		const warnings = collectWarnings(t)
		const empty = new PPTForge()
		empty.addSlide().addTable([['a', 'b'], [], ['c', 'd']], { autoPage: true, rowH: 4 })
		assert.equal(empty.slides.length, 3)
		const deck = await exportDeck(empty)
		for (const num of [1, 2, 3]) assert.deepEqual([count(deck.slide(num), /<a:tr /), count(deck.slide(num), /<a:tc>/)], [1, 2])

		const high = new PPTForge()
		high.addSlide().addTable(Array.from({ length: 6 }, (_, idx) => [idx]), { autoPage: true, rowH: 5 })
		assert.equal(high.slides.length, 6)
		assert.deepEqual(warnings, [])
	})

	it('have the columns of the whole table on every slide', async (t) => {
		const warnings = collectWarnings(t)
		const pptx = new PPTForge()
		pptx.addSlide().addTable([['a', 'b', 'c'], ...Array.from({ length: 40 }, (_, idx) => [idx, 'two cells'])], { autoPage: true, colW: [3, 2, 4] })
		assert.ok(pptx.slides.length > 1)
		const deck = await exportDeck(pptx)
		pptx.slides.forEach((_, idx) => assert.deepEqual(matches(deck.slide(idx + 1), /gridCol w="(\d+)"/g).map((emu) => emu / 914400), [3, 2, 4]))
		assert.deepEqual(warnings, [])
	})

	it('do not repeat a header which leaves no room for rows', (t) => {
		const warnings = collectWarnings(t)
		const pptx = new PPTForge()
		pptx.addSlide().addTable([['Header '.repeat(300)], ...Array.from({ length: 20 }, (_, idx) => [`Row ${idx}`])], { autoPage: true, autoPageRepeatHeader: true })
		assert.ok(pptx.slides.length < 6)
		assert.equal(warnings.length, 1)
		assert.match(warnings[0], /^Slide 1: The header of the table is about [\d.]+ inches high, and slides have [\d.]+ inches for the table, so it is not repeated\. /)
	})

	it('go on with a list on the next slide: no new bullet, and the number which follows', async () => {
		const item = (name, bullet) => ({ text: `${name} ${'word '.repeat(260)}`, options: { bullet, breakLine: true } })
		const numbers = new PPTForge()
		numbers.addSlide().addTable([[[item('One', { type: 'number' }), item('Two', { type: 'number' }), item('Three', { type: 'number' })]]], { autoPage: true, y: 4 })
		const deck = await exportDeck(numbers)
		const lists = numbers.slides.map((_, idx) => matches(deck.slide(idx + 1), /<a:(buNone\/|buAutoNum [^>]*startAt="\d+")/g).join(' '))
		assert.equal(lists[0], 'buAutoNum type="arabicPeriod" startAt="1"')
		// Every other slide starts with the rest of an item. The items which start there count on from the ones before: PowerPoint adds 1 for each item with the same start
		let started = 1
		for (const list of lists.slice(1)) {
			assert.match(list, /^buNone\//)
			const starts = matches(list, /startAt="(\d+)"/g).map(Number)
			assert.deepEqual(starts, starts.map(() => started + 1))
			started += starts.length
		}
		assert.equal(started, 3)

		// A bullet of the cell as a whole is for each of its paragraphs
		const whole = new PPTForge()
		whole.addSlide().addTable([[{ text: 'word '.repeat(700), options: { bullet: true } }]], { autoPage: true })
		assert.ok(whole.slides.length > 1)
		const parts = await exportDeck(whole)
		assert.match(parts.slide(1), /<a:buChar /)
		whole.slides.slice(1).forEach((_, idx) => assert.deepEqual(matches(parts.slide(idx + 2), /<a:(buNone|buChar)/g), ['buNone']))
	})

	it('ignore one width for all columns when it is not a width', async (t) => {
		const warnings = collectWarnings(t)
		for (const colW of [-1, 0, NaN, '50%', 1e21]) {
			const pptx = new PPTForge()
			pptx.addSlide().addTable([['a', 'b', 'c']], { colW })
			assert.deepEqual(matches((await exportDeck(pptx)).slide(), /gridCol w="(\d+)"/g), ['2743200', '2743200', '2743200'])
		}
		assert.equal(warnings.length, 5)
		assert.match(warnings[0], /^Slide 1, "Table 1": Invalid `colW`: -1\. Use the width of every column in inches, such as \[2, 1\.5, 1\.5\], or one width for all of them\. Using equal widths$/)
	})

	it('keep the margins of cells within what a file can hold', async () => {
		const pptx = new PPTForge()
		pptx.addSlide().addTable([[{ text: 'a', options: { margin: -1e9 } }, { text: 'b', options: { margin: 1e9 } }]])
		assert.deepEqual(matches((await exportDeck(pptx)).slide(), /marT="(-?\d+)"/g), ['0', '50800000'])
	})

	it('use the width of spanned columns when paging', () => {
		const rows = Array.from({ length: 12 }, () => [{ text: 'word '.repeat(60), options: { colspan: 2 } }, 'c', 'd'])
		const countSlides = (colW) => {
			const pptx = new PPTForge()
			pptx.addSlide().addTable(rows, { colW, autoPage: true })
			return pptx.slides.length
		}
		assert.ok(countSlides([1, 1, 3.5, 3.5]) > countSlides([3.5, 3.5, 1, 1]))
	})
})

describe('text', () => {
	const slideXml = async (...args) => {
		const pptx = new PPTForge()
		pptx.addSlide().addText(...args)
		return (await exportDeck(pptx)).slide()
	}

	it('starts a new paragraph for every line and bullet', async () => {
		assert.equal(count(await slideXml('a\nb\r\nc'), /<a:p>/), 3)
		assert.equal(count(await slideXml([{ text: 'a ' }, { text: 'b' }]), /<a:p>/), 1)
		assert.equal(count(await slideXml([{ text: 'a', options: { bullet: true } }, { text: 'b', options: { bullet: true } }]), /<a:buChar/), 2)
		assert.equal(count(await slideXml([{ text: 'a' }, { text: 'b', options: { softBreakBefore: true } }]), /<a:br>/), 1)
	})

	it('follows the theme, unless it has its own color', async () => {
		assert.doesNotMatch(await slideXml('text', { x: 1 }), /<a:rPr[^>]*>.*solidFill/)
		assert.match(await slideXml('text', { color: 'accent2' }), /<a:solidFill><a:schemeClr val="accent2"\/>/)
		assert.match(await slideXml('text', { color: '#f00' }), /<a:srgbClr val="FF0000"\/>/)
	})

	it('removes characters that XML does not allow', async () => {
		assert.match(await slideXml('a\u0000\u0001b\uFFFF😀'), /<a:t>ab😀</)
	})

	it('supports gradients', async () => {
		assert.match(await slideXml('text', { textFill: { gradient: { stops: ['FF0000', '0000FF'] } } }), /<a:rPr[^>]*><a:gradFill/)
	})
})

describe('shapes', () => {
	it('can be grouped', async () => {
		const pptx = new PPTForge()
		const slide = pptx.addSlide()
		slide.addGroup((group) => {
			group.addShape('rect', { x: 1, y: 1, w: 1, h: 1 })
			group.addText('b', { x: 3, y: 2, w: 1, h: 2 })
		}, { objectName: 'My group' })
		const xml = (await exportDeck(pptx)).slide()
		assert.match(xml, /<p:grpSp><p:nvGrpSpPr><p:cNvPr id="\d+" name="My group"/)
		assert.match(xml, /<a:off x="914400" y="914400"\/><a:ext cx="2743200" cy="2743200"\/><a:chOff x="914400" y="914400"\/>/)
		assert.equal(count(xml, /<p:sp>/), 2)
	})

	it('reject unknown names', () => {
		assert.throws(() => new PPTForge().addSlide().addShape('nope', {}), /nope/)
	})
})

describe('charts', () => {
	it('support every type', async (t) => {
		const warnings = collectWarnings(t)
		const pptx = new PPTForge()
		const data = [{ name: 'a', labels: ['x', 'y', 'z'], values: [1, null, -3] }, { name: 'b', labels: ['x', 'y', 'z'], values: [4, 5, 6], sizes: [1, 2, 3], color: 'FF0000' }]
		const labels = { showValue: true, showPercent: true, showLabel: true, showSerName: true, showLegend: true, showTitle: true, showCatAxisTitle: true, showValAxisTitle: true }
		for (const type of Object.values(PPTForge.ChartType)) {
			pptx.addSlide().addChart(type, data).addChart(type, data, { ...labels, barGrouping: 'stacked', barDir: 'bar', shadow: { type: 'outer' }, dataBorder: { pt: 1 } })
		}
		await exportDeck(pptx)
		// The only type which cannot show both series says so
		assert.deepEqual([...new Set(warnings.map((message) => message.replace(/^Slide \d+, "Chart \d": /, '')))], ['A pie chart shows one series, so only "a" is used. A `doughnut` chart has a ring for each of them'])
	})

	it('leave gaps for missing values', async () => {
		const pptx = new PPTForge()
		pptx.addSlide().addChart('line', [{ name: 'a', labels: ['x', 'y', 'z'], values: [1, null, 3] }])
		const deck = await exportDeck(pptx)
		assert.match(deck.read('ppt/charts/chart1.xml'), /<c:ptCount val="3"\/><c:pt idx="0"><c:v>1<\/c:v><\/c:pt><c:pt idx="2"><c:v>3</)
		assert.doesNotMatch(await readWorkbook(deck), /r="B3"/)
	})

	it('explain what is wrong with their input', () => {
		const slide = new PPTForge().addSlide()
		assert.throws(() => slide.addChart('waterfall', [{ values: [1] }]), /Unknown chart type: "waterfall"\. Use one of `pptx\.ChartType`: area, bar/)
		assert.throws(() => slide.addChart('lines', [{ values: [1] }]), /Did you mean "line"\?/)
		assert.throws(() => slide.addChart('bar', []), /at least one series/)
		assert.throws(() => slide.addChart('bar', [{ values: ['many'] }]), /Slide 1, "Chart 1": Invalid chart value: "many"\. Use numbers, or `null` for gaps/)
		assert.throws(() => slide.addChart([{ type: 'pie', data: [{ values: [1] }] }]), /Combo charts can consist of/)
	})

	it('keep zero values in the embedded workbook', async () => {
		const pptx = new PPTForge()
		pptx.addSlide().addChart('bar', [{ name: 'a', labels: ['x', 'y'], values: [0, 5] }])
		const deck = await exportDeck(pptx)
		assert.match(await readWorkbook(deck), /<c r="B2"><v>0<\/v>/)
	})

	it('leave data and options unchanged, so they can be shared', async (t) => {
		collectWarnings(t)
		const data = [{ name: 'a', labels: ['x', 'y'], values: [1, 2] }]
		const options = { x: 1, y: 1, w: 4, h: 3, plotArea: { fill: { color: 'FFFFFF' } }, valGridLine: { size: -1 }, dataBorder: { pt: 1, color: 'invalid' } }
		const before = structuredClone({ data, options })

		const pptx = new PPTForge()
		pptx.addSlide().addChart('bar', data, options).addChart([{ type: 'bar', data, options: {} }, { type: 'line', data, options: {} }], options)
		const deck = await exportDeck(pptx)

		assert.deepEqual({ data, options }, before)
		const combo = deck.read(deck.names.filter((name) => /charts\/chart\d+\.xml$/.test(name)).at(-1))
		assert.deepEqual([...combo.matchAll(/<c:order val="(\d+)"/g)].map((match) => match[1]), ['0', '1'])
	})

	it('give every series of a combo chart its own color', async () => {
		const pptx = new PPTForge()
		const series = (name, color) => ({ name, labels: ['x', 'y'], values: [1, 2], color })
		pptx.addSlide().addChart([{ type: 'bar', data: [series('a'), series('b')] }, { type: 'line', data: [series('c'), series('d', '123456')] }], { chartColors: ['AAAAAA', 'BBBBBB', 'CCCCCC'] })
		const xml = (await exportDeck(pptx)).read('ppt/charts/chart1.xml')
		assert.deepEqual([...new Set(matches(xml, /<c:ser>.*?<a:srgbClr val="(\w{6})"/g))], ['AAAAAA', 'BBBBBB', 'CCCCCC', '123456'])
	})

	it('support a line style for each series', async (t) => {
		const pptx = new PPTForge()
		const series = { labels: ['x', 'y'], values: [1, 2] }
		const warn = t.mock.method(console, 'warn', () => {})
		pptx.addSlide().addChart('line', [series, series, series], { lineDash: ['solid', 'dash', 'nope'] })
		const xml = (await exportDeck(pptx)).read('ppt/charts/chart1.xml')
		assert.deepEqual(matches(xml, /<\/c:tx><c:spPr>.*?prstDash val="(\w+)"/g), ['solid', 'dash', 'solid'])
		assert.match(warn.mock.calls[0].arguments[0], /Unknown `dashType`: "nope"/)
	})

	it('support combo charts', async () => {
		const pptx = new PPTForge()
		const data = [{ name: 'a', labels: ['x', 'y'], values: [1, 2] }]
		pptx.addSlide().addChart(
			[{ type: 'bar', data, options: {} }, { type: 'line', data, options: { secondaryValAxis: true, secondaryCatAxis: true } }],
			{ x: 1, y: 1, w: 5, h: 3, valAxes: [{}, {}], catAxes: [{}, { catAxisHidden: true }] }
		)
		await exportDeck(pptx)
	})
})
