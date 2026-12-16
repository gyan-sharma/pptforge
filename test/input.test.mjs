import assert from 'node:assert/strict'
import { afterEach, describe, it } from 'node:test'
import { collectWarnings, PNG, PPTForge, exportDeck } from './helpers.mjs'

/** Collect warnings instead of writing them to the console */
function collect () {
	const warnings = []
	PPTForge.onWarning = (message) => warnings.push(message)
	return warnings
}

afterEach(() => { PPTForge.onWarning = null })

describe('warnings', () => {
	it('go to `onWarning`, and say where the problem is', async () => {
		const warnings = collect()
		const pptx = new PPTForge()
		pptx.addSlide()
		pptx.addSlide().addText('a', { color: 'nope', objectName: 'Heading' })
		await exportDeck(pptx)
		assert.deepEqual(warnings, ['Slide 2, "Heading": Invalid color: "nope". Using "000000" (use 6-digit hex like \'FF3399\', or `pptx.SchemeColor`)'])
	})

	it('go to the console by default', (t) => {
		const warn = t.mock.method(console, 'warn', () => {})
		new PPTForge().addSlide().addText('a', { fontsize: 12 })
		assert.equal(warn.mock.callCount(), 1)
		assert.equal(PPTForge.onWarning, null)
		assert.throws(() => { PPTForge.onWarning = 'loud' }, /`onWarning` should be a function/)
	})

	it('are given once for a mistake which is repeated', async () => {
		const warnings = collect()
		const pptx = new PPTForge()
		const cell = { text: 'a', options: { colr: 'FF0000', color: 'nope' } }
		pptx.addSlide().addTable(Array.from({ length: 20 }, () => [cell, cell]))
		await exportDeck(pptx)
		assert.equal(warnings.length, 2)
		assert.match(warnings[0], /^Slide 1: addTable\(\) cell `options`: unknown option `colr`\. Did you mean `color`\?$/)
		assert.match(warnings[1], /^Slide 1, "Table 1": Invalid color: "nope"/)
	})

	it('of one presentation go to its own handler, when it has one', async () => {
		const all = collect()
		const own = []
		const [first, second] = [new PPTForge(), new PPTForge()]
		first.onWarning = (message) => own.push(message)
		first.addSlide({ masterName: 'NOPE' }).addText('a', { fontsize: 12 }).addText('b', { color: 'nope' })
		first.defineSlideMaster({ title: 'M', colour: 'FF0000' })
		first.addSection({ title: 'Start', colour: 'FF0000' })
		second.addSlide().addText('a', { color: 'nope' })
		await Promise.all([first.write({ compresion: true }), second.write()])
		assert.deepEqual(own.map((message) => message.split(/: | \(/)[0]), ['addSlide()', 'Slide 1', 'Slide master "M"', 'addSection()', 'write()', 'Slide 1, "Text 2"'])
		assert.deepEqual(all.map((message) => message.split(': ')[0]), ['Slide 1, "Text 1"'])
		assert.throws(() => { first.onWarning = 'loud' }, /`onWarning` should be a function/)
		first.onWarning = null
		first.addSlide().addText('a', { fontsize: 12 })
		assert.equal(all.length, 2)
	})

	it('of a file go to the handler which was set when the file was asked for', async () => {
		const deck = (name) => {
			const pptx = new PPTForge()
			pptx.addSlide().addImage({ data: PNG, hyperlink: { url: `file:///home/${name}/notes.txt` } })
			return pptx
		}
		const [alice, bob] = [collect(), []]
		const first = deck('alice').write()
		// Someone else starts on a presentation while the files of the first one are loaded
		PPTForge.onWarning = (message) => bob.push(message)
		await Promise.all([first, deck('bob').write()])
		assert.deepEqual([alice.length, bob.length], [1, 1])
		assert.match(alice[0], /alice/)
		assert.match(bob[0], /bob/)
	})

	it('are one line each, and name the first of many', () => {
		const warnings = collect()
		const pptx = new PPTForge()
		// A name which tries to look like a line of its own in a log
		pptx.addSlide({ masterName: 'Main\n2026-01-01 ERROR all is lost\u001b[31m' })
		for (let idx = 1; idx <= 30; idx++) pptx.defineSlideMaster({ title: `Master ${idx}` })
		pptx.addSlide({ masterName: 'Master' })
		assert.deepEqual(warnings, [
			'addSlide(): there is no slide master with title "Main 2026-01-01 ERROR all is lost [31m" (use `defineSlideMaster()` to add one). Using the default one',
			`addSlide(): there is no slide master with title "Master" (available: ${Array.from({ length: 10 }, (_, idx) => `Master ${idx + 1}`).join(', ')} and 20 more). Using the default one`,
		])
	})

	it('can stop the work, for those who prefer errors', () => {
		PPTForge.onWarning = (message) => { throw new Error(message) }
		const slide = new PPTForge().addSlide()
		assert.throws(() => slide.addText('a', { fontsize: 12 }), { message: 'Slide 1: addText(): unknown option `fontsize`. Did you mean `fontSize`?' })
		// The slide is as it was, and still works
		PPTForge.onWarning = null
		assert.equal(slide.addText('a', { fontSize: 12 }), slide)
	})
})

describe('unknown options', () => {
	it('are reported with the name which was probably meant', () => {
		const warnings = collect()
		const pptx = new PPTForge()
		const slide = pptx.addSlide({ master: 'MAIN' })
		slide.addText('a', { fontsize: 12, colour: 'FF0000', frobnicate: true })
		slide.addText([{ text: 'a', bold: true }])
		slide.addShape('rect', { line: { colour: 'FF0000' }, shadow: { blurr: 3 } })
		slide.addImage({ data: PNG, sizing: { type: 'cover', width: 2 } })
		slide.addChart('bar', [{ name: 'a', values: [1], colour: 'FF0000' }], { showLegnd: true })
		slide.addChart([{ type: 'bar', data: [{ values: [1] }], opts: {} }])
		pptx.defineSlideMaster({ title: 'MAIN', backgroundColor: 'FFFFFF' })
		assert.deepEqual(warnings.map((message) => message.replace(/^Slide 1(, "[^"]+")?: /, '')), [
			'addSlide(): unknown option `master`. Did you mean `masterName`?',
			'addText(): unknown option `fontsize`. Did you mean `fontSize`?',
			'addText(): unknown option `colour`. Did you mean `color`?',
			'addText(): unknown option `frobnicate`, which is ignored',
			'addText(): unknown option `bold`. Put it in `options`: { text: …, options: { bold: true } }',
			'addShape() `line`: unknown option `colour`. Did you mean `color`?',
			'addShape() `shadow`: unknown option `blurr`. Did you mean `blur`?',
			'addImage() `sizing`: unknown option `width`. Did you mean `w`?',
			'addChart(): unknown option `showLegnd`. Did you mean `showLegend`?',
			'addChart() series: unknown option `colour`. Did you mean `color`?',
			'addChart() combo chart: unknown option `opts`. Did you mean `options`?',
			'Slide master "MAIN": defineSlideMaster(): unknown option `backgroundColor`. Did you mean `background`?',
		])
	})

	it('are not reported for anything the types allow', async () => {
		const warnings = collect()
		const pptx = new PPTForge()
		pptx.defineSlideMaster({ title: 'MAIN', background: { color: 'FFFFFF' }, margin: 0.5, slideNumber: { x: 9, y: 5 }, objects: [
			{ placeholder: { options: { name: 'body', type: 'body', x: 1, y: 1, w: 8, h: 3, fontSize: 14 }, text: 'Text' } },
			{ text: { text: 'Footer', options: { x: 0, y: 5, w: 5, h: 0.4, fontSize: 10 } } },
			{ rect: { x: 0, y: 0, w: '100%', h: 0.1, fill: { color: '2F6FED' } } },
		] })
		const slide = pptx.addSlide({ masterName: 'MAIN', sectionTitle: undefined, title: 'Everything' })
		slide.addText([{ text: 'a', options: { bold: true, hyperlink: { url: 'https://example.com', tooltip: 'Example' }, bullet: { type: 'number', numberStartAt: 2 } } }], {
			x: 1, y: 1, w: 3, h: 1, fill: { color: 'FFFFFF', transparency: 10 }, line: { color: '000000', width: 1, dashType: 'dash' }, shadow: { type: 'outer', blur: 3 },
			glow: { size: 4 }, outline: { color: '000000', size: 1 }, underline: { style: 'dbl', color: 'FF0000' }, tabStops: [{ position: 1, alignment: 'r' }], margin: [1, 2, 3, 4],
			textFill: { gradient: { angle: 45, stops: [{ color: 'FF0000', position: 0, transparency: 0 }, 'FFFFFF'] } }, altText: 'a', objectName: 'Box', rotate: 0, fit: 'shrink',
		})
		slide.addShape('custGeom', { x: 1, y: 1, w: 1, h: 1, points: [{ x: 0, y: 0 }, { x: 1, y: 1, curve: { type: 'quadratic', x1: 1, y1: 0 } }, { close: true }], fill: { pattern: { type: 'cross', color: '000000', background: 'FFFFFF' } } })
		slide.addImage({ data: PNG, x: 1, y: 1, w: 1, h: 1, sizing: { type: 'crop', x: 0, y: 0, w: 1, h: 1 }, transparency: 10, shape: 'ellipse', altText: 'a' })
		slide.addTable([[{ text: [{ text: 'a', options: { italic: true } }], options: { colspan: 1, border: [{ pt: 1 }, null, null, { type: 'dash', color: 'FF0000' }], margin: 0.1 } }]], {
			x: 1, y: 3, w: 4, colW: [4], rowH: 0.4, border: { type: 'solid', pt: 1, color: 'CCCCCC' }, autoPage: true, autoPageRepeatHeader: true, autoPageHeaderRows: 1, headerRow: true, rtlMode: false,
		})
		slide.addChart('line', [{ name: 'a', labels: ['x'], values: [1], pointColors: [null], dataLabels: ['a'], trendline: { type: 'linear', forward: 1, showEquation: true } }], {
			x: 5, y: 1, w: 4, h: 3, title: 'T', titlePos: { x: 0, y: 0 }, layout: { x: 0.1, y: 0.1, w: 0.8, h: 0.8 }, chartArea: { fill: { color: 'FFFFFF' }, border: { pt: 1 }, roundedCorners: false },
			plotArea: { border: { color: '000000' } }, valGridLine: { color: 'CCCCCC', size: 1, style: 'dash', cap: 'round' }, valMinorGridLine: { style: 'dot' }, catAxes: [{ catAxisTitle: 'x' }], valAxes: [{ valAxisTitle: 'y' }],
			dataBorder: { pt: 1 }, shadow: { type: 'none' }, altText: 'a',
		})
		slide.addConnector({ from: { x: 1, y: 1 }, to: 'Box', type: 'elbow', toSide: 'left', line: { endArrowType: 'triangle' }, decorative: true })
		slide.addGroup((group) => group.addShape('rect', { x: 1, y: 1, w: 1, h: 1 }), { rotate: 10, altText: 'a' })
		slide.addMedia({ type: 'online', link: 'https://example.com/embed/1', x: 1, y: 1, w: 2, h: 1, altText: 'a' })
		slide.background = { color: 'FFFFFF', transparency: 0, sizing: 'cover' }
		slide.transition = { type: 'push', direction: 'left', speed: 'fast', duration: 1, advanceOnClick: true, advanceAfter: 3 }
		slide.slideNumber = { x: 9, y: 5, w: 1, h: 0.3, fontSize: 10, color: '666666', align: 'right', margin: 0 }
		pptx.addSection({ title: 'A', order: 0 })
		pptx.defineLayout({ name: 'A4', width: 11.69, height: 8.27 })
		await exportDeck(pptx)
		await pptx.write({ outputType: 'uint8array', compression: false })
		assert.deepEqual(warnings, [])
	})
})

describe('input which cannot be used', () => {
	it('is refused with an error which tells what to do', () => {
		collect()
		const pptx = new PPTForge()
		const slide = pptx.addSlide()
		pptx.addSlide()
		assert.throws(() => slide.addText('a', { x: '100px' }), { message: 'Slide 1: addText() `x` is not a position or size: "100px". Use inches (1.5) or a percentage of the slide (\'50%\')' })
		assert.throws(() => slide.addShape('rect', { w: NaN }), /addShape\(\) `w` is not a position or size: NaN/)
		assert.throws(() => slide.addText('a', 'bold'), /addText\(\): options should be an object/)
		assert.throws(() => slide.addText({ text: { nested: true } }), /`text`/)
		assert.throws(() => slide.addShape('blob'), /Unknown shape: "blob"\. Use one of `pptx\.ShapeType`/)
		assert.throws(() => slide.addShape('elipse'), /Did you mean "ellipse"\?/)
		assert.throws(() => slide.addShape('custGeom', { x: 1, y: 1, w: 1, h: 1 }), /`points`/)
		assert.throws(() => slide.addMedia({ x: 1 }), /addMedia\(\) requires a `type`/)
		assert.throws(() => slide.addMedia({ link: 'javascript:alert(1)' }), /`link` should be the web address of a video/)
		assert.throws(() => slide.addText('a', { hyperlink: { slide: 1.5 } }), /Slide 1: `hyperlink\.slide` should be the number of a slide/)
		assert.throws(() => { pptx.layout = 'LAYOUT_16X9' }, /Unknown layout: "LAYOUT_16X9"\. Did you mean "LAYOUT_16x9"\? Available layouts: LAYOUT_4x3, /)
		assert.throws(() => pptx.tableToSlides('table'), /needs a browser\. Without one, use `slide\.addTable\(rows, \{ autoPage: true \}\)`/)
		assert.throws(() => pptx.slides[1].addChart('bar', [{ name: 'Sales', data: [1] }]), { message: /^Slide 2, "Chart 1": addChart\(\): series "Sales" requires `values`: an array of numbers\. Ex: / })
		// More than a chart can hold: a small input should not be able to ask for minutes of work
		const series = (count, length) => Array.from({ length: count }, (_, idx) => ({ name: `Series ${idx}`, values: Array.from({ length }, () => 1) }))
		assert.throws(() => slide.addChart('line', series(256, 1)), /a chart cannot have more than 255 series, and this one has 256$/)
		assert.throws(() => slide.addChart('line', series(101, 10000)), /a chart cannot have more than 1000000 values, and this one has 101 series of 10000\. Use fewer series, or fewer values and labels$/)
		assert.throws(() => slide.addChart('bar', [{ name: 'a', labels: Array.from({ length: 9 }, () => ['x']), values: [1] }]), /`labels` has 9 levels, which is more than the 8 a chart can show$/)
	})

	it('is refused when exporting, if it could not be known before', async () => {
		const build = (add) => {
			const pptx = new PPTForge()
			add(pptx.addSlide())
			return pptx.write({ outputType: 'uint8array' })
		}
		await assert.rejects(build((slide) => { slide.transition = { type: 'fades' } }), /Slide 1: Unknown transition: "fades"\. Did you mean "fade"\?/)
		await assert.rejects(build((slide) => { slide.transition = { type: 'constructor' } }), /Unknown transition: "constructor"/)
		await assert.rejects(build((slide) => slide.addTable([[{ text: 'a', options: { colspan: 2e6 } }]])), /Slide 1, "Table 1": A table cannot have more than 1000 columns/)
		await assert.rejects(build((slide) => slide.addTable([[{ text: 'a', options: { colspan: 1000 } }], ...Array.from({ length: 200 }, () => [])])), /Slide 1, "Table 1": A table cannot have more than 100000 cells, and this one has 201 rows of 1000 columns/)
		await assert.rejects(build((slide) => slide.addShape('rect', { fill: { type: 'gradient', gradient: { stops: Array.from({ length: 101 }, () => 'FF0000') } } })), /A gradient cannot have more than 100 `stops`, and this one has 101/)
		await assert.rejects(build((slide) => slide.addConnector({ from: 'Nowhere', to: { x: 1, y: 1 } })), /Slide 1.*"Nowhere"/)
		await assert.rejects(new PPTForge().write({ outputType: 'pdf' }), /Unknown `outputType`: "pdf" \(options: arraybuffer, base64, /)
	})

	it('is ignored with a warning, where it has no meaning', async () => {
		const warnings = collect()
		const pptx = new PPTForge()
		pptx.addSlide().addShape('rect', { svgPath: 'M0 0L1 1' }).addShape('custGeom', { svgPath: 'M0 0L1 1', points: [{ x: 0, y: 0 }] })
		await exportDeck(pptx)
		assert.deepEqual(warnings, ['Slide 1: `points` is ignored, as there is a `svgPath`', 'Slide 1, "Shape 1": `svgPath` has no effect on the shape `rect`. Use it with `custGeom`'])
	})

	it('is corrected with a warning, where that is safe', async () => {
		const warnings = collect()
		const pptx = new PPTForge()
		pptx.addSlide().addText('a', { fontSize: 'big', align: 'centre', valign: 'center', bold: 'false', charSpacing: 'wide', rotate: 'left', lineSpacing: -5, objectName: 'T' })
		const deck = await exportDeck(pptx)
		assert.match(deck.slide(), /anchor="ctr"/)
		assert.match(deck.slide(), /algn="ctr"/)
		assert.doesNotMatch(deck.slide(), / b="1"/)
		assert.doesNotMatch(deck.slide(), /NaN|undefined|Infinity/)
		assert.deepEqual(warnings.map((message) => /`(\w+)`/.exec(message)[1]).sort(), ['charSpacing', 'fontSize', 'lineSpacing', 'rotate'])
	})

	it('never ends up as an invalid number in the file', async () => {
		collect()
		const pptx = new PPTForge()
		const slide = pptx.addSlide()
		const bad = [NaN, Infinity, -Infinity, '1e999', {}, [], 'x']
		for (const value of bad) {
			slide.addText('a', { x: 1, y: 1, w: 1, h: 1, fontSize: value, charSpacing: value, lineSpacing: value, lineSpacingMultiple: value, paraSpaceAfter: value, indentLevel: value, rotate: value, transparency: value, baseline: value, columns: value, margin: value })
			slide.addShape('roundRect', { x: 1, y: 1, w: 1, h: 1, rectRadius: value, rotate: value, line: { width: value }, shadow: { blur: value, offset: value, angle: value, opacity: value }, fill: { color: 'FF0000', transparency: value } })
			slide.addImage({ data: PNG, x: 1, y: 1, w: 1, h: 1, rotate: value, transparency: value, rectRadius: value })
			slide.addTable([['a']], { x: 1, y: 1, w: 2, rowH: value, fontSize: value, border: { pt: value }, margin: value })
			slide.addChart('bar', [{ values: [1] }], { x: 1, y: 1, w: 2, h: 2, valAxisMaxVal: value, valAxisMajorUnit: value, barGapWidthPct: value, holeSize: value, lineSize: value, titleFontSize: value, catAxisLabelRotate: value, v3DRotX: value, title: 'T', showValue: true, dataLabelFontSize: value })
		}
		const deck = await exportDeck(pptx)
		for (const name of deck.names.filter((item) => /^ppt\/(slides|charts)\/[^/]+\.xml$/.test(item))) assert.doesNotMatch(deck.read(name), /NaN|undefined|Infinity|\[object/, name)
	})
})

describe('errors', () => {
	it('repeat what was typed as it was typed', () => {
		const slide = new PPTForge().addSlide()
		// These have a meaning of their own when text is replaced
		const typed = '$\'$&$`$1'
		assert.throws(() => slide.addText('a', { x: typed }), (error) => {
			assert.ok(error.message.startsWith('Slide 1: addText() `x` is not a position or size: "$\'$&$`$1".'), error.message)
			assert.equal(error.stack.split('\n')[0], `Error: ${error.message}`)
			return true
		})
		assert.throws(() => slide.addImage({ data: 'nonsense' }), { message: 'Slide 1: addImage() `data` should be a data URL. Ex: \'data:image/png;base64,iVBORw0KGgo[...]\'' })
	})

	it('of others are passed on, also when they cannot be changed', () => {
		const mine = Object.freeze(new Error('Mine'))
		assert.throws(() => new PPTForge().addSlide().addGroup(() => { throw mine }), (error) => error === mine)
	})
})

describe('shorter ways to say the same', () => {
	it('are accepted for the most common calls', async () => {
		const warnings = collect()
		const pptx = new PPTForge()
		pptx.defineSlideMaster({ title: 'MAIN', background: 'F4F6FB' })
		pptx.addSection('Intro')
		const slide = pptx.addSlide('MAIN')
		slide.background = '112233'
		slide.transition = 'fade'
		slide.addText({ text: 'One piece', options: { bold: true } }, { x: 1, y: 1, hyperlink: 'https://example.com' })
		slide.addShape('Rectangle', { x: 1, y: 1, w: 1, h: 1, line: 'FF0000' })
		slide.addShape('ROUNDRECT', { x: 1, y: 1, w: 1, h: 1 }).addShape('circle', { x: 1, y: 1, w: 1, h: 1 })
		slide.addChart('column', [{ values: [1] }]).addChart('DONUT', [{ values: [1] }])
		const deck = await exportDeck(pptx)
		assert.match(deck.slide(), /<p:bg><p:bgPr><a:solidFill><a:srgbClr val="112233"\/>/)
		assert.match(deck.slide(), /<p:fade\/>/)
		assert.match(deck.slide(), /<a:rPr[^>]* b="1"[^>]*>.*<a:hlinkClick r:id="rId\d+"\/>.*One piece/)
		assert.deepEqual(deck.slide().match(/prst="(rect|roundRect|ellipse)"/g).slice(-3), ['prst="rect"', 'prst="roundRect"', 'prst="ellipse"'])
		assert.match(deck.slide(), /<a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"\/>/)
		assert.match(deck.read('ppt/charts/chart1.xml'), /<c:barChart>/)
		assert.match(deck.read('ppt/charts/chart2.xml'), /<c:doughnutChart>/)
		assert.match(deck.read('ppt/presentation.xml'), /<p14:section name="Intro"/)
		assert.ok(Buffer.isBuffer(await pptx.write('nodebuffer')))
		assert.deepEqual(warnings, [])
	})
})

describe('links', () => {
	const rels = async (pptx) => (await exportDeck(pptx)).read('ppt/slides/_rels/slide1.xml.rels')

	it('only lead to web pages, e-mail and phone numbers by default', async () => {
		const warnings = collect()
		const pptx = new PPTForge()
		const slide = pptx.addSlide()
		for (const url of ['javascript:alert(1)', ' JavaScript:alert(1)', 'java\tscript:alert(1)', 'file:///etc/passwd', '\\\\server\\share\\file.exe', 'docs/report.pdf', 'C:\\Windows\\cmd.exe', 'ms-word:ofe|u|https://example.com/a.docx']) {
			slide.addText('a', { hyperlink: { url } })
		}
		slide.addImage({ data: PNG, hyperlink: { url: 'vbscript:x' } }).addShape('rect', { hyperlink: { url: 'data:text/html,x' } })
		assert.doesNotMatch(await rels(pptx), /hyperlink/)
		assert.equal(warnings.length, 10)
		assert.match(warnings[0], /^Slide 1, "Text 1": The link to "javascript:alert\(1\)" was left out, as only these kinds of links are allowed: http, https, mailto, tel\. Add 'javascript' to `pptx\.linkSchemes` to allow it$/)
		assert.match(warnings[5], /add 'file' to `pptx\.linkSchemes` to allow links to files$/)
	})

	it('are written as they were checked', async () => {
		const warnings = collect()
		const pptx = new PPTForge()
		// Apps skip tabs, line-breaks and spaces when they look for the kind of link
		pptx.addSlide().addText('a', { hyperlink: { url: 'ht\ttps://example.com/a b' } }).addText('b', { hyperlink: { url: ' h t t p s : //example.org\n' } }).addText('c', { hyperlink: { url: 'java\nscript:alert(1)' } })
		assert.deepEqual([...(await rels(pptx)).matchAll(/hyperlink" Target="([^"]+)"/g)].map((match) => match[1]), ['https://example.com/a b', 'https: //example.org'])
		assert.equal(warnings.length, 1)
		assert.match(warnings[0], /^Slide 1, "Text 3": The link to "javascript:alert\(1\)" was left out/)
	})

	it('can be allowed to lead elsewhere', async () => {
		const warnings = collect()
		const pptx = new PPTForge()
		pptx.linkSchemes.push('file', 'ms-word')
		pptx.addSlide()
			.addText('a', { hyperlink: { url: 'docs/report.pdf' } })
			.addText('b', { hyperlink: { url: 'MS-WORD:ofe|u|https://example.com/a.docx' } })
			.addText('c', { hyperlink: { url: 'www.example.com/a?b=1&c=2' } })
			.addText('d', { hyperlink: { url: 'HTTPS://EXAMPLE.COM', tooltip: 'Example' } })
			.addText('e', { hyperlink: { url: 'mailto:hello@example.com' } })
			.addText('f', { hyperlink: { url: 'tel:+1-555-0100' } })
		assert.deepEqual([...(await rels(pptx)).matchAll(/hyperlink" Target="([^"]+)"/g)].map((match) => match[1]), [
			'docs/report.pdf', 'MS-WORD:ofe|u|https://example.com/a.docx', 'https://www.example.com/a?b=1&amp;c=2', 'HTTPS://EXAMPLE.COM', 'mailto:hello@example.com', 'tel:+1-555-0100',
		])
		assert.deepEqual(warnings, [])
	})
})

describe('language', () => {
	it('is the one of the presentation, unless text has its own', async () => {
		const pptx = new PPTForge()
		pptx.lang = 'de-DE'
		pptx.addSlide().addText('a').addText('b', { lang: 'fr-FR' }).addTable([['c']]).addChart('bar', [{ name: 'd', labels: ['x'], values: [1] }], { title: 'T', showValue: true })
		pptx.addSlide().addChart('bar', [{ values: [1] }], { lang: 'nl-NL', showLegend: true })
		const deck = await exportDeck(pptx)
		assert.deepEqual([...new Set(deck.slide().match(/lang="[^"]+"/g))], ['lang="de-DE"', 'lang="fr-FR"'])
		assert.deepEqual([...new Set(deck.read('ppt/charts/chart1.xml').match(/lang="[^"]+"/g))], ['lang="de-DE"'])
		assert.deepEqual([...new Set(deck.read('ppt/charts/chart2.xml').match(/lang="[^"]+"/g))], ['lang="nl-NL"'])
		assert.match(deck.read('ppt/presentation.xml'), /<a:defRPr lang="de-DE"/)
	})

	it('falls back to English when it is not a language', async (t) => {
		const warnings = collectWarnings(t)
		const lang = async (value) => {
			const pptx = new PPTForge()
			pptx.lang = value
			pptx.addSlide().addText('a')
			return /lang="([^"]*)"/.exec((await exportDeck(pptx)).slide())[1]
		}
		assert.equal(await lang('"><script>'), 'en-US')
		assert.equal(await lang(5), 'en-US')
		assert.deepEqual(warnings.splice(0), ['`pptx.lang` is not a language: "\\"><script>". Use a code such as \'fr-FR\'. Using \'en-US\'', '`pptx.lang` is not a language: 5. Use a code such as \'fr-FR\'. Using \'en-US\''])
		// What other systems write is understood
		assert.equal(await lang('fr_FR'), 'fr-FR')
		assert.equal(await lang(' pt-BR '), 'pt-BR')
		assert.equal(await lang(''), 'en-US')
		assert.equal(await lang(undefined), 'en-US')
		assert.deepEqual(warnings, [])
	})
})
