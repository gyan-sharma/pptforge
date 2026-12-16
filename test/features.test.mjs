import assert from 'node:assert/strict'
import { describe, it } from 'node:test'
import { collectWarnings, count, exportDeck, matches, PNG, PPTForge } from './helpers.mjs'

const DIRECTIONS = { top: [0, -1], right: [1, 0], bottom: [0, 1], left: [-1, 0] }

/** Read where a connector starts and ends, and in which direction, by following its path the way PowerPoint does */
function readConnector (xml) {
	const [, rot = 0] = /<a:xfrm[^>]* rot="(\d+)"/.exec(xml) ?? []
	const [flipH, flipV] = [/flipH="1"/.test(xml), /flipV="1"/.test(xml)]
	const [x, y, w, h] = [/<a:off x="(-?\d+)"/, /<a:off x="-?\d+" y="(-?\d+)"/, /<a:ext cx="(\d+)"/, /<a:ext cx="\d+" cy="(\d+)"/].map((regex) => Number(regex.exec(xml)[1]))
	const preset = /prst="(\w+)"/.exec(xml)[1]
	const angle = (Number(rot) / 60000) * (Math.PI / 180)
	const place = ([px, py]) => {
		const [dx, dy] = [(px - w / 2) * (flipH ? -1 : 1), (py - h / 2) * (flipV ? -1 : 1)]
		return [x + w / 2 + dx * Math.cos(angle) - dy * Math.sin(angle), y + h / 2 + dx * Math.sin(angle) + dy * Math.cos(angle)]
	}
	const adjust = (Number(/fmla="val (-?\d+)"/.exec(xml)?.[1] ?? 50000) / 100000) * w
	const path = (preset.endsWith('3') ? [[0, 0], [adjust, 0], [adjust, h], [w, h]] : preset.endsWith('2') ? [[0, 0], [w, 0], [w, h]] : [[0, 0], [w, h]]).map(place)
	const direction = ([ax, ay], [bx, by]) => [bx - ax, by - ay].map((value) => (Math.abs(value) < 10 ? 0 : Math.sign(value)))
	return { start: path[0], end: path.at(-1), leaves: direction(path[0], path[1]), arrives: direction(path.at(-1), path.at(-2)) }
}

const near = (actual, expected, message) => actual.forEach((value, idx) => assert.ok(Math.abs(value - expected[idx] * 914400) <= 12700, `${message}: ${actual} instead of ${expected.map((item) => item * 914400)}`))

describe('connectors', () => {
	it('lead from one object to the other, whatever their position', async () => {
		const pptx = new PPTForge()
		const cases = []
		for (const type of ['straight', 'elbow', 'curved']) {
			for (const [x, y] of [[4, 0.2], [7, 0.2], [8, 2.2], [7, 4.5], [4.5, 4.5], [3.5, 4.5], [1, 4.5], [0.2, 2.5], [0.5, 0.5], [5.2, 0.2], [2.9, 0.2]]) {
				pptx.addSlide().addShape('rect', { x: 4, y: 2.2, w: 1.5, h: 0.75, objectName: 'a' }).addConnector({ from: 'a', to: 'b', type }).addShape('rect', { x, y, w: 1, h: 0.5, objectName: 'b' })
				cases.push({ type, x, y })
			}
		}
		const deck = await exportDeck(pptx)
		cases.forEach(({ type, x, y }, idx) => {
			const message = `${type} to ${x}, ${y}`
			const [xml] = /<p:cxnSp>.*<\/p:cxnSp>/.exec(deck.slide(idx + 1))
			const { start, end, leaves, arrives } = readConnector(xml)
			const middle = { a: [[4.75, 2.2], [4, 2.575], [4.75, 2.95], [5.5, 2.575]], b: [[x + 0.5, y], [x, y + 0.25], [x + 0.5, y + 0.5], [x + 1, y + 0.25]] }
			const [from, to] = ['st', 'end'].map((name) => Number(new RegExp(`<a:${name}Cxn id="\\d+" idx="(\\d)"`).exec(xml)[1]))
			near(start, middle.a[from], message)
			near(end, middle.b[to], message)
			if (type === 'straight') return
			const sides = ['top', 'left', 'bottom', 'right']
			assert.deepEqual(leaves, DIRECTIONS[sides[from]], `${message}: start`)
			assert.deepEqual(arrives, DIRECTIONS[sides[to]], `${message}: end`)
		})
	})

	it('go around objects when both ends are on the same side', async () => {
		for (const side of ['top', 'right', 'bottom', 'left']) {
			for (const [x, y] of [[4, 3], [1, 3], [4, 1], [1, 1], [2.5, 4], [5, 2]]) {
				const pptx = new PPTForge()
				pptx.addSlide().addShape('rect', { x: 2.5, y: 2, w: 1, h: 1, objectName: 'a' }).addShape('rect', { x, y, w: 1, h: 1, objectName: 'b' })
					.addConnector({ from: 'a', to: 'b', fromSide: side, toSide: side, type: 'elbow' })
				const { leaves, arrives } = readConnector(/<p:cxnSp>.*<\/p:cxnSp>/.exec((await exportDeck(pptx)).slide())[0])
				assert.deepEqual([leaves, arrives], [DIRECTIONS[side], DIRECTIONS[side]], `${side} to ${x}, ${y}`)
			}
		}
	})

	it('are attached to shapes, text and images, also within groups', async () => {
		const pptx = new PPTForge()
		const slide = pptx.addSlide()
		slide.addGroup((group) => group.addImage({ data: PNG, x: 1, y: 1, w: 1, h: 1, objectName: 'image' }).addText('b', { shape: 'ellipse', x: 4, y: 1, w: 1, h: 1, objectName: 'circle' }).addConnector({ from: 'image', to: 'circle' }))
		slide.addConnector({ from: 'circle', to: { x: 8, y: '50%' } })
		slide.addTable([['a']], { x: 1, y: 4, w: 2, objectName: 'table' }).addConnector({ from: 'table', to: 'image' })
		const xml = (await exportDeck(pptx)).slide()
		assert.equal(count(xml, /<p:cxnSp>/), 3)
		assert.match(xml, /<a:stCxn id="\d+" idx="3"\/><a:endCxn id="\d+" idx="2"\/>/) // circles have 8 connection sites
		assert.equal(count(xml, /<a:(st|end)Cxn/), 4) // a position and a table have none
	})

	it('find objects in a rotated group', async () => {
		const pptx = new PPTForge()
		// The center of the group is 3, 3, so `b` moves from its right to below it
		pptx.addSlide()
			.addGroup((group) => group.addShape('rect', { x: 1, y: 2.5, w: 1, h: 1, objectName: 'a' }).addShape('rect', { x: 4, y: 2.5, w: 1, h: 1, objectName: 'b' }), { rotate: 90 })
			.addConnector({ from: 'b', to: { x: 8, y: 1 }, fromSide: 'right' })
		const xml = (await exportDeck(pptx)).slide()
		assert.match(xml, /<p:grpSpPr><a:xfrm rot="5400000">/)
		near(readConnector(/<p:cxnSp>.*<\/p:cxnSp>/.exec(xml)[0]).start, [3, 5], 'right side of b, which is at the bottom')
	})

	it('leave a turned object in the direction which its side faces', async () => {
		for (const type of ['elbow', 'curved']) {
			for (const [rotate, fromSide, facing] of [[90, 'right', 'bottom'], [90, 'top', 'right'], [180, 'top', 'bottom'], [270, 'left', 'bottom'], [-90, 'bottom', 'right'], [80, 'right', 'bottom']]) {
				const pptx = new PPTForge()
				pptx.addSlide()
					.addShape('rect', { x: 2, y: 1, w: 1, h: 1, rotate, objectName: 'a' })
					.addShape('rect', { x: 5, y: 4, w: 1, h: 1, objectName: 'b' })
					.addConnector({ from: 'a', to: 'b', fromSide, toSide: 'left', type })
				const { leaves, arrives } = readConnector(/<p:cxnSp>.*<\/p:cxnSp>/.exec((await exportDeck(pptx)).slide())[0])
				assert.deepEqual([leaves, arrives], [DIRECTIONS[facing], DIRECTIONS.left], `${type} from the ${fromSide} side of a shape turned by ${rotate} degrees`)
			}
		}
	})

	it('explain what is wrong with their input', async () => {
		const pptx = new PPTForge()
		const slide = pptx.addSlide().addText('a', { objectName: 'A' })
		assert.throws(() => slide.addConnector({ from: 'A' }), /`to` should be/)
		assert.throws(() => slide.addConnector({ from: 'A', to: 'B', type: 'bent' }), /straight, elbow, curved/)
		slide.addConnector({ from: 'A', to: 'B' })
		await assert.rejects(pptx.write(), /Connector 1 refers to "B".*available: A/)
	})
})

describe('accessibility', () => {
	const check = (build) => {
		const pptx = new PPTForge()
		build(pptx)
		return pptx.checkAccessibility()
	}
	const rules = (build) => check(build).map(({ severity, rule }) => `${severity} ${rule}`)

	it('finds what people could have trouble with', (t) => {
		collectWarnings(t)
		const cover = (pptx, title) => pptx.addSlide({ title })
		assert.deepEqual(rules((pptx) => cover(pptx, 'A').addText('text')), [])
		assert.deepEqual(rules((pptx) => cover(pptx)), ['error slide-title'])
		assert.deepEqual(rules((pptx) => { cover(pptx, 'A'); cover(pptx, 'A') }), ['tip slide-title'])
		assert.deepEqual(rules((pptx) => cover(pptx, 'A').addImage({ data: PNG }).addChart('bar', [{ values: [1] }]).addShape('rect')), Array(3).fill('error alt-text'))
		assert.deepEqual(rules((pptx) => cover(pptx, 'A').addImage({ data: PNG, altText: 'IMG_1.png' })), ['error alt-text'])
		assert.deepEqual(rules((pptx) => cover(pptx, 'A').addImage({ data: PNG, altText: 'A dog' }).addShape('rect', { decorative: true })), [])
		assert.deepEqual(rules((pptx) => cover(pptx, 'A').addTable([['a', 'b']])), ['error table-header'])
		assert.deepEqual(rules((pptx) => cover(pptx, 'A').addTable([[{ text: 'a', options: { colspan: 2 } }], ['b', 'c']], { headerRow: true })), ['warning table-structure'])
		assert.deepEqual(rules((pptx) => { pptx.addSection({ title: 'Section 1' }); pptx.addSection({ title: 'A' }); pptx.addSection({ title: 'A' }) }), ['error section-name', 'tip section-name'])
	})

	it('describes groups as a whole, or by their content', () => {
		const build = (options) => (pptx) => pptx.addSlide({ title: 'A' }).addGroup((group) => group.addShape('rect').addShape('ellipse', { decorative: true }), options)
		assert.deepEqual(check(build()), [{ severity: 'error', rule: 'alt-text', object: 'Shape 1', message: 'Describe it with `altText`, or use `decorative: true` when it has no meaning', slide: 1 }])
		assert.deepEqual(check(build({ altText: 'Logo' })), [])
	})

	it('measures contrast, including theme colors and their shades', () => {
		const contrast = (options, theme = {}) => check((pptx) => { pptx.theme = theme; pptx.addSlide({ title: 'A' }).addText('text', options) }).map(({ message }) => /[\d.]+:1/.exec(message)[0])
		assert.deepEqual(contrast({ color: '777777', fill: { color: 'FFFFFF' }, fontSize: 12 }), ['4.5:1']) // 4.48, the best known near miss
		assert.deepEqual(contrast({ color: '767676', fill: { color: 'FFFFFF' }, fontSize: 12 }), [])
		assert.deepEqual(contrast({ color: '777777', fill: { color: 'FFFFFF' }, fontSize: 18 }), [])
		// Text without a size is 18 points, which counts as large
		assert.deepEqual(contrast({ color: '777777', fill: { color: 'FFFFFF' } }), [])
		assert.deepEqual(contrast({ color: 'AAAAAA', fill: { color: 'FFFFFF' } }), ['2.3:1'])
		assert.deepEqual(contrast({ color: 'bg1', fill: 'accent1' }, { colors: { accent1: 'FFFFFF' } }), ['1.0:1'])
		assert.deepEqual(contrast({ color: 'bg1', fill: 'accent1-50%' }), [])
		assert.deepEqual(contrast({ color: 'bg1', fill: 'accent1+80%' }).length, 1)
		assert.deepEqual(contrast({ color: 'FFFFFF', fill: { type: 'gradient', stops: [{ color: 'FFFFFF' }, { color: '000000' }] } }), []) // more than one color
		assert.deepEqual(contrast({ color: 'FFFFFF', fill: { color: 'FFFFFF', transparency: 50 } }), [])
	})
})

describe('titles', () => {
	it('fill the title placeholder, or are there for screen readers only', async () => {
		const pptx = new PPTForge()
		pptx.defineSlideMaster({ title: 'MAIN', objects: [{ placeholder: { options: { name: 'heading', type: 'title', x: 1, y: 1, w: 5, h: 1 } } }] })
		pptx.addSlide({ title: 'R&D' }).addText('text')
		pptx.addSlide({ masterName: 'MAIN' }).addText('text').title = 'Second'
		pptx.addSlide({ masterName: 'MAIN', title: 'Not used' }).addText('Third', { placeholder: 'heading' })
		const deck = await exportDeck(pptx)
		assert.match(deck.slide(1), /<p:ph type="title"\/>.*<a:off x="0" y="-\d+"\/>.*R&amp;D.*>text</)
		assert.match(deck.slide(2), /<p:ph type="title" idx="\d+"\/><\/p:nvPr><\/p:nvSpPr><p:spPr\/>.*Second.*>text</)
		assert.doesNotMatch(deck.slide(3), /Not used/)
		for (const num of [1, 2, 3]) assert.equal(count(deck.slide(num), /type="title"/), 1)
	})
})

describe('options of slides and objects', () => {
	it('mark objects as decorative', async () => {
		const pptx = new PPTForge()
		pptx.addSlide().addImage({ data: PNG, decorative: true, altText: 'ignored', hyperlink: { url: 'https://example.com' } }).addGroup((group) => group.addShape('rect'), { decorative: true })
		const xml = (await exportDeck(pptx)).slide()
		assert.equal(count(xml, /<a:ext uri="\{C183D7F6-B498-43B3-948B-1728B52AA6E4\}"><adec:decorative [^>]*val="1"\/>/), 2)
		assert.doesNotMatch(xml, /ignored/)
	})

	it('mark the header of tables, and only where there is one', async () => {
		const pptx = new PPTForge()
		const rows = Array.from({ length: 60 }, (_, idx) => [`Row ${idx}`])
		pptx.addSlide().addTable(rows, { autoPage: true, autoPageRepeatHeader: true })
		const repeated = pptx.slides.length
		pptx.addSlide().addTable(rows, { autoPage: true, headerRow: true, headerColumn: true })
		const deck = await exportDeck(pptx)
		const headers = pptx.slides.map((_, idx) => /firstRow="1"/.test(deck.slide(idx + 1)))
		assert.deepEqual(headers, pptx.slides.map((_, idx) => idx <= repeated))
		assert.match(deck.slide(repeated + 1), /firstCol="1"/)
	})

	it('support shades of theme colors', async (t) => {
		const pptx = new PPTForge()
		const warn = t.mock.method(console, 'warn', () => {})
		pptx.addSlide().addShape('rect', { fill: 'accent1+40%' }).addShape('rect', { fill: { color: 'tx1 - 25%', transparency: 50 } })
		const xml = (await exportDeck(pptx)).slide()
		assert.match(xml, /<a:schemeClr val="accent1"><a:lumMod val="60000"\/><a:lumOff val="40000"\/><\/a:schemeClr>/)
		assert.match(xml, /<a:schemeClr val="tx1"><a:lumMod val="75000"\/><a:alpha val="50000"\/><\/a:schemeClr>/)
		assert.equal(warn.mock.callCount(), 0)
		pptx.addSlide().addShape('rect', { fill: 'accent9+40%' })
		await exportDeck(pptx)
		assert.match(warn.mock.calls[0].arguments[0], /Invalid color: "accent9\+40%"/)
	})

	it('support morph and timed transitions, with a fallback', async () => {
		const pptx = new PPTForge()
		pptx.addSlide().transition = { type: 'morph', morphBy: 'word', duration: 2 }
		pptx.addSlide().transition = { type: 'push', direction: 'up', duration: 0.5 }
		const deck = await exportDeck(pptx)
		assert.match(deck.slide(1), /<mc:Choice Requires="p159"><p:transition spd="med" p14:dur="2000"><p159:morph option="byWord"\/><\/p:transition><\/mc:Choice><mc:Fallback><p:transition spd="med"><p:fade\/>/)
		assert.match(deck.slide(2), /<mc:Choice Requires="p14"><p:transition spd="med" p14:dur="500"><p:push dir="u"\/>.*<mc:Fallback><p:transition spd="med"><p:push dir="u"\/>/)
	})

	it('number slides from any number', async () => {
		const pptx = new PPTForge()
		pptx.firstSlideNumber = 10
		pptx.addSlide().addNotes('a').slideNumber = {}
		const deck = await exportDeck(pptx)
		assert.match(deck.read('ppt/presentation.xml'), /firstSlideNum="10"/)
		assert.match(deck.slide(), /type="slidenum"><a:rPr[^>]*\/><a:t>10</)
	})

	it('support columns, image shapes and links to other slides of a show', async () => {
		const pptx = new PPTForge()
		pptx.addSlide().addText('text', { columns: 2, columnSpacing: 10 }).addImage({ data: PNG, w: 2, h: 1, shape: 'roundRect', rectRadius: 0.25 }).addShape('rect', { hyperlink: { action: 'next' } })
		const xml = (await exportDeck(pptx)).slide()
		assert.match(xml, /numCol="2" spcCol="127000"/)
		assert.match(xml, /<p:pic>.*<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 25000"\/>/)
		assert.match(xml, /<a:hlinkClick r:id="" action="ppaction:\/\/hlinkshowjump\?jump=nextslide"\/>/)
		assert.throws(() => pptx.addSlide().addImage({ data: PNG, shape: 'nope' }), /Unknown shape/)
	})

	it('store images once, even when they come from different places', async () => {
		const pptx = new PPTForge()
		pptx.addSlide().addImage({ data: PNG }).addImage({ data: PNG.replace('data:', '') }).addImage({ data: PNG.replace('image/png', 'image/jpeg') })
		const deck = await exportDeck(pptx)
		assert.equal(deck.names.filter((name) => name.startsWith('ppt/media/')).length, 1)
	})
})

describe('chart labels and trendlines', () => {
	const chartXml = async (type, data, options) => {
		const pptx = new PPTForge()
		pptx.addSlide().addChart(type, data, options)
		return (await exportDeck(pptx)).read('ppt/charts/chart1.xml')
	}

	it('replace values by texts', async () => {
		for (const type of ['area', 'bar', 'bar3D', 'doughnut', 'line', 'pie', 'radar']) {
			const xml = await chartXml(type, [{ values: [1, 2, 3], dataLabels: [null, 'R&D', ''] }], { dataLabelColor: 'FF0000' })
			assert.deepEqual(matches(xml, /<c:dLbl><c:idx val="(\d)"/g), ['1', '2'], type)
			assert.match(xml, /<a:rPr sz="1200" b="0" i="0"><a:solidFill><a:srgbClr val="FF0000"\/><\/a:solidFill><\/a:rPr><a:t>R&amp;D</, type)
			assert.match(xml, /<c:idx val="2"\/><c:delete val="1"\/>/, type)
		}
	})

	it('have trendlines where Office allows them', async (t) => {
		const warn = t.mock.method(console, 'warn', () => {})
		const data = [{ values: [1, 2, 3], trendline: { type: 'polynomial', order: 9, color: '123456', showEquation: true } }]
		const xml = await chartXml('bar', data)
		assert.match(xml, /<c:trendlineType val="poly"\/><c:order val="6"\/>.*<c:dispEq val="1"\/><\/c:trendline><c:cat>/)
		assert.match(await chartXml('line', [{ values: [1, 2, 3], trendline: 'movingAverage' }]), /<c:trendlineType val="movingAvg"\/><c:period val="2"\/>/)
		assert.equal(warn.mock.callCount(), 0)
		assert.doesNotMatch(await chartXml('bar', data, { barGrouping: 'stacked' }), /trendline/)
		assert.doesNotMatch(await chartXml('pie', data), /trendline/)
		assert.equal(warn.mock.callCount(), 2)
	})

	it('can be stacked, and start at the axis', async () => {
		const xml = await chartXml('line', [{ values: [1, 2] }, { values: [3, 4] }], { barGrouping: 'stacked', catAxisPosition: 'onTick' })
		assert.match(xml, /<c:grouping val="stacked"\/>.*<c:crossBetween val="midCat"\/>/)
	})
})
