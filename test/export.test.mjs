import assert from 'node:assert/strict'
import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { createRequire } from 'node:module'
import os from 'node:os'
import path from 'node:path'
import { after, before, describe, it } from 'node:test'
import JSZip from 'jszip'
import { matches, PNG, PPTForge, SVG, exportDeck } from './helpers.mjs'

const CHART_DATA = [
	{ name: 'North', labels: ['Q1', 'Q2', 'Q3'], values: [10, 0, 30] },
	{ name: 'South', labels: ['Q1', 'Q2', 'Q3'], values: [5, 15, 25] },
]

/** Deck using every type of object */
function createFullDeck () {
	const pptx = new PPTForge()
	pptx.layout = 'LAYOUT_WIDE'
	pptx.defineSlideMaster({
		title: 'MAIN',
		background: { data: PNG },
		objects: [
			{ rect: { x: 0, y: 0, w: '100%', h: 0.5, fill: { color: '336699' } } },
			{ image: { x: 12, y: 0, w: 0.5, h: 0.5, data: PNG } },
			{ placeholder: { options: { name: 'body', type: 'body', x: 1, y: 1, w: 8, h: 4 }, text: 'Placeholder' } },
		],
		slideNumber: { x: 0.5, y: '90%' },
	})
	pptx.addSection({ title: 'Section' })

	const slide = pptx.addSlide({ masterName: 'MAIN', sectionTitle: 'Section' })
	slide.addText('Body', { placeholder: 'body' })
	slide.addMedia({ type: 'online', link: 'https://example.com/embed?v=1&t=2', x: 1, y: 1 })
	slide.addMedia({ type: 'video', data: 'data:video/mp4;base64,AAAA', x: 1, y: 1 })
	slide.addText([{ text: 'Bold', options: { bold: true, breakLine: true } }, { text: 'link', options: { hyperlink: { url: 'https://example.com/?a=1&b=2' } } }], { x: 1, y: 1, w: 4, h: 1 })
	slide.addShape(pptx.ShapeType.rect, { x: 1, y: 1, w: 1, h: 1, fill: { color: 'FF0000' }, shadow: { type: 'inner' }, hyperlink: { slide: 2 } })
	slide.addImage({ data: PNG, x: 1, y: 1, w: 1, h: 1, hyperlink: { url: 'https://example.com/?a=1&b=2' } })
	slide.addImage({ data: SVG, x: 1, y: 1, w: 1, h: 1, hyperlink: { url: 'https://example.com/svg' } })
	slide.addTable([[{ text: 'Wide', options: { colspan: 2 } }, { text: 'Tall', options: { rowspan: 2 } }], ['a', 'b']], { x: 1, y: 1, w: 6 })
	slide.addChart(pptx.ChartType.bar, CHART_DATA, { x: 1, y: 1, w: 5, h: 3, shadow: { type: 'none' } })
	slide.addNotes('Notes')

	const slide2 = pptx.addSlide({ sectionTitle: 'Section' })
	slide2.addChart(pptx.ChartType.line, CHART_DATA, { x: 1, y: 1, w: 5, h: 3, shadow: { type: 'inner' } })
	slide2.addText('Text', { x: 1, y: 1, hyperlink: { url: 'https://example.com' }, shape: pptx.ShapeType.ellipse })
	slide2.background = { data: PNG } // set last on purpose
	return pptx
}

describe('export', () => {
	let tmp
	before(async () => { tmp = await mkdtemp(path.join(os.tmpdir(), 'pptforge-')) })
	after(async () => { await rm(tmp, { recursive: true }) })

	it('creates a valid package containing every type of object', async () => {
		await exportDeck(createFullDeck())
	})

	it('creates the same file when exporting more than once', async () => {
		const pptx = createFullDeck()
		const first = await exportDeck(pptx)
		const second = await exportDeck(pptx)
		assert.deepEqual(second.names, first.names)
		first.names.filter((name) => /slides\/slide|slideLayouts|charts\/chart/.test(name) && name.endsWith('.xml')).forEach((name) => {
			assert.equal(second.read(name), first.read(name), name)
		})
	})

	it('writes to disk, with or without options', async () => {
		const cwd = process.cwd()
		process.chdir(tmp)
		try {
			const pptx = new PPTForge()
			pptx.addSlide()
			assert.equal(await pptx.writeFile(), 'Presentation.pptx')
			assert.equal(await pptx.writeFile({ fileName: 'report' }), 'report.pptx')
			assert.equal((await readFile('report.pptx')).subarray(0, 2).toString(), 'PK')
		} finally {
			process.chdir(cwd)
		}
	})

	it('compresses files, unless told otherwise', async () => {
		const pptx = createFullDeck()
		for (const outputType of ['nodebuffer', 'uint8array', 'base64', 'arraybuffer']) {
			const size = async (options) => {
				const data = await pptx.write({ outputType, ...options })
				return data.length ?? data.byteLength
			}
			const [compressed, plain] = [await size(), await size({ compression: false })]
			assert.ok(compressed < plain * 0.75, `${outputType}: ${compressed} vs ${plain}`)
		}
		await assert.rejects(pptx.write({ outputType: 'pdf' }), /Unknown `outputType`: "pdf"/)
	})

	it('streams the same content', async () => {
		const pptx = createFullDeck()
		const response = new Response(await pptx.stream())
		const data = Buffer.from(await response.arrayBuffer())
		const names = async (content) => Object.keys((await JSZip.loadAsync(content)).files)
		assert.deepEqual(await names(data), await names(await pptx.write({ outputType: 'nodebuffer' })))
	})

	it('only contains notes when there are any', async () => {
		const pptx = new PPTForge()
		const slide = pptx.addSlide()
		assert.ok(!(await exportDeck(pptx)).names.some((name) => /notes|theme2/.test(name)))
		slide.addNotes('One').addNotes('Two')
		const deck = await exportDeck(pptx)
		assert.match(deck.read('ppt/notesSlides/notesSlide1.xml'), /One.*Two/)
		assert.ok(deck.names.includes('ppt/theme/theme2.xml'))
	})

	it('supports CommonJS', () => {
		const cjs = createRequire(import.meta.url)('../dist/pptforge.cjs')
		assert.equal(typeof new cjs().addSlide, 'function')
		assert.equal(cjs.default, cjs)
	})

	it('escapes special characters everywhere', async () => {
		const text = '<&> "quotes" \'single\''
		const pptx = new PPTForge()
		Object.assign(pptx, { title: text, subject: text, author: text, company: text, theme: { headFontFace: text, bodyFontFace: text } })
		pptx.defineSlideMaster({ title: text, objects: [{ text: { text, options: { fontFace: text } } }], slideNumber: { x: 1, y: 1, fontFace: text } })
		pptx.addSection({ title: text })
		const slide = pptx.addSlide({ masterName: text, sectionTitle: text })
		const url = 'https://example.com/?a=1&b=<2>'
		slide.addText(text, { x: 1, y: 1, fontFace: text, objectName: text, hyperlink: { url, tooltip: text } })
		slide.addTable([[{ text, options: { fontFace: text } }]], { objectName: text })
		slide.addImage({ data: PNG, altText: text, objectName: text, hyperlink: { url, tooltip: text } })
		slide.addMedia({ type: 'online', link: url, objectName: text })
		slide.addNotes(text)
		const fonts = Object.fromEntries(['catAxisLabel', 'valAxisLabel', 'catAxisTitle', 'valAxisTitle', 'dataLabel', 'legend', 'title'].map((key) => [`${key}FontFace`, text]))
		const titles = { title: text, catAxisTitle: text, valAxisTitle: text, showTitle: true, showCatAxisTitle: true, showValAxisTitle: true, showLegend: true, showValue: true, altText: text }
		const formats = { dataLabelFormatCode: text, valAxisLabelFormatCode: text }
		for (const type of ['area', 'bar', 'bar3D', 'doughnut', 'line', 'pie', 'radar']) {
			slide.addChart(type, [{ name: text, labels: [text, 'b'], values: [1, 2] }], { ...fonts, ...titles, ...formats })
		}
		slide.addChart('line', [{ name: text, labels: [new Date(2026, 0, 31), new Date(2026, 1, 28)], values: [1, 2] }], { ...fonts, ...titles, ...formats, catLabelFormatCode: text })
		slide.addChart('scatter', [{ name: text, values: [1, 2] }, { name: text, values: [3, 4] }], { ...fonts, ...titles })
		slide.addChart('bubble', [{ name: text, values: [1, 2] }, { name: text, values: [3, 4], sizes: [0, 2] }], { ...fonts, ...titles })
		await exportDeck(pptx)
	})
})

describe('presentation', () => {
	it('exposes enums on the class and its instances', () => {
		for (const name of ['AlignH', 'AlignV', 'ChartType', 'OutputType', 'PlaceholderType', 'SchemeColor', 'ShapeType']) {
			assert.ok(PPTForge[name], name)
			assert.equal(new PPTForge()[name], PPTForge[name])
		}
	})

	it('rejects invalid layouts and sections', () => {
		const pptx = new PPTForge()
		assert.throws(() => { pptx.layout = 'NOPE' }, /Unknown layout: "NOPE"/)
		assert.throws(() => pptx.defineLayout({ name: 'A4' }), /1 to 56 inches/)
		assert.throws(() => pptx.defineLayout(), /defineLayout/)
		assert.throws(() => pptx.addSection({}), /title/)
		pptx.defineLayout({ name: 'A4', width: 11.69, height: 8.27 })
		pptx.layout = 'A4'
		assert.equal(pptx.layout, 'A4')
	})
})

describe('slides', () => {
	it('follow the layout, whenever it is set', async () => {
		const pptx = new PPTForge()
		pptx.addSlide().addText('Right half', { x: '50%', y: 0, w: '50%', h: '100%' })
		pptx.layout = 'LAYOUT_WIDE'
		assert.match((await exportDeck(pptx)).slide(), /<a:off x="6096000" y="0"\/><a:ext cx="6096000" cy="6858000"\/>/)
		assert.deepEqual(pptx.presLayout, { name: 'LAYOUT_WIDE', width: 12192000 / 914400, height: 7.5 })
	})

	it('are grouped by section', async (t) => {
		const warn = t.mock.method(console, 'warn', () => {})
		const pptx = new PPTForge()
		pptx.addSlide().addText('first')
		pptx.addSection({ title: 'A' })
		pptx.addSection({ title: 'B' })
		pptx.addSlide({ sectionTitle: 'B' }).addText('in B')
		pptx.addSlide({ sectionTitle: 'A' }).addText('in A')
		assert.equal(warn.mock.callCount(), 0)
		pptx.addSlide({ sectionTitle: 'C' }).addText('loose')
		assert.match(warn.mock.calls[0].arguments[0], /no section with title "C"/)

		const deck = await exportDeck(pptx)
		assert.deepEqual(matches(deck.read('ppt/presentation.xml'), /<p14:section name="([^"]+)"/g), ['Default-1', 'A', 'B', 'Default-2'])
		assert.deepEqual([1, 2, 3, 4].map((num) => matches(deck.slide(num), /<a:t>([^<]+)/g)[0]), ['first', 'in A', 'in B', 'loose'])
	})

	it('support transitions', async () => {
		const pptx = new PPTForge()
		pptx.addSlide().transition = { type: 'push', direction: 'left', speed: 'fast', advanceAfter: 2.5, advanceOnClick: false }
		assert.match((await exportDeck(pptx)).slide(), /<p:transition spd="fast" advClick="0" advTm="2500"><p:push dir="l"\/><\/p:transition>/)
	})

	it('support gradient and pattern backgrounds', async () => {
		const pptx = new PPTForge()
		pptx.addSlide().background = { gradient: { angle: 90, stops: ['FFFFFF', 'accent1'] } }
		pptx.addSlide().background = { pattern: { type: 'pct10', color: '2F6FED' } }
		const deck = await exportDeck(pptx)
		assert.match(deck.slide(1), /<p:bgPr><a:gradFill.*<a:gs pos="0"><a:srgbClr val="FFFFFF"\/><\/a:gs><a:gs pos="100000"><a:schemeClr val="accent1"\/>.*<a:lin ang="5400000"/)
		assert.match(deck.slide(2), /<p:bgPr><a:pattFill prst="pct10">/)
	})

	it('replace their background', async () => {
		const pptx = new PPTForge()
		const slide = pptx.addSlide()
		slide.background = { data: PNG }
		slide.background = { color: 'FF0000' }
		assert.deepEqual(slide.background, { color: 'FF0000' })
		const xml = (await exportDeck(pptx)).slide()
		assert.match(xml, /<p:bgPr><a:solidFill><a:srgbClr val="FF0000"/)
		assert.doesNotMatch(xml, /blip/)
	})
})

describe('theme', () => {
	it('has custom fonts and colors', async () => {
		const pptx = new PPTForge()
		pptx.theme = { headFontFace: 'Georgia', bodyFontFace: 'Arial', colors: { accent1: '#2f6fed' } }
		pptx.addSlide()
		const theme = (await exportDeck(pptx)).read('ppt/theme/theme1.xml')
		assert.match(theme, /<a:majorFont><a:latin typeface="Georgia"/)
		assert.match(theme, /<a:accent1><a:srgbClr val="2F6FED"\/>/)
	})
})

describe('slide masters', () => {
	it('pass their placeholders to slides', async () => {
		const pptx = new PPTForge()
		pptx.defineSlideMaster({
			title: 'MAIN',
			objects: [
				{ placeholder: { options: { name: 'title', type: 'title', x: 1, y: 1, w: 5, h: 1 }, text: 'Add a title' } },
				{ placeholder: { options: { name: 'body', type: 'body', x: 1, y: 2, w: 5, h: 2 }, text: '' } },
			],
		})
		pptx.addSlide({ masterName: 'MAIN' }).addText('My title', { placeholder: 'title' })
		const deck = await exportDeck(pptx)
		assert.match(deck.slide(), /<p:ph type="title"[^>]*\/>.*My title/)
		assert.match(deck.slide(), /<p:ph [^>]*type="body"/) // the empty one can still be filled in PowerPoint
		assert.match(deck.read('ppt/slideLayouts/slideLayout2.xml'), /Add a title/)
		assert.throws(() => pptx.defineSlideMaster({ title: 'MAIN' }), /already is a slide master/)
	})

	it('number their slides', async () => {
		const pptx = new PPTForge()
		pptx.defineSlideMaster({ title: 'MAIN', slideNumber: { x: 1, y: 1, color: 'FF0000' } })
		pptx.addSlide({ masterName: 'MAIN' })
		pptx.addSlide()
		const deck = await exportDeck(pptx)
		assert.match(deck.slide(1), /type="sldNum".*<a:fld [^>]*type="slidenum"/)
		assert.doesNotMatch(deck.slide(2), /sldNum/)
	})
})
