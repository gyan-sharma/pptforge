import assert from 'node:assert/strict'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import path from 'node:path'
import { describe, it } from 'node:test'
import { exportDeck, PNG, PPTForge } from './helpers.mjs'

const SERIES = [{ name: 'a', labels: ['x'], values: [1] }]

describe('layout check', () => {
	const check = (build, layout) => {
		const pptx = new PPTForge()
		if (layout) pptx.layout = layout
		build(pptx.addSlide(), pptx)
		return pptx.checkLayout()
	}
	const rules = (build, layout) => check(build, layout).map(({ severity, rule, object }) => `${severity} ${rule} ${object}`)

	it('tips about text which is too small to read when presented', () => {
		assert.deepEqual(rules((slide) => slide.addText('Footnote', { x: 1, y: 1, w: 3, h: 0.5, fontSize: 8, objectName: 'Note' })), ['tip small-text Note'])
		assert.deepEqual(rules((slide) => slide.addText([{ text: 'Big ' }, { text: 'tiny', options: { fontSize: 6 } }], { x: 1, y: 1, w: 3, h: 0.5, fontSize: 18 })), ['tip small-text Text 1'])
		// Sizes which were not asked for, 10 points and more, and empty text are left alone
		assert.deepEqual(rules((slide) => slide.addText('Body', { x: 1, y: 1, w: 3, h: 0.5 })), [])
		assert.deepEqual(rules((slide) => slide.addText('Small but fine', { x: 1, y: 1, w: 3, h: 0.5, fontSize: 10 })), [])
		assert.deepEqual(rules((slide) => slide.addText(' ', { x: 1, y: 1, w: 3, h: 0.5, fontSize: 6 })), [])
	})

	it('finds objects which are partly outside of the slide', () => {
		const issues = check((slide) => slide
			.addImage({ data: PNG, x: 9, y: 1, w: 3, h: 2, objectName: 'Photo' })
			.addText('Title', { x: -0.5, y: 5.2, w: 4, h: 1 })
			.addChart('bar', SERIES, { x: '60%', y: 3.2, w: '50%', h: 2 })
			.addTable([['a', 'b']], { x: 8, w: 4 }))
		assert.deepEqual(issues, [
			{ severity: 'warning', rule: 'off-slide', object: 'Photo', slide: 1, message: 'It ends 2 inches past the right side of the slide (which is 10 inches wide). Change its position (`x`, `y`) or size (`w`, `h`)' },
			{ severity: 'warning', rule: 'off-slide', object: 'Text 1', slide: 1, message: 'It starts 0.4 inches left of the slide, and ends 0.25 inches below the slide (which is 5.63 inches high). Change its position (`x`, `y`) or size (`w`, `h`)' },
			{ severity: 'warning', rule: 'off-slide', object: 'Chart 1', slide: 1, message: 'It ends 1 inch past the right side of the slide (which is 10 inches wide). Change its position (`x`, `y`) or size (`w`, `h`)' },
			{ severity: 'warning', rule: 'off-slide', object: 'Table 1', slide: 1, message: 'It ends 2 inches past the right side of the slide (which is 10 inches wide). Change its position (`x`, `y`) or size (`w`, `h`)' },
		])
		// The same positions fit a larger slide
		assert.deepEqual(rules((slide) => slide.addImage({ data: PNG, x: 9, y: 1, w: 3, h: 2 }), 'LAYOUT_WIDE'), [])
	})

	it('takes the space of turned objects into account', () => {
		// A box of 3 by 0.5 inches which is turned by 90 degrees is 0.5 wide and 3 high, around the same center
		assert.deepEqual(rules((slide) => slide.addText('Side note', { x: 8, y: 2, w: 3, h: 0.5, rotate: 90 })), [])
		assert.deepEqual(rules((slide) => slide.addText('Side note', { x: 8, y: 4, w: 3, h: 0.5, rotate: 90 })), ['warning off-slide Text 1'])
		assert.deepEqual(rules((slide) => slide.addText('Side note', { x: 8.5, y: 2, w: 3, h: 0.5, rotate: 270 })), ['warning off-slide Text 1'])
	})

	it('goes by the text of a box which does not show itself', () => {
		const labels = (options) => (slide) => ['Mercury', 'Venus', 'Earth', 'Mars'].forEach((name, idx) => slide.addText(name, { x: idx * 2, y: 2, w: 3.5, h: 0.5, align: 'center', fontSize: 14, ...options }))
		// The boxes are wider than the distance between them, while the names have plenty of space
		assert.deepEqual(rules(labels()), [])
		assert.deepEqual(rules(labels({ fill: { color: 'F4F6FB' } })), ['tip overlap Text 2', 'tip overlap Text 3', 'tip overlap Text 4'])
		assert.deepEqual(rules(labels({ line: { color: '000000' } })), ['tip overlap Text 2', 'tip overlap Text 3', 'tip overlap Text 4'])
		assert.deepEqual(rules(labels({ fill: { type: 'none' }, line: { type: 'none' } })), [])
		assert.deepEqual(rules(labels({ align: 'left' })), [])

		// A box which is as wide as the slide and starts at the margin ends past the slide, while its text does not
		assert.deepEqual(rules((slide) => slide.addText('Title', { x: 0.5, y: 0.3, w: '100%', h: 0.8 })), [])
		assert.deepEqual(rules((slide) => slide.addText('Title', { x: 0.5, y: 0.3, w: '100%', h: 0.8, align: 'right' })), ['warning off-slide Text 1'])
		assert.deepEqual(rules((slide) => slide.addText('A title which is long enough to need all of the width of the slide, and some more of it', { x: 0.5, y: 0.3, w: '100%', h: 0.8 })), ['warning off-slide Text 1'])
	})

	it('leaves decoration alone', () => {
		assert.deepEqual(rules((slide) => slide
			.addShape('ellipse', { x: 8, y: -2, w: 5, h: 5 })
			.addImage({ data: PNG, x: -1, y: -1, w: 12, h: 8, decorative: true })
			.addShape('rect', { x: 0, y: 0, w: '100%', h: '100%' })
			.addText('On top of it all', { x: 1, y: 1, w: 5, h: 1 })), [])
	})

	it('tips about shapes which are partly on top of content, and leaves cards and backgrounds alone', () => {
		assert.deepEqual(rules((slide) => slide.addText('Caption', { x: 1, y: 1, w: 3, h: 1, fill: { color: 'EEEEEE' }, objectName: 'Caption' }).addShape('rect', { x: 2.5, y: 0.5, w: 3, h: 1.5, objectName: 'Box' })), ['tip overlap Box'])
		assert.deepEqual(rules((slide) => slide.addImage({ data: PNG, x: 1, y: 1, w: 3, h: 2, altText: 'Photo' }).addShape('ellipse', { x: 3, y: 2, w: 2, h: 2, objectName: 'Badge' })), ['tip overlap Badge'])
		// A card around its text, a slight overlap, a line across, decoration, and a shape on a shape
		assert.deepEqual(rules((slide) => slide.addShape('rect', { x: 0.5, y: 0.5, w: 4, h: 2 }).addText('In the card', { x: 1, y: 1, w: 3, h: 1 })), [])
		assert.deepEqual(rules((slide) => slide.addText('Caption', { x: 1, y: 1, w: 3, h: 1, fill: { color: 'EEEEEE' } }).addShape('rect', { x: 3.9, y: 0.5, w: 3, h: 1.5 })), [])
		assert.deepEqual(rules((slide) => slide.addText('Caption', { x: 1, y: 1, w: 3, h: 1 }).addShape('line', { x: 1, y: 1.5, w: 4, h: 0 })), [])
		assert.deepEqual(rules((slide) => slide.addText('Caption', { x: 1, y: 1, w: 3, h: 1 }).addShape('rect', { x: 2.5, y: 0.5, w: 3, h: 1.5, decorative: true })), [])
		assert.deepEqual(rules((slide) => slide.addShape('rect', { x: 1, y: 1, w: 3, h: 1 }).addShape('rect', { x: 2.5, y: 0.5, w: 3, h: 1.5 })), [])
	})

	it('looks at the objects of groups, also when the group is turned', () => {
		const fill = { color: 'EEEEEE' }
		const cap = (slide) => slide.addText('Caption', { x: 1, y: 1, w: 3, h: 1, fill, objectName: 'Caption' })
		// Objects in a group are compared with each other and with what is outside of it
		assert.deepEqual(rules((slide) => slide.addGroup((group) => { cap(group); group.addShape('rect', { x: 2.5, y: 0.5, w: 3, h: 1.5, objectName: 'Box' }) }, { altText: 'Group' }), 'LAYOUT_WIDE'), ['tip overlap Box'])
		assert.deepEqual(rules((slide) => { cap(slide); slide.addGroup((group) => group.addShape('rect', { x: 2.5, y: 0.5, w: 3, h: 1.5, objectName: 'Box' }), { altText: 'Group' }) }, 'LAYOUT_WIDE'), ['tip overlap Box'])
		// A turned group is where it ends up: a bar which turns upright reaches what was beside it, and a row which turns into a column leaves the slide
		const bar = (rotate) => (slide) => slide
			.addText('Beside', { x: 5, y: 1.5, w: 2, h: 1, fill, objectName: 'Beside' })
			.addGroup((group) => group.addShape('rect', { x: 4, y: 3, w: 4, h: 0.6, objectName: 'Bar' }), { altText: 'Group', rotate })
		assert.deepEqual(rules(bar(0), 'LAYOUT_WIDE'), [])
		assert.deepEqual(rules(bar(90), 'LAYOUT_WIDE'), ['tip overlap Bar'])
		const row = (rotate) => (slide) => slide.addGroup((group) => group.addText('A', { x: 3, y: 3, w: 5, h: 0.6, fill, objectName: 'A' }).addText('B', { x: 8, y: 3, w: 5, h: 0.6, fill, objectName: 'B' }), { altText: 'Row', rotate })
		assert.deepEqual(rules(row(0), 'LAYOUT_WIDE'), [])
		assert.deepEqual(rules(row(90), 'LAYOUT_WIDE'), ['warning off-slide A', 'warning off-slide B'])
		// Groups in groups turn one after the other
		assert.deepEqual(rules((slide) => slide.addGroup((outer) => outer.addGroup((inner) => inner.addText('A', { x: 3, y: 3, w: 5, h: 0.6, fill, objectName: 'A' }).addText('B', { x: 8, y: 3, w: 5, h: 0.6, fill, objectName: 'B' }), { altText: 'Inner', rotate: 90 }), { altText: 'Outer', rotate: 90 }), 'LAYOUT_WIDE'), [])
	})

	it('turns groups in groups one after the other, around the box of their objects', () => {
		// The inner group is a row which turns upright around its own center. The outer group, with a box at the far right, turns around the center of both
		const nested = (outerAngle) => (slide) => slide.addGroup((outer) => {
			outer.addText('Far', { x: 11, y: 5.5, w: 1.5, h: 1, fill: { color: 'EEEEEE' }, objectName: 'Far' })
			outer.addGroup((inner) => inner.addText('Row', { x: 1, y: 3, w: 4, h: 0.6, fill: { color: 'EEEEEE' }, objectName: 'Row' }), { altText: 'Inner', rotate: 90 })
		}, { altText: 'Outer', rotate: outerAngle })
		assert.deepEqual(rules(nested(0), 'LAYOUT_WIDE'), [])
		// Half a turn of the outer group keeps everything on the slide, and a quarter turn throws the far box below it and the row above it
		assert.deepEqual(rules(nested(180), 'LAYOUT_WIDE'), [])
		assert.deepEqual(rules(nested(90), 'LAYOUT_WIDE'), ['warning off-slide Far', 'warning off-slide Row'])
	})

	it('follows straight lines through the content which they cross', () => {
		const fill = { color: 'EEEEEE' }
		const row = (type) => (slide) => slide
			.addText('One', { x: 0.5, y: 2, w: 2, h: 1, fill, objectName: 'One' })
			.addText('Middle', { x: 4, y: 1.8, w: 2, h: 1.4, fill, objectName: 'Middle' })
			.addText('Two', { x: 8, y: 2, w: 2, h: 1, fill, objectName: 'Two' })
			.addConnector({ from: 'One', to: 'Two', type, objectName: 'Line' })
		assert.deepEqual(rules(row('straight'), 'LAYOUT_WIDE'), ['tip overlap Line'])
		assert.match(check(row(undefined), 'LAYOUT_WIDE')[0].message, /The line goes through "Middle"/)
		// Elbow lines are followed too: between objects in a row they run straight, so they cross the middle one as well
		assert.deepEqual(rules(row('elbow'), 'LAYOUT_WIDE'), ['tip overlap Line'])
		// A line beside the object, one which joins the object, and a decorative one are fine
		assert.deepEqual(rules((slide) => slide.addText('One', { x: 0.5, y: 2, w: 2, h: 1, fill, objectName: 'One' }).addText('Two', { x: 8, y: 2, w: 2, h: 1, fill, objectName: 'Two' }).addText('Middle', { x: 4, y: 3.5, w: 2, h: 1, fill, objectName: 'Middle' }).addConnector({ from: 'One', to: 'Two' }), 'LAYOUT_WIDE'), [])
		assert.deepEqual(rules((slide) => slide.addText('One', { x: 0.5, y: 2, w: 2, h: 1, fill, objectName: 'One' }).addText('Two', { x: 4, y: 2, w: 2, h: 1, fill, objectName: 'Two' }).addConnector({ from: 'One', to: 'Two' }), 'LAYOUT_WIDE'), [])
		// Lines from a point count too, and the turn of a group moves what they cross
		assert.deepEqual(rules((slide) => slide.addText('Box', { x: 4, y: 2, w: 2, h: 1, fill, objectName: 'Box' }).addConnector({ from: { x: 1, y: 2.5 }, to: { x: 9, y: 2.5 } }), 'LAYOUT_WIDE'), ['tip overlap Connector 1'])
	})

	it('follows elbow and curved lines along the way PowerPoint draws them', () => {
		const fill = { color: 'EEEEEE' }
		// One is left of the slide's middle, Two is right and lower. An elbow line leaves One to the right, goes down halfway (x = 5) and enters Two. Blocker sits on that vertical part
		const build = (type, blockerAt) => (slide) => slide
			.addText('One', { x: 1, y: 1, w: 2, h: 1, fill, objectName: 'One' })
			.addText('Two', { x: 7, y: 4, w: 2, h: 1, fill, objectName: 'Two' })
			.addText('Blocker', { ...blockerAt, w: 1, h: 1, fill, objectName: 'Blocker' })
			.addConnector({ from: 'One', to: 'Two', type, fromSide: 'right', toSide: 'left' })
		const onTheBend = { x: 4.5, y: 2.5 }
		// The straight line from (3, 1.5) to (7, 4.5) passes close to (5, 3), and misses (4.5, 3.6) below it. The elbow comes down at x = 5, which hits both
		assert.deepEqual(rules(build('elbow', onTheBend), 'LAYOUT_WIDE'), ['tip overlap Connector 1'])
		assert.deepEqual(rules(build('elbow', { x: 0.2, y: 5.5 }), 'LAYOUT_WIDE'), [])
		// The elbow runs along y = 1.5 and then down, so an object under the first part of the line is not in the way, and one at the corner is
		assert.deepEqual(rules(build('elbow', { x: 3.3, y: 3 }), 'LAYOUT_WIDE'), [])
		assert.deepEqual(rules(build('curved', onTheBend), 'LAYOUT_WIDE'), ['tip overlap Connector 1'])
		assert.deepEqual(rules(build('curved', { x: 0.2, y: 5.5 }), 'LAYOUT_WIDE'), [])
		// A detour around two objects which are lined up goes outside of the slide at the edge
		assert.deepEqual(rules((slide) => slide.addText('A', { x: 8.6, y: 1, w: 1.4, h: 1, fill, objectName: 'A' }).addText('B', { x: 8.6, y: 4, w: 1.4, h: 1, fill, objectName: 'B' }).addConnector({ from: 'A', to: 'B', type: 'elbow', fromSide: 'right', toSide: 'right' }), 'LAYOUT_16x9'), ['tip off-slide Connector 1'])
	})

	// NOTE: Files are read through `process.getBuiltinModule`, which Node.js has from 20.16 and 22.3
	it('knows the size of an image file on disk', { skip: typeof process.getBuiltinModule !== 'function' }, async () => {
		const dir = await mkdtemp(path.join(tmpdir(), 'size-'))
		const file = path.join(dir, 'wide.png')
		await writeFile(file, Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52, 0, 0, 0x04, 0xb0, 0, 0, 0x01, 0x2c, 8, 6, 0, 0, 0, 0, 0, 0, 0]))
		// 1200 x 300 pixels is 12.5 x 3.1 inches, so on a slide which is 10 wide it leaves the slide. A missing file, and one with a size, are not judged
		assert.equal(rules((slide) => slide.addImage({ path: file, x: 3, y: 1, altText: 'Wide' }), 'LAYOUT_16x9').length, 1)
		assert.deepEqual(rules((slide) => slide.addImage({ path: file, x: 3, y: 1, w: 4, altText: 'Wide' }), 'LAYOUT_16x9'), [])
		assert.deepEqual(rules((slide) => slide.addImage({ path: path.join(dir, 'missing.png'), x: 3, y: 1, altText: 'Gone' }), 'LAYOUT_16x9'), [])
		assert.deepEqual(rules((slide) => slide.addImage({ path: 'https://example.com/wide.png', x: 3, y: 1, altText: 'Web' }), 'LAYOUT_16x9'), [])
	})

	it('tips about small text in tables and charts', () => {
		assert.deepEqual(rules((slide) => slide.addTable([[{ text: 'a', options: { fontSize: 8 } }, 'b']], { x: 1, y: 1, w: 4, headerRow: true }), 'LAYOUT_WIDE'), ['tip small-text Table 1'])
		assert.deepEqual(rules((slide) => slide.addTable([['a', 'b']], { x: 1, y: 1, w: 4, headerRow: true, fontSize: 9 }), 'LAYOUT_WIDE'), ['tip small-text Table 1'])
		assert.deepEqual(rules((slide) => slide.addTable([['a', 'b']], { x: 1, y: 1, w: 4, headerRow: true, fontSize: 12 }), 'LAYOUT_WIDE'), [])
		assert.deepEqual(rules((slide) => slide.addChart('bar', SERIES, { x: 1, y: 1, w: 4, h: 3, catAxisLabelFontSize: 8 }), 'LAYOUT_WIDE'), ['tip small-text Chart 1'])
		assert.deepEqual(rules((slide) => slide.addChart('bar', SERIES, { x: 1, y: 1, w: 4, h: 3, catAxisLabelFontSize: 12, legendFontSize: 10 }), 'LAYOUT_WIDE'), [])
	})

	it('knows the size of an image in the code, when it has none', () => {
		// 1 x 1 pixel is tiny, so it fits where it is put. A larger picture which starts near the edge does not
		assert.deepEqual(rules((slide) => slide.addImage({ data: PNG, x: 9.9, y: 5.5 }), 'LAYOUT_WIDE'), [])
		const wide = `data:image/png;base64,${Buffer.from(Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52, 0, 0, 0x04, 0xb0, 0, 0, 0x01, 0x2c, 8, 6, 0, 0, 0, 0, 0, 0, 0])).toString('base64')}`
		// 1200 x 300 pixels is 12.5 x 3.1 inches. It starts at 3 inches, so it ends 2 inches past the right side of a slide which is 10 wide; a given width is kept
		assert.deepEqual(rules((slide) => slide.addImage({ data: wide, x: 3, y: 1, altText: 'Wide' }), 'LAYOUT_16x9').length, 1)
		assert.deepEqual(rules((slide) => slide.addImage({ data: wide, x: 3, y: 1, w: 4, altText: 'Wide' }), 'LAYOUT_16x9'), [])
	})

	it('tips about lines which run off the slide, unless they are decoration', () => {
		const line = (decorative) => (slide) => slide.addText('Box', { x: 1, y: 1, w: 2, h: 1, fill: { color: 'EEEEEE' }, objectName: 'Box' }).addConnector({ from: 'Box', to: { x: 12, y: 1.5 }, decorative })
		assert.deepEqual(rules(line(false), 'LAYOUT_16x9'), ['tip off-slide Connector 1'])
		assert.deepEqual(rules(line(true), 'LAYOUT_16x9'), [])
		assert.deepEqual(rules(line(false), 'LAYOUT_WIDE'), [])
	})

	it('checks what a slide master shows, once for the master', () => {
		const pptx = new PPTForge()
		pptx.layout = 'LAYOUT_16x9'
		pptx.defineSlideMaster({ title: 'M', objects: [{ text: { text: 'Confidential', options: { x: 12, y: 5, w: 3, h: 0.4, fontSize: 12 } } }, { text: { text: 'Sample', options: { x: 1, y: 1, w: 3, h: 1, fontSize: 4 } } }] })
		pptx.addSlide({ masterName: 'M', title: 'One' })
		pptx.addSlide({ masterName: 'M', title: 'Two' })
		const issues = pptx.checkLayout()
		assert.deepEqual(issues.map(({ rule, master, slide }) => `${rule} ${master} ${slide}`).sort(), ['off-slide M undefined', 'small-text M undefined'])
		// A master which no slide uses is left alone, and slides do not repeat what belongs to the master
		const unused = new PPTForge()
		unused.defineSlideMaster({ title: 'Unused', objects: [{ text: { text: 'Far', options: { x: 50, y: 5, w: 3, h: 0.4 } } }] })
		unused.addSlide({ title: 'Plain' })
		assert.deepEqual(unused.checkLayout(), [])
	})

	it('tips about slide content which is partly on top of what the master shows', () => {
		const pptx = new PPTForge()
		pptx.layout = 'LAYOUT_WIDE'
		pptx.defineSlideMaster({ title: 'M', objects: [{ text: { text: 'Company name', options: { x: 10, y: 6.8, w: 3, h: 0.4, fontSize: 12 } } }] })
		pptx.addSlide({ masterName: 'M', title: 'Hi' }).addText('Footnote which is long', { x: 9.5, y: 6.6, w: 2, h: 0.5, fontSize: 12, objectName: 'Footnote' })
		assert.deepEqual(pptx.checkLayout().map(({ rule, object, slide }) => `${rule} ${object} ${slide}`), ['overlap Footnote 1'])
	})

	it('finds text which does not fit its box', () => {
		const long = 'This text is much too long for the small box it has been given. '.repeat(6)
		const issues = check((slide) => slide
			.addText('Short', { x: 1, y: 0.5, w: 3, h: 0.5 })
			.addText(long, { x: 1, y: 1, w: 2, h: 0.4, objectName: 'Body' })
			.addText(long, { x: 4, y: 1, w: 5, h: 4, fontSize: 12 })
			.addText(long, { x: 1, y: 3, w: 2, h: 0.4, fit: 'shrink' })
			.addText(long, { x: 1, y: 4, w: 2 }))
		assert.equal(issues.length, 1)
		assert.deepEqual({ ...issues[0], message: issues[0].message.replace(/about [\d.]+ inches/, 'about N inches') }, {
			severity: 'warning', rule: 'text-overflow', object: 'Body', slide: 1,
			message: 'Its text needs about N inches, but the box is 0.4 inches high. Make the box larger, the text shorter or `fontSize` smaller, or use `fit: \'shrink\'`',
		})
		// Lists and line breaks count
		const list = Array.from({ length: 12 }, (_, idx) => ({ text: `Item ${idx}`, options: { bullet: true, breakLine: true } }))
		assert.deepEqual(rules((slide) => slide.addText(list, { x: 1, y: 1, w: 5, h: 1.5, fontSize: 18 })), ['warning text-overflow Text 1'])
		assert.deepEqual(rules((slide) => slide.addText(list, { x: 1, y: 1, w: 5, h: 4.2, fontSize: 18 })), [])
	})

	it('finds content which is partly on top of other content', () => {
		const issues = check((slide) => slide
			.addChart('bar', SERIES, { x: 0.5, y: 1, w: 5, h: 3, objectName: 'Sales' })
			.addChart('line', SERIES, { x: 4, y: 2, w: 5, h: 3, objectName: 'Growth' })
			// A caption on a picture is fine, and so are neighbours
			.addImage({ data: PNG, x: 0.5, y: 4.2, w: 2, h: 1.2 })
			.addText('Caption', { x: 0.6, y: 4.9, w: 1.8, h: 0.4 })
			.addText('Next to it', { x: 2.5, y: 4.2, w: 1.5, h: 0.4 }))
		assert.deepEqual(issues, [{ severity: 'tip', rule: 'overlap', object: 'Growth', slide: 1, message: 'It is partly on top of "Sales" (20% of the smaller one). Move or resize one of them, unless this is intended' }])
	})

	it('knows where the objects of groups, placeholders and tables are', () => {
		assert.deepEqual(rules((slide) => slide.addGroup((group) => group.addText('Label', { x: 9.5, y: 1, w: 2, h: 0.5 }), { objectName: 'Card' })), ['warning off-slide Text 1'])
		assert.deepEqual(rules((slide, pptx) => {
			pptx.defineSlideMaster({ title: 'MAIN', objects: [{ placeholder: { options: { name: 'body', type: 'body', x: 1, y: 1, w: 8, h: 3 } } }] })
			pptx.addSlide('MAIN').addText('In its place', { placeholder: 'body' })
		}), [])
		const rows = Array.from({ length: 40 }, (_, idx) => [`Row ${idx}`, 'value'])
		const issues = check((slide) => slide.addTable(rows, { x: 0.5, y: 0.5, w: 9, fontSize: 12 }))
		assert.equal(issues.length, 1)
		assert.match(issues[0].message, /below the slide \(which is 5\.63 inches high\)\. Use `autoPage: true` to continue the table on more slides, or a smaller `fontSize`$/)
		assert.deepEqual(rules((slide) => slide.addTable(rows, { x: 0.5, y: 0.5, w: 9, fontSize: 12, autoPage: true })), [])
	})

	it('has nothing to say about a slide which is fine, or one it cannot judge', () => {
		assert.deepEqual(rules((slide) => slide
			.addText('Title', { x: 0.5, y: 0.3, w: 9, h: 0.8, fontSize: 28 })
			.addText('Body', { x: 0.5, y: 1.3, w: 4.4, h: 3.5 })
			.addImage({ data: PNG, x: 5.1, y: 1.3, w: 4.4, h: 3.5 })
			.addImage({ data: PNG, x: 9.5, y: 5 })
			.addConnector({ from: { x: -1, y: 1 }, to: { x: 20, y: 1 }, decorative: true }) // a rule to the edges
			.addMedia({ type: 'online', link: 'https://example.com/embed/1', x: 6, y: 2, w: 2, h: 1.125 })), [])
		assert.deepEqual(new PPTForge().checkLayout(), [])
	})
})

describe('layout check of tables and lists', () => {
	const rules = (build) => {
		const pptx = new PPTForge()
		build(pptx.addSlide(), pptx)
		return pptx.checkLayout().map(({ severity, rule, object }) => `${severity} ${rule} ${object}`)
	}

	it('measures a list of the box as a whole by its paragraphs', () => {
		const items = ['One', 'Two', 'Three'].flatMap((name) => [{ text: `${name}: `, options: { bold: true } }, { text: 'a few words ' }, { text: 'and a link', options: { hyperlink: { url: 'https://example.com' }, breakLine: true } }])
		assert.deepEqual(rules((slide) => slide.addText(items, { x: 0.5, y: 1, w: 9, h: 1.2, bullet: true })), [])
		assert.deepEqual(rules((slide) => slide.addText(items, { x: 0.5, y: 1, w: 9, h: 0.4, bullet: true })), ['warning text-overflow Text 1'])
	})

	it('uses the width which a table has in the file', () => {
		const chart = { x: 5, y: 1, w: 4, h: 3 }
		// The width of its placeholder
		assert.deepEqual(rules((slide, pptx) => {
			pptx.defineSlideMaster({ title: 'TWO', objects: [{ placeholder: { options: { name: 'left', type: 'body', x: 0.5, y: 1, w: 4, h: 3 } } }] })
			pptx.addSlide({ masterName: 'TWO' }).addTable([['a', 'b']], { placeholder: 'left' }).addChart('bar', SERIES, chart)
		}), [])
		// One width for every column
		assert.deepEqual(rules((slide) => slide.addTable([['a', 'b']], { x: 0.5, y: 1, colW: 2 }).addChart('bar', SERIES, chart)), [])
		assert.deepEqual(rules((slide) => slide.addTable([['a', 'b', 'c']], { x: 1, y: 1, colW: 4 })), ['warning off-slide Table 1'])
	})

	it('says nothing about options, which is for when they are added and when the file is created', (t) => {
		const pptx = new PPTForge()
		pptx.addSlide().addTable([['a', 'b']], { colW: [6, 6, 6] }).addTable([[{ text: 'c', options: { rowspan: 0 } }]], { y: 3 })
		// Widths which are not used do not make the table wider either
		PPTForge.onWarning = (message) => { throw new Error(message) }
		t.after(() => { PPTForge.onWarning = null })
		assert.deepEqual(pptx.checkLayout(), [])
		assert.deepEqual(pptx.checkAccessibility().map(({ rule }) => rule), ['slide-title', 'table-header', 'table-header'])
	})

	it('gives advice which fits a table that continues on other slides already', (t) => {
		PPTForge.onWarning = () => {}
		t.after(() => { PPTForge.onWarning = null })
		const pptx = new PPTForge()
		pptx.addSlide().addTable(Array.from({ length: 3 }, (_, idx) => [idx]), { autoPage: true, rowH: 7 })
		assert.deepEqual(pptx.checkLayout().map(({ slide, message }) => `${slide}: ${message.split('. ')[1]}`), [1, 2, 3].map((slide) => `${slide}: Its rows are too high to split over slides: use a smaller \`fontSize\`, lower rows (\`rowH\`) or less text`))
	})
})

describe('accessibility of slide masters', () => {
	it('is checked once, instead of on every slide', () => {
		const pptx = new PPTForge()
		pptx.defineSlideMaster({ title: 'MAIN', objects: [
			{ image: { data: PNG, x: 9, y: 0, w: 1, h: 1 } },
			{ rect: { x: 0, y: 0, w: '100%', h: 0.2 } },
			{ text: { text: 'Confidential', options: { x: 0, y: 5, w: 3, h: 0.4, fontSize: 10, color: 'DDDDDD', fill: { color: 'FFFFFF' } } } },
		] })
		pptx.defineSlideMaster({ title: 'UNUSED', objects: [{ text: { text: 'Draft', options: { color: 'FFFFFF', fill: { color: 'FFFFFF' } } } }] })
		for (const title of ['One', 'Two', 'Three']) pptx.addSlide({ masterName: 'MAIN', title })
		assert.deepEqual(pptx.checkAccessibility(), [
			{ severity: 'warning', rule: 'contrast', object: 'Text 2', master: 'MAIN', message: 'Text and background have a contrast of 1.4:1, which should be 4.5:1 or more' },
			{ severity: 'tip', rule: 'master-content', master: 'MAIN', message: 'Screen readers skip what is on a slide master ("Text 2"). Add it to the slides themselves when it is more than decoration, or use a placeholder' },
		])
	})

	it('does not ask to describe what screen readers skip', () => {
		const pptx = new PPTForge()
		pptx.defineSlideMaster({ title: 'MAIN', background: { color: '14213D' }, objects: [
			{ image: { data: PNG, x: 9, y: 0, w: 1, h: 1 } },
			{ rect: { x: 0, y: 0, w: '100%', h: 0.2, fill: { color: '2F6FED' } } },
			{ line: { x: 0, y: 5, w: '100%', h: 0, line: { color: 'FFFFFF' } } },
			{ text: { text: '•', options: { x: 0, y: 5, w: 1, h: 0.4 } } },
			{ placeholder: { options: { name: 'title', type: 'title', x: 0.5, y: 0.3, w: 9, h: 0.8, color: 'FFFFFF' }, text: 'Title' } },
		] })
		pptx.addSlide({ masterName: 'MAIN', title: 'One' })
		assert.deepEqual(pptx.checkAccessibility(), [])

		// A description shows that it was meant to be read
		pptx.defineSlideMaster({ title: 'LOGO', objects: [{ image: { data: PNG, x: 9, y: 0, w: 1, h: 1, altText: 'Example Inc.' } }] })
		pptx.addSlide({ masterName: 'LOGO', title: 'Two' })
		assert.deepEqual(pptx.checkAccessibility().map(({ rule, master }) => `${rule} ${master}`), ['master-content LOGO'])
	})

	it('knows what text in a placeholder looks like', () => {
		const build = (options, text) => {
			const pptx = new PPTForge()
			pptx.defineSlideMaster({ title: 'MAIN', objects: [{ placeholder: { options: { name: 'body', type: 'body', x: 1, y: 1, w: 8, h: 3, color: 'EEEEEE', fill: { color: 'FFFFFF' }, fontSize: 12 } } }] })
			pptx.addSlide({ masterName: 'MAIN', title: 'A' }).addText(text ?? 'text', { placeholder: 'body', ...options })
			return pptx.checkAccessibility().map(({ rule }) => rule)
		}
		assert.deepEqual(build(), ['contrast'])
		assert.deepEqual(build({ color: '111111' }), [])
	})
})

describe('decorative shapes', () => {
	const build = (decorativeShapes) => {
		const pptx = new PPTForge()
		pptx.decorativeShapes = decorativeShapes
		pptx.addSlide({ title: 'T' })
			.addShape('rect', { x: 1, y: 1, w: 2, h: 1, objectName: 'A' }).addShape('rect', { x: 4, y: 1, w: 2, h: 1, objectName: 'B' })
			.addConnector({ from: 'A', to: 'B' })
			.addShape('ellipse', { x: 1, y: 3, w: 1, h: 1, altText: 'Status: done' })
			.addImage({ data: PNG, x: 6, y: 3, w: 1, h: 1 })
		return pptx
	}

	it('are not asked for a description one by one, when the presentation says so', () => {
		assert.deepEqual(build(false).checkAccessibility().map(({ rule, object }) => `${rule} ${object}`), ['alt-text A', 'alt-text B', 'alt-text Connector 1', 'alt-text Image 1'])
		// Pictures still need one, and what has a description keeps it
		assert.deepEqual(build(true).checkAccessibility().map(({ rule, object }) => `${rule} ${object}`), ['alt-text Image 1'])
	})

	it('are marked as decoration in the file', async () => {
		const slide = (await exportDeck(build(true))).slide()
		assert.equal(slide.match(/adec:decorative/g).length, 3)
		assert.match(slide, /descr="Status: done"/)
	})
})

describe('accessibility of text and tables', () => {
	const rules = (build) => {
		const pptx = new PPTForge()
		build(pptx.addSlide({ title: 'A' }), pptx)
		return pptx.checkAccessibility().map(({ severity, rule }) => `${severity} ${rule}`)
	}

	it('compares text without a fill with the slide, when nothing else is below it', () => {
		const white = { color: 'FFFFFF', x: 1, y: 1, w: 4, h: 1 }
		assert.deepEqual(rules((slide) => slide.addText('White on white', white)), ['warning contrast'])
		assert.deepEqual(rules((slide) => slide.addText('Black on white', { x: 1, y: 1, w: 4, h: 1 })), [])
		assert.deepEqual(rules((slide) => { slide.background = { color: '1B1233' }; slide.addText('White on dark', white) }), [])
		assert.deepEqual(rules((slide) => { slide.background = { color: '1B1233' }; slide.addText('Black on dark', { x: 1, y: 1, w: 4, h: 1 }) }), ['warning contrast'])
		assert.deepEqual(rules((slide) => slide.addTable([[{ text: 'a', options: { color: 'FFFFFF' } }]], { headerRow: true })), ['warning contrast'])

		// Something below the text, or a background of more than one color: there is no telling
		assert.deepEqual(rules((slide) => slide.addShape('rect', { x: 0, y: 0, w: 5, h: 3, fill: { color: '1B1233' }, decorative: true }).addText('On a shape', white)), [])
		assert.deepEqual(rules((slide) => slide.addImage({ data: PNG, x: 0, y: 0, w: '100%', h: '100%', decorative: true }).addText('On a photo', white)), [])
		assert.deepEqual(rules((slide) => { slide.background = { data: PNG }; slide.addText('On a photo', white) }), [])
		assert.deepEqual(rules((slide, pptx) => {
			pptx.defineSlideMaster({ title: 'DARK', background: { color: '000000' }, objects: [{ rect: { x: 0, y: 0, w: '100%', h: 1, fill: { color: 'FFFFFF' } } }] })
			pptx.addSlide({ masterName: 'DARK', title: 'B' }).addText('Below the bar', { ...white, y: 2 }).addText('On the bar', { ...white, y: 0.2, h: 0.5 })
		}), [])
		// Shapes beside the text, and ones without a fill, hide nothing
		assert.deepEqual(rules((slide) => slide.addShape('rect', { x: 6, y: 0, w: 2, h: 3, fill: { color: '1B1233' }, decorative: true }).addShape('rect', { x: 0, y: 0, w: 5, h: 3, line: { color: '1B1233' }, decorative: true }).addText('White on white', white)), ['warning contrast'])
	})

	it('reads the color of a button from its text, as its link is for the shape', () => {
		const button = { shape: 'roundRect', hyperlink: { url: 'https://example.com' }, x: 1, y: 1, w: 3, h: 1 }
		assert.deepEqual(rules((slide) => slide.addText('Open', { ...button, fill: { color: '4472C4' } })), [])
		assert.deepEqual(rules((slide) => slide.addText('Open', { ...button, fill: { color: '000000' } })), ['warning contrast'])
		// The link of text without a shape has the color of links
		assert.deepEqual(rules((slide) => slide.addText('Open', { ...button, shape: undefined, fill: { color: '0563C1' } })), ['warning contrast'])
	})

	it('looks at what a group with a description shows, without asking for more descriptions', () => {
		const build = (options) => (slide) => slide.addGroup((group) => group.addImage({ data: PNG, x: 1, y: 1, w: 1, h: 1 }).addText('White', { color: 'FFFFFF', fill: { color: 'FFFFFF' }, x: 2, y: 1, w: 2, h: 1 }), options)
		assert.deepEqual(rules(build({})), ['error alt-text', 'warning contrast'])
		assert.deepEqual(rules(build({ altText: 'A photo with its caption' })), ['warning contrast'])
		assert.deepEqual(rules(build({ decorative: true })), ['warning contrast'])
	})

	it('does not ask for a header on the next parts of a table', () => {
		const rows = Array.from({ length: 80 }, (_, idx) => [`Row ${idx}`])
		assert.deepEqual(rules((slide) => slide.addTable(rows, { autoPage: true })), ['error table-header'])
		assert.deepEqual(rules((slide) => slide.addTable(rows, { autoPage: true, headerRow: true })), [])
	})

	it('reads a description as a file name only when it is nothing else', () => {
		assert.deepEqual(rules((slide) => slide.addImage({ data: PNG, altText: 'chart-final_v2.png' })), ['error alt-text'])
		assert.deepEqual(rules((slide) => slide.addImage({ data: PNG, altText: 'Screenshot of the export dialog, saving as report.pptx' })), [])
	})

	it('uses the size of text as it will be', () => {
		// Tables have smaller text than text boxes
		assert.deepEqual(rules((slide) => slide.addTable([[{ text: 'a', options: { color: '888888', fill: { color: 'FFFFFF' } } }]], { headerRow: true })), ['warning contrast'])
		assert.deepEqual(rules((slide) => slide.addText('a', { color: '888888', fill: { color: 'FFFFFF' } })), [])
	})

	it('asks for sections with a name of their own, for all slides', () => {
		const sections = (...titles) => {
			const pptx = new PPTForge()
			for (const title of titles) {
				pptx.addSection({ title })
				pptx.addSlide({ sectionTitle: title, title })
			}
			return pptx.checkAccessibility().map(({ severity, rule }) => `${severity} ${rule}`)
		}
		assert.deepEqual(sections('Default Section'), ['error section-name'])
		assert.deepEqual(sections('Default Section and more', 'Section 12b'), [])

		const pptx = new PPTForge()
		pptx.addSlide({ title: 'Before the sections' })
		pptx.addSection({ title: 'Intro' })
		pptx.addSlide({ sectionTitle: 'Intro', title: 'Welcome' })
		assert.deepEqual(pptx.checkAccessibility().map(({ rule, message }) => `${rule}: ${message.split('.')[0]}`), ['section-name: Some slides are not in a section, which is where people using a screen reader get lost'])
	})
})
