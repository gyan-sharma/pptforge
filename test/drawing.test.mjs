import assert from 'node:assert/strict'
import { afterEach, describe, it } from 'node:test'
import { count, matches, PNG, PPTForge, SVG, exportDeck } from './helpers.mjs'

/** Collect warnings instead of writing them to the console */
function collect () {
	const warnings = []
	PPTForge.onWarning = (message) => warnings.push(message)
	return warnings
}

afterEach(() => { PPTForge.onWarning = null })

const PNG_BYTES = Buffer.from(PNG.split(',')[1], 'base64')

/** Create a slide, and return its XML */
async function slideXml (build) {
	const pptx = new PPTForge()
	build(pptx.addSlide(), pptx)
	return (await exportDeck(pptx)).slide()
}

/** Smallest JPEG which has a size (2 x 1 pixels), and says how a viewer should turn it */
function jpeg (orientation, littleEndian = false) {
	const u16 = (num) => (littleEndian ? [num & 255, num >> 8] : [num >> 8, num & 255])
	const u32 = (num) => (littleEndian ? [num & 255, (num >> 8) & 255, 0, 0] : [0, 0, (num >> 8) & 255, num & 255])
	const tiff = [...(littleEndian ? [0x49, 0x49] : [0x4d, 0x4d]), ...u16(42), ...u32(8), ...u16(1), ...u16(0x0112), ...u16(3), ...u32(1), ...u16(orientation), 0, 0, ...u32(0)]
	const exif = [0x45, 0x78, 0x69, 0x66, 0, 0, ...tiff]
	const app1 = [0xff, 0xe1, (exif.length + 2) >> 8, (exif.length + 2) & 255, ...exif]
	const sof = [0xff, 0xc0, 0, 11, 8, 0, 1, 0, 2, 1, 1, 0x11, 0]
	return Buffer.from([0xff, 0xd8, ...app1, ...sof, 0xff, 0xd9])
}

describe('photos which say how to turn them', () => {
	const photo = async (orientation, littleEndian, options) => {
		const pptx = new PPTForge()
		pptx.addSlide().addImage({ data: `data:image/jpeg;base64,${jpeg(orientation, littleEndian).toString('base64')}`, x: 1, y: 1, ...options })
		const deck = await exportDeck(pptx)
		return { xfrm: /<p:pic>.*?(<a:xfrm.*?<\/a:xfrm>)/.exec(deck.slide())[1], stored: await deck.bytes('ppt/media/image1.jpeg') }
	}

	it('are upright in every app', async () => {
		// The picture is 2 by 1 pixels. When it is turned by a quarter, it is 1 by 2 on the slide, around the same center
		const upright = '<a:off x="914400" y="914400"/><a:ext cx="19050" cy="9525"/>'
		const turned = '<a:off x="909638" y="919163"/><a:ext cx="19050" cy="9525"/>'
		const expected = {
			1: `<a:xfrm>${upright}</a:xfrm>`,
			2: `<a:xfrm flipH="1">${upright}</a:xfrm>`,
			3: `<a:xfrm rot="10800000">${upright}</a:xfrm>`,
			4: `<a:xfrm flipV="1">${upright}</a:xfrm>`,
			5: `<a:xfrm rot="5400000" flipV="1">${turned}</a:xfrm>`,
			6: `<a:xfrm rot="5400000">${turned}</a:xfrm>`,
			7: `<a:xfrm rot="16200000" flipV="1">${turned}</a:xfrm>`,
			8: `<a:xfrm rot="16200000">${turned}</a:xfrm>`,
		}
		for (const [orientation, xfrm] of Object.entries(expected)) {
			for (const littleEndian of [false, true]) {
				const result = await photo(Number(orientation), littleEndian)
				assert.equal(result.xfrm, xfrm, `orientation ${orientation}`)
				// PowerPoint ignores what the file says, and other apps do not: the file no longer says anything
				const tag = littleEndian ? [0x12, 0x01, 3, 0, 1, 0, 0, 0, 1, 0] : [0x01, 0x12, 0, 3, 0, 0, 0, 1, 0, 1]
				assert.ok(result.stored.includes(Buffer.from(tag)), `stored orientation ${orientation}`)
				assert.equal(result.stored.length, jpeg(1).length)
			}
		}
	})

	it('have the size which was asked for, as seen on the slide', async () => {
		// 2 inches wide and 4 high on the slide, which is a box of 4 by 2 that is turned
		assert.equal((await photo(6, false, { w: 2, h: 4 })).xfrm, '<a:xfrm rot="5400000"><a:off x="0" y="1828800"/><a:ext cx="3657600" cy="1828800"/></a:xfrm>')
		// A rotation of their own is added to it
		assert.equal((await photo(6, false, { w: 2, h: 4, rotate: 90 })).xfrm, '<a:xfrm rot="10800000"><a:off x="0" y="1828800"/><a:ext cx="3657600" cy="1828800"/></a:xfrm>')
		assert.equal((await photo(3, false, { w: 2, h: 1, flipH: true })).xfrm, '<a:xfrm rot="10800000" flipH="1"><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="914400"/></a:xfrm>')
	})

	it('are left alone when the file is not what it seems', async () => {
		const files = [jpeg(9), jpeg(0), jpeg(6), jpeg(6), jpeg(6, true)]
		// Where the data would be according to the file is past its end, or it is not the data of a photo at all
		files[2].writeUInt32BE(0xfff0, 16)
		files[3].write('Nope', 6, 'latin1')
		files[4].writeUInt16LE(7, 14)
		for (const file of files) {
			const pptx = new PPTForge()
			pptx.addSlide().addImage({ data: `data:image/jpeg;base64,${file.toString('base64')}`, x: 1, y: 1 })
			const deck = await exportDeck(pptx)
			assert.deepEqual(await deck.bytes('ppt/media/image1.jpeg'), file)
			assert.match(deck.slide(), /<p:pic>.*?<a:xfrm><a:off x="914400" y="914400"\/><a:ext cx="19050" cy="9525"\/><\/a:xfrm>/)
		}
	})

	it('leave the file of the caller as it is', async () => {
		// A `Buffer` which is kept, as a cache would
		const file = jpeg(6)
		const original = Buffer.from(file)
		const pptx = new PPTForge()
		pptx.loadMedia = () => file
		pptx.addSlide().addImage({ path: 'photo.jpg', x: 1, y: 1 })
		const first = (await exportDeck(pptx)).slide()
		assert.deepEqual(file, original)
		assert.match(first, /<a:xfrm rot="5400000">/)
		assert.equal((await exportDeck(pptx)).slide(), first)
	})

	it('are different pictures when only the way to turn them differs', async () => {
		const data = (orientation) => `data:image/jpeg;base64,${jpeg(orientation).toString('base64')}`
		for (const order of [[6, 1, 8], [1, 8, 6]]) {
			const pptx = new PPTForge()
			const slide = pptx.addSlide()
			for (const orientation of order) slide.addImage({ data: data(orientation), x: 1, y: 1 })
			const turns = (await exportDeck(pptx)).slide().match(/<p:pic>.*?<a:xfrm[^>]*>/g).map((xml) => /rot="(\d+)"/.exec(xml)?.[1] ?? '0')
			assert.deepEqual(turns, order.map((orientation) => ({ 1: '0', 6: '5400000', 8: '16200000' })[orientation]))
		}
	})

	it('have lines attached to the side where people see them', async () => {
		// Orientation 6 is shown by a frame which is turned a quarter to the right: its top is on the right of the photo
		const sites = async (orientation, options) => {
			const pptx = new PPTForge()
			pptx.addSlide()
				.addImage({ data: `data:image/jpeg;base64,${jpeg(orientation).toString('base64')}`, x: 4, y: 2, w: 1, h: 2, objectName: 'photo', ...options })
				.addShape('rect', { x: 7, y: 2.5, w: 1, h: 1, objectName: 'box' })
				.addConnector({ from: 'photo', to: 'box' })
				.addConnector({ from: 'photo', to: { x: 4.5, y: 5 }, fromSide: 'bottom' })
			const xml = (await exportDeck(pptx)).slide()
			return [...xml.matchAll(/<a:stCxn id="\d+" idx="(\d)"\/>.*?<a:off x="(\d+)" y="(\d+)"/g)].map(([, idx, x, y]) => `${['top', 'left', 'bottom', 'right'][idx]} at ${x / 914400}, ${y / 914400}`)
		}
		// The lines start at the right (5, 3) and the bottom (4.5, 4) of the photo, whichever side of the frame that is
		assert.deepEqual(await sites(1), ['right at 5, 3', 'bottom at 4.5, 4'])
		assert.deepEqual(await sites(6), ['top at 5, 3', 'right at 4.5, 4'])
		assert.deepEqual(await sites(8), ['bottom at 5, 3', 'left at 4.5, 4'])
		assert.deepEqual(await sites(3), ['left at 5, 3', 'top at 4.5, 4'])
		assert.deepEqual(await sites(2), ['left at 5, 3', 'bottom at 4.5, 4'])
		assert.deepEqual(await sites(1, { flipV: true }), ['right at 5, 3', 'top at 4.5, 4'])
	})

	it('are shown as stored when their shape has a direction', async () => {
		const warnings = collect()
		const arrow = await photo(6, false, { w: 2, h: 1, shape: 'rightArrow' })
		assert.equal(arrow.xfrm, '<a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="914400"/></a:xfrm>')
		assert.deepEqual(warnings.splice(0), ['Slide 1, "Image 1": The image is a photo which is stored on its side, and with the shape `rightArrow` that is how it is shown. Save it again with an image editor to turn it, or use `rect`, `roundRect` or `ellipse`'])
		// A circle is a circle, however it is turned
		assert.match((await photo(6, false, { w: 2, h: 1, rounding: true })).xfrm, /^<a:xfrm rot="5400000">/)
		assert.match((await photo(6, false, { w: 2, h: 1, shape: 'roundRect' })).xfrm, /^<a:xfrm rot="5400000">/)

		const pptx = new PPTForge()
		pptx.addSlide().addMedia({ type: 'video', data: 'data:video/mp4;base64,AAAAGGZ0eXBtcDQy', cover: `data:image/jpeg;base64,${jpeg(6).toString('base64')}`, x: 1, y: 1, w: 4, h: 2 })
		await exportDeck(pptx)
		assert.deepEqual(warnings, ['Slide 1, "Media 1": The `cover` is a photo which is stored on its side, and that is how it is shown. Save it again with an image editor to turn it'])
	})
})

describe('images and media', () => {
	it('have to be what they are said to be', async () => {
		const load = (content, options) => {
			const pptx = new PPTForge()
			pptx.loadMedia = () => content
			const slide = pptx.addSlide()
			if (options) slide.addMedia({ path: 'file', x: 1, y: 1, w: 2, h: 2, ...options })
			else slide.addImage({ path: 'secret.png' })
			return pptx.write({ outputType: 'uint8array' })
		}
		const text = new TextEncoder().encode('AWS_SECRET_ACCESS_KEY=abc\n'.repeat(4))
		// The message says what kind of file it is, and nothing of what is in it
		await assert.rejects(load(text), { message: 'Unable to use media: "secret.png" is not an image, but a text file' })
		await assert.rejects(load(new TextEncoder().encode('\n<!DOCTYPE html><html><body>Not found</body></html>')), /"secret\.png" is not an image, but a web page \(often one which says that the file was not found/)
		await assert.rejects(load(new TextEncoder().encode('{"error":"denied","token":"abc"}')), { message: 'Unable to use media: "secret.png" is not an image, but JSON (often an error from the server)' })
		await assert.rejects(load(text, { type: 'video', path: 'clip.mp4' }), { message: 'Unable to use media: "clip.mp4" is not audio or video, but a text file' })
		await assert.rejects(load(new Uint8Array(0)), /Unable to use media: "secret\.png" is empty/)
		await assert.rejects(load('TOKEN=abc'), { message: 'Unable to load media: "secret.png" (`loadMedia` should return a Uint8Array, ArrayBuffer, Blob or data URL, not text which is not a data URL (to use text as an SVG image, return `new TextEncoder().encode(text)`))' })
		await assert.rejects(load(undefined), /`loadMedia` should return a Uint8Array, ArrayBuffer, Blob or data URL, not undefined/)
		await assert.rejects(load({ data: 'TOKEN=abc' }), /not an object of type Object\)$/)
		// Content decides, and not the name
		assert.ok(await load(PNG_BYTES))
		assert.ok(await load(new Blob([PNG_BYTES])))
		assert.ok(await load(PNG))
		assert.ok(await load(PNG_BYTES.buffer.slice(PNG_BYTES.byteOffset, PNG_BYTES.byteOffset + PNG_BYTES.length)))
	})

	it('can be SVG in every form which XML allows', async () => {
		const rect = '<rect width="20" height="10"/>'
		const images = {
			prefix: '<svg:svg xmlns:svg="http://www.w3.org/2000/svg" width="20" height="10"><svg:rect width="20" height="10"/></svg:svg>',
			comment: `<?xml version="1.0"?>\n<!-- ${'Made with an editor which has a lot to say. '.repeat(1600)} -->\n<svg xmlns="http://www.w3.org/2000/svg" width="20" height="10">${rect}</svg>`,
			doctype: `\uFEFF<?xml version="1.0"?><!DOCTYPE svg PUBLIC "-//W3C//DTD SVG 1.1//EN" "http://www.w3.org/Graphics/SVG/1.1/DTD/svg11.dtd" [ <!ENTITY a "b"> ]>\n<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 20 10' width='40'>${rect}</svg>`,
		}
		assert.ok(images.comment.length > 70000)
		for (const [name, text] of Object.entries(images)) {
			const pptx = new PPTForge()
			pptx.loadMedia = () => new TextEncoder().encode(text)
			pptx.addSlide().addImage({ path: `${name}.svg`, x: 1, y: 1 })
			const deck = await exportDeck(pptx)
			// The size in the file is the size on the slide (96 pixels are 1 inch)
			assert.match(deck.slide(), new RegExp(`<a:ext cx="${name === 'doctype' ? 381000 : 190500}" cy="${name === 'doctype' ? 190500 : 95250}"/>`), name)
			assert.ok(deck.names.includes('ppt/media/image1.svg'), name)
		}
		// A page or a document which has an image somewhere inside it is not an image
		for (const text of [`<html><body><svg width="20" height="10">${rect}</svg></body></html>`, `<?xml version="1.0"?><!-- ${'x'.repeat(70000)} --><note><svg width="1" height="1"/></note>`, '<svgs width="1" height="1"/>']) {
			const pptx = new PPTForge()
			pptx.loadMedia = () => new TextEncoder().encode(text)
			pptx.addSlide().addImage({ path: 'page.svg' })
			await assert.rejects(pptx.write({ outputType: 'uint8array' }), /"page\.svg" is not an image, but (a web page|XML which is not an SVG image)/)
		}
	})

	it('are loaded by `loadMedia`, once for every location', async () => {
		const seen = []
		const pptx = new PPTForge()
		pptx.loadMedia = async (path) => {
			seen.push(path)
			if (path.startsWith('/etc')) throw new Error('Only files of the project can be used')
			return PNG_BYTES
		}
		pptx.addSlide().addImage({ path: 'photos/a.png' }).addImage({ path: 'photos/a.png', x: 2 }).addImage({ path: 'https://example.com/b.png' })
		pptx.addSlide().background = { path: 'photos/a.png' }
		const deck = await exportDeck(pptx)
		assert.deepEqual(seen, ['photos/a.png', 'https://example.com/b.png'])
		// The same content is stored once
		assert.deepEqual(deck.names.filter((name) => name.startsWith('ppt/media/')), ['ppt/media/image1.png'])

		pptx.addSlide().addImage({ path: '/etc/passwd' })
		await assert.rejects(pptx.write({ outputType: 'uint8array' }), /Unable to load media: "\/etc\/passwd" \(Only files of the project can be used\)/)
		pptx.loadMedia = 'fetch'
		await assert.rejects(pptx.write({ outputType: 'uint8array' }), /`pptx\.loadMedia` should be a function which returns the content of a file, .* not "fetch"/)
	})

	it('know what kind of media a file is', () => {
		collect()
		const slide = new PPTForge().addSlide()
		slide.addMedia({ path: 'https://example.com/a.MP4?token=1', x: 1 }).addMedia({ path: 'sound.mp3' }).addMedia({ link: 'https://www.youtube.com/embed/abc' }).addMedia({ path: 'clip.bin', type: 'video', extn: 'mp4' })
		assert.deepEqual(slide._objects.map((obj) => obj.mediaType), ['video', 'audio', 'online', 'video'])
		assert.throws(() => slide.addMedia({ path: 'recording.xyz' }), /addMedia\(\) requires a `type`, as it is not clear from the file name: `audio`, `video` or `online`/)
		assert.throws(() => slide.addMedia({ type: 'movie', path: 'a.mp4' }), /addMedia\(\) `type` should be `audio`, `video` or `online`, not "movie"/)
		assert.throws(() => slide.addMedia({ type: 'online' }), /`link`/)
		assert.throws(() => slide.addMedia({ type: 'video' }), /addMedia\(\) requires either `path` or `data`/)
	})

	it('are cropped within what there is', async () => {
		const xml = await slideXml((slide) => slide
			.addImage({ data: PNG, x: 1, y: 1, w: 2, h: 2, sizing: { type: 'crop', x: 1, y: 1, w: 4, h: 4 } })
			.addImage({ data: PNG, x: 1, y: 1, w: 2, h: 2, sizing: { type: 'crop', x: -1, y: 0, w: 1, h: 1 } })
			.addImage({ data: PNG, x: 1, y: 1, w: 4, h: 2, sizing: { type: 'cover' } })
			.addImage({ data: PNG, x: 1, y: 1, w: 4, h: 2, sizing: { type: 'contain' } }))
		assert.deepEqual(xml.match(/<a:srcRect[^>]*>/g), [
			'<a:srcRect l="50000" t="50000" r="0" b="0"/>',
			'<a:srcRect l="0" t="0" r="50000" b="50000"/>',
			'<a:srcRect l="0" t="25000" r="0" b="25000"/>',
		])
		// All of a square picture, in the middle of a box of 4 by 2 inches
		assert.match(xml, /<a:xfrm><a:off x="1828800" y="914400"\/><a:ext cx="1828800" cy="1828800"\/><\/a:xfrm>/)
	})

	it('describe themselves in a way which keeps the file valid', async () => {
		const xml = await slideXml((slide) => slide.addImage({ data: PNG, altText: 'Line 1\nLine "2"\t<b>' }).addText('a', { altText: 'x\r\ny', objectName: 'A&B\n' }))
		assert.deepEqual(xml.match(/<p:cNvPr [^>]*>/g).slice(1), [
			'<p:cNvPr id="2" name="Image 1" descr="Line 1&#10;Line &quot;2&quot;&#9;&lt;b&gt;"/>',
			'<p:cNvPr id="3" name="A&amp;B&#10;" descr="x&#13;&#10;y"/>',
		])
	})
})

describe('shapes', () => {
	it('have round corners of the size which was asked for', async () => {
		const warnings = collect()
		const xml = await slideXml((slide) => slide
			.addShape('rect', { x: 1, y: 1, w: 2, h: 1, rectRadius: 0.25 })
			.addShape('roundRect', { x: 1, y: 1, w: 2, h: 1, rectRadius: 5 })
			.addShape('round2SameRect', { x: 1, y: 1, w: 2, h: 1, rectRadius: 0.1 })
			.addShape('roundRect', { x: 1, y: 1, w: 2, h: 1 })
			.addShape('ellipse', { x: 1, y: 1, w: 2, h: 1, rectRadius: 0.1 }))
		assert.deepEqual(xml.match(/<a:prstGeom.*?<\/a:prstGeom>/g), [
			// A rectangle with a radius is a rounded one
			'<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 25000"/></a:avLst></a:prstGeom>',
			// Half of the shortest side is as round as it gets
			'<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 50000"/></a:avLst></a:prstGeom>',
			// Both values: PowerPoint asks to repair the file when the second one is missing
			'<a:prstGeom prst="round2SameRect"><a:avLst><a:gd name="adj1" fmla="val 10000"/><a:gd name="adj2" fmla="val 0"/></a:avLst></a:prstGeom>',
			'<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>',
			'<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>',
		])
		assert.deepEqual(warnings, ['Slide 1, "Shape 5": `rectRadius` has no effect on the shape `ellipse`. Use it with: rect, roundRect, round1Rect, plaque, round2SameRect, round2DiagRect, snipRoundRect'])
	})

	it('which end before they start are the same shape, and lines go the other way', async () => {
		const xml = await slideXml((slide) => slide
			.addShape('rightArrow', { x: 3, y: 3, w: -2, h: -1 })
			.addShape('line', { x: 3, y: 3, w: -2, h: 0, line: { color: 'FF0000' } })
			.addImage({ data: PNG, x: 3, y: 3, w: -2, h: 1, flipH: true })
			.addText('Not upside down', { x: 3, y: 3, w: 2, h: -1 }))
		assert.deepEqual(xml.match(/<a:xfrm [^>]*>.*?<\/a:xfrm>|<a:xfrm><a:off x="[1-9].*?<\/a:xfrm>/g), [
			// An arrow keeps pointing where arrows point, and text can be read
			'<a:xfrm><a:off x="914400" y="1828800"/><a:ext cx="1828800" cy="914400"/></a:xfrm>',
			'<a:xfrm flipH="1"><a:off x="914400" y="2743200"/><a:ext cx="1828800" cy="0"/></a:xfrm>',
			// A picture is only mirrored when that is asked for
			'<a:xfrm flipH="1"><a:off x="914400" y="2743200"/><a:ext cx="1828800" cy="914400"/></a:xfrm>',
			'<a:xfrm><a:off x="2743200" y="1828800"/><a:ext cx="1828800" cy="914400"/></a:xfrm>',
		])
		assert.doesNotMatch(xml, /c[xy]="-/)
	})

	it('of any form use the same units as everything else', async () => {
		const xml = await slideXml((slide) => slide.addShape('custGeom', { x: 1, y: 1, w: '50%', h: 2, points: [{ x: 0, y: 0 }, { x: '100%', y: '50%' }, { x: 1, y: 2 }, { close: true }] }))
		assert.match(xml, /<a:path w="4572000" h="1828800"><a:moveTo><a:pt x="0" y="0"\/><\/a:moveTo><a:lnTo><a:pt x="4572000" y="914400"\/><\/a:lnTo><a:lnTo><a:pt x="914400" y="1828800"\/><\/a:lnTo><a:close\/><\/a:path>/)
	})

	it('can be drawn with the path of an SVG image', async () => {
		const path = (xml) => /<a:path [^>]*>(.*)<\/a:path>/.exec(xml)[1].replace(/<a:pt x="(-?\d+)" y="(-?\d+)"\/>/g, '$1,$2 ').replace(/<\/?a:(\w)\w*\/?>/g, (tag, letter) => (tag.startsWith('</') ? '' : letter)).trim()
		const draw = async (svgPath, viewBox) => path(await slideXml((slide) => slide.addShape('custGeom', { x: 1, y: 1, w: 2, h: 1, svgPath, viewBox })))
		// Lines, also the ones which are relative or have no letter, and a second outline. The drawing is stretched over the shape
		assert.equal(await draw('M0 0h10v10zm2 2 2 0', [10, 10]), 'm0,0 l1828800,0 l1828800,914400 cm365760,182880 l731520,182880')
		// Without a `viewBox`, positions are inches. What follows the end of an outline starts where that outline started
		assert.equal(await draw('M 1,0.5 L 2 1 Z L 0 1'), 'm914400,457200 l1828800,914400 cm914400,457200 l0,914400')
		// Curves, and the short forms which mirror the handle of the curve before
		assert.equal(await draw('M0 0 C0 5 5 5 5 0 S10 -5 10 0', [10, 10]), 'm0,0 c0,457200 914400,457200 914400,0 c914400,-457200 1828800,-457200 1828800,0')
		assert.equal(await draw('M0 0 Q2.5 10 5 0 T10 0', [10, 10]), 'm0,0 q457200,914400 914400,0 q1371600,-914400 1828800,0')
		// Half of a circle becomes two curves, also when its choices are written without spaces
		for (const arc of ['M 10 5 A 5 5 0 1 1 0 5', 'M10 5a5 5 0 11-10 0']) {
			const curves = (await draw(arc, [10, 10])).split(' c').slice(1).map((curve) => curve.trim().split(' ').pop())
			assert.deepEqual(curves, ['914400,914400', '0,457200'], arc)
		}

		const slide = new PPTForge().addSlide()
		const add = (svgPath, viewBox) => () => slide.addShape('custGeom', { x: 1, y: 1, w: 1, h: 1, svgPath, viewBox })
		assert.throws(add('L 1 1'), { message: 'Slide 1: `svgPath` should start with "M" and a position, not "L". Use the path data of an SVG image, such as \'M 0 0 L 10 0 L 10 10 Z\'' })
		assert.throws(add('M 0 0 X 1 1'), /`svgPath` has an unknown command "X" at position 6/)
		assert.throws(add('M 0 0 L 1'), /`svgPath` should have 2 numbers after each "L", but has "" at position 9/)
		assert.throws(add('M 0 0 A 1 1 0 2 0 1 1'), /should have 0 or 1 for the two choices of "A"/)
		assert.throws(add('M 0 0 Z 5'), /after "Z" at position 8, where a command should be/)
		assert.throws(add('M 0 0'), /should have at least one line or curve/)
		assert.throws(add(42), /`svgPath` should be text, not 42/)
		assert.throws(add('M0 0L1 1', [24, 0]), /`viewBox` should be the width and height of the drawing, such as \[24, 24\]/)
		assert.throws(add(`M0 0${'L1 1'.repeat(60000)}`), /cannot have more than 200000 characters/)
		assert.throws(add(`M0 0${'h1'.repeat(30000)}`), /cannot have more than 20000 lines and curves/)
	})

	it('are numbered in the order of the slide, also in groups', () => {
		const slide = new PPTForge().addSlide()
		slide.addText('a').addGroup((group) => group.addText('b').addShape('rect').addImage({ data: PNG })).addText('c').addShape('rect').addImage({ data: PNG, objectName: 'Logo' }).addImage({ data: PNG })
		const names = (objects) => objects.map((obj) => (obj.children ? `${obj.objectName}[${names(obj.children)}]` : obj.objectName)).join()
		assert.equal(names(slide._objects), 'Text 1,Group 1[Text 2,Shape 3,Image 1],Text 4,Shape 5,Logo,Image 3')
	})
})

describe('text', () => {
	const paragraphs = (xml) => xml.match(/<p:txBody>.*?<\/p:txBody>/g).map((body) => body.replace(/<a:(rPr|endParaRPr)[^>]*\/>|<a:lstStyle\/>|<a:bodyPr[^>]*\/>|<\/?p:txBody>/g, ''))

	it('has the paragraphs which were asked for, and no more', async () => {
		const xml = await slideXml((slide) => slide
			.addText([{ text: 'a', options: { breakLine: true } }, { text: 'b', options: { bullet: true, breakLine: true } }, { text: 'c' }])
			.addText('one\ntwo\n')
			.addText([{ text: 'a', options: { align: 'right' } }, { text: 'b', options: { align: 'left' } }])
			.addText([{ text: 'a', options: { breakLine: true } }, { text: '', options: { breakLine: true } }, { text: 'b' }])
			.addText([{ text: 'a', options: { align: 'center' } }, { text: '' }, { text: 'b' }, { text: 'c', options: { align: 'center' } }, { text: '', options: { align: 'right' } }, { text: 'd' }]))
		assert.deepEqual(paragraphs(xml), [
			'<a:p><a:r><a:t>a</a:t></a:r></a:p><a:p><a:pPr marL="342900" indent="-342900"><a:buFont typeface="Arial"/><a:buChar char="•"/></a:pPr><a:r><a:t>b</a:t></a:r></a:p><a:p><a:r><a:t>c</a:t></a:r></a:p>',
			'<a:p><a:r><a:t>one</a:t></a:r></a:p><a:p><a:r><a:t>two</a:t></a:r></a:p>',
			'<a:p><a:pPr algn="r"/><a:r><a:t>a</a:t></a:r></a:p><a:p><a:pPr algn="l"/><a:r><a:t>b</a:t></a:r></a:p>',
			// An empty line is still a line
			'<a:p><a:r><a:t>a</a:t></a:r></a:p><a:p></a:p><a:p><a:r><a:t>b</a:t></a:r></a:p>',
			// Text without characters in between does not make the next text part of an aligned paragraph
			'<a:p><a:pPr algn="ctr"/><a:r><a:t>a</a:t></a:r></a:p><a:p><a:r><a:t>b</a:t></a:r></a:p><a:p><a:pPr algn="ctr"/><a:r><a:t>c</a:t></a:r></a:p><a:p><a:pPr algn="r"/></a:p><a:p><a:r><a:t>d</a:t></a:r></a:p>',
		])
	})

	it('has no size when the size is nothing', async () => {
		const warnings = collect()
		const xml = await slideXml((slide) => slide.addText('a', { fontSize: 0 }).addText('b', { fontSize: -4 }).addText('c', { fontSize: 0.4 }))
		assert.deepEqual(xml.match(/<a:rPr[^>]*>/g).map((tag) => /sz="(\d+)"/.exec(tag)?.[1]), [undefined, undefined, '100'])
		assert.deepEqual(warnings, [
			'Slide 1, "Text 1": `fontSize` should be 1 to 4000 points, so 0 is ignored',
			'Slide 1, "Text 2": `fontSize` should be 1 to 4000 points, so -4 is ignored',
			'Slide 1, "Text 3": `fontSize` should be 1 to 4000: using 1 instead of 0.4',
		])
	})

	it('can be a number, or nothing', async () => {
		const xml = await slideXml((slide) => slide.addText(42).addText(0).addText('').addText([]).addText(null).addText(undefined))
		assert.deepEqual(paragraphs(xml), ['<a:p><a:r><a:t>42</a:t></a:r></a:p>', '<a:p><a:r><a:t>0</a:t></a:r></a:p>', '<a:p></a:p>', '<a:p></a:p>', '<a:p></a:p>', '<a:p></a:p>'])
	})

	it('is made to fit in the way which was chosen', async () => {
		const xml = await slideXml((slide) => slide.addText('a', { fit: 'shrink' }).addText('a', { fit: 'resize' }).addText('a', { fit: 'none' }).addText('a'))
		assert.deepEqual(xml.match(/<a:bodyPr[^>]*>(?:<a:\w+[^>]*\/><\/a:bodyPr>)?/g), [
			// PowerPoint only makes text smaller once it is edited. Until then, this is the scale it shows
			'<a:bodyPr wrap="square" rtlCol="0" anchor="ctr"><a:normAutofit fontScale="65000"/></a:bodyPr>',
			'<a:bodyPr wrap="square" rtlCol="0" anchor="ctr"><a:spAutoFit/></a:bodyPr>',
			'<a:bodyPr wrap="square" rtlCol="0" anchor="ctr"/>',
			'<a:bodyPr wrap="square" rtlCol="0" anchor="ctr"/>',
		])
	})
})

describe('backgrounds', () => {
	it('cover the slide without changing the shape of the picture', async () => {
		const pptx = new PPTForge()
		pptx.addSlide().background = { data: PNG, transparency: 40 }
		pptx.addSlide().background = { data: SVG, sizing: 'stretch' }
		pptx.addSlide().background = { data: SVG }
		pptx.addSlide().background = { color: 'FF0000', transparency: 50 }
		const deck = await exportDeck(pptx)
		const background = (num) => /<p:bg>.*<\/p:bg>/.exec(deck.slide(num))[0]
		// A square picture on a slide of 16 by 9 loses a part of its top and bottom
		assert.match(background(1), /<a:blip r:embed="rId1"><a:alphaModFix amt="60000"\/><\/a:blip><a:srcRect l="0" t="21875" r="0" b="21875"\/><a:stretch><a:fillRect\/><\/a:stretch>/)
		assert.match(background(2), /<asvg:svgBlip [^>]*r:embed="rId2"\/><\/a:ext><\/a:extLst><\/a:blip><a:stretch><a:fillRect\/><\/a:stretch>/)
		// 20 by 10, which is wider than the slide
		assert.match(background(3), /<a:srcRect l="5556" t="0" r="5556" b="0"\/>/)
		assert.match(background(4), /<a:solidFill><a:srgbClr val="FF0000"><a:alpha val="50000"\/><\/a:srgbClr><\/a:solidFill>/)
	})

	it('of a slide master are also for its slides', async () => {
		const warnings = collect()
		const pptx = new PPTForge()
		pptx.defineSlideMaster({ title: 'MAIN', background: 'F4F6FB', objects: [
			{ placeholder: { options: { name: 'pic', type: 'image', x: 1, y: 1, w: 4, h: 2 } } },
			{ text: { text: [{ text: 'A', options: { bold: true } }, { text: 'B' }], options: { x: 0, y: 0, w: 2, h: 0.5 } } },
		] })
		pptx.addSlide('MAIN').addImage({ data: PNG, placeholder: 'pic' })
		const deck = await exportDeck(pptx)
		const layout = deck.read('ppt/slideLayouts/slideLayout2.xml')
		assert.match(layout, /<p:bg><p:bgPr><a:solidFill><a:srgbClr val="F4F6FB"\/>/)
		assert.match(layout, /<a:r><a:rPr[^>]* b="1"[^>]*\/><a:t>A<\/a:t><\/a:r><a:r><a:rPr[^>]*\/><a:t>B<\/a:t><\/a:r>/)
		assert.doesNotMatch(deck.slide(), /<p:bg>/)
		// A picture fills its placeholder, without changing shape
		assert.match(deck.slide(), /<p:ph type="pic" idx="100"\/>.*<a:srcRect l="0" t="25000" r="0" b="25000"\/>/)
		assert.deepEqual(warnings, [])
	})
})

describe('tables', () => {
	it('fit between their position and the edge of the slide', async () => {
		const xml = await slideXml((slide) => slide.addTable([['a', 'b']], { x: 6 }).addTable([['a', 'b']]).addTable([['a', 'b']], { x: 6, colW: [1, 1] }).addTable([['a', 'b']], { x: 9.9 }))
		// Left side and width. Without a width, a table ends half an inch before the right side of the slide
		assert.deepEqual(matches(xml, /<p:xfrm><a:off x="(\d+)" y="\d+"\/><a:ext cx="\d+"/g).map(Number), [5486400, 457200, 5486400, 9052560])
		assert.deepEqual(matches(xml, /<p:xfrm><a:off x="\d+" y="\d+"\/><a:ext cx="(\d+)"/g).map(Number), [3200400, 8229600, 1828800, 914400])
	})

	it('which continue on more slides take the look of the first one along', async () => {
		const pptx = new PPTForge()
		pptx.defineSlideMaster({ title: 'MAIN', objects: [{ placeholder: { options: { name: 'title', type: 'title', x: 0.5, y: 0.2, w: 9, h: 0.6 } } }] })
		const slide = pptx.addSlide({ masterName: 'MAIN' })
		slide.background = { color: 'F4F6FB' }
		slide.color = '112233'
		slide.addText('Results', { placeholder: 'title' })
		slide.addTable(Array.from({ length: 60 }, (_, idx) => [`row ${idx}`, 'x']), { x: 0.5, y: 1, w: 9, autoPage: true, autoPageRepeatHeader: true, headerRow: true })
		const deck = await exportDeck(pptx)
		assert.ok(pptx.slides.length > 2)
		// Slides with the same title cannot be told apart, so the next ones are numbered
		assert.deepEqual(pptx.slides.map((item) => item.title), pptx.slides.map((_, idx) => (idx ? `Results (${idx + 1})` : undefined)))
		for (let num = 1; num <= pptx.slides.length; num++) {
			assert.match(deck.slide(num), /<p:bg><p:bgPr><a:solidFill><a:srgbClr val="F4F6FB"\/>/, `slide ${num}`)
			assert.equal(count(deck.slide(num), num === 1 ? /<p:ph type="title"[^>]*\/>.*?<a:t>Results<\/a:t>/ : new RegExp(`<p:ph type="title"[^>]*/>.*?<a:t>Results \\(${num}\\)</a:t>`)), 1, `slide ${num}`)
			assert.match(deck.slide(num), /<a:t>row 0<\/a:t>/, `slide ${num}`)
		}
		// The title ends 0.8 inches from the top: the table is at 1 inch on the first slide, and just below the title on the others
		assert.deepEqual(pptx.slides.map((_, idx) => Number(/<p:xfrm><a:off x="457200" y="(\d+)"\/>/.exec(deck.slide(idx + 1))[1]) / 914400), [1, ...pptx.slides.slice(1).map(() => 0.95)])
		assert.deepEqual(pptx.checkAccessibility(), [])
	})

	it('do not start a new list item where one continues on the next slide', async () => {
		const pptx = new PPTForge()
		const long = Array.from({ length: 400 }, (_, idx) => `word${idx}`).join(' ')
		pptx.addSlide().addTable([[{ text: [{ text: 'First', options: { bullet: true, breakLine: true } }, { text: long, options: { bullet: { type: 'number' } } }] }]], { x: 0.5, y: 0.5, w: 4, autoPage: true })
		const deck = await exportDeck(pptx)
		const bullets = pptx.slides.map((_, idx) => deck.slide(idx + 1).match(/<a:buChar|<a:buAutoNum|<a:pPr marL="342900" indent="0"><a:buNone\/>/g))
		assert.ok(bullets.length > 2)
		assert.deepEqual(bullets[0], ['<a:buChar', '<a:buAutoNum'])
		// The rest of the item lines up with its text, without a number of its own
		for (const next of bullets.slice(1)) assert.deepEqual(next, ['<a:pPr marL="342900" indent="0"><a:buNone/>'])
	})

	it('correct spans which cannot be, and say so', async () => {
		const warnings = collect()
		const xml = await slideXml((slide) => slide.addTable([[{ text: 'a', options: { colspan: 'x', rowspan: -1 } }, 'b'], [{ text: 'c', options: { rowspan: 9 } }, 'd']], { objectName: 'T' }))
		assert.equal(count(xml, /<a:gridCol /), 2)
		// A cell cannot go on below the table
		assert.doesNotMatch(xml, /NaN|rowSpan|gridSpan|vMerge|hMerge/)
		assert.deepEqual(warnings, [
			'Slide 1, "T": Invalid `colspan`: "x". It should be a number of 1 or more, so it is ignored',
			'Slide 1, "T": Invalid `rowspan`: -1. It should be a number of 1 or more, so it is ignored',
		])
	})
})

describe('themes', () => {
	const theme = async (props) => {
		const pptx = new PPTForge()
		pptx.theme = props
		pptx.addSlide().addNotes('With a theme of its own')
		const deck = await exportDeck(pptx)
		assert.equal(deck.read('ppt/theme/theme1.xml'), deck.read('ppt/theme/theme2.xml'))
		return deck.read('ppt/theme/theme1.xml')
	}

	it('have the colors and fonts which were given', async () => {
		const warnings = collect()
		const xml = await theme({ name: 'Brand', headFontFace: 'Georgia', bodyFontFace: 'Verdana', colors: { dark1: '111111', accent1: '#ff0000', hyperlink: '0000FF' } })
		assert.match(xml, /<a:clrScheme name="Brand"><a:dk1><a:srgbClr val="111111"\/><\/a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"\/><\/a:lt1>/)
		assert.match(xml, /<a:accent1><a:srgbClr val="FF0000"\/><\/a:accent1>.*<a:hlink><a:srgbClr val="0000FF"\/><\/a:hlink>/)
		assert.match(xml, /<a:majorFont><a:latin typeface="Georgia"\/>.*<a:minorFont><a:latin typeface="Verdana"\/>/)
		assert.deepEqual(warnings, [])
	})

	it('say which of their options cannot be used', async () => {
		const warnings = collect()
		const xml = await theme({ headFont: 'Georgia', bodyFontFace: 12, colors: { dk1: '111111', accent1: 'red-ish', accent7: '00FF00' } })
		assert.match(xml, /<a:accent1><a:srgbClr val="4472C4"\/><\/a:accent1>/)
		assert.match(xml, /<a:majorFont><a:latin typeface="Calibri Light"\/>.*<a:minorFont><a:latin typeface="Calibri"\/>/)
		assert.deepEqual(warnings, [
			'`pptx.theme`: theme: unknown option `headFont`. Did you mean `headFontFace`?',
			'`pptx.theme`: theme `colors`: unknown option `dk1`. Did you mean `dark1`?',
			'`pptx.theme`: theme `colors`: unknown option `accent7`. Did you mean `accent1`?',
			'`pptx.theme`: `colors.accent1` is not a color: "red-ish". Using "4472C4" (use 6-digit hex like \'FF3399\')',
			'`pptx.theme`: `bodyFontFace` should be text, not 12. Using "Calibri"',
		])
		await assert.rejects(theme('dark'), /`pptx\.theme`: It should be an object such as/)
	})
})
