import assert from 'node:assert/strict'
import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import http from 'node:http'
import os from 'node:os'
import path from 'node:path'
import { after, before, describe, it } from 'node:test'
import { pathToFileURL } from 'node:url'
import { collectWarnings, PNG, PPTForge, SVG, SVG_TEXT, exportDeck } from './helpers.mjs'

const PNG_BYTES = Buffer.from(PNG.split(',')[1], 'base64')

describe('media', () => {
	let server
	let origin
	let requests
	let tmp
	const closed = []
	/** Number of slow requests which are being answered, and the most there were at the same time */
	const slow = { now: 0, most: 0 }

	before(async () => {
		tmp = await mkdtemp(path.join(os.tmpdir(), 'pptforge-'))
		server = http.createServer((req, res) => {
			requests.push(req.url)
			if (req.url.startsWith('/redirect')) res.writeHead(302, { location: '/image.png' }).end()
			else if (req.url.startsWith('/missing')) res.writeHead(404).end('Not found')
			else if (req.url.startsWith('/endless')) {
				// An error page which never ends
				res.writeHead(500)
				const timer = setInterval(() => res.write('Sorry. '), 20)
				req.on('close', () => {
					clearInterval(timer)
					closed.push(req.url)
				})
			}
			else if (req.url.startsWith('/trickle')) {
				// A file which arrives, but never all of it
				res.writeHead(200)
				const timer = setInterval(() => res.write('\0'), 20)
				req.on('close', () => {
					clearInterval(timer)
					closed.push(req.url)
				})
			}
			else if (req.url.startsWith('/slow')) {
				slow.most = Math.max(slow.most, ++slow.now)
				setTimeout(() => {
					slow.now--
					res.end(PNG_BYTES)
				}, 40)
			}
			else res.end(PNG_BYTES)
		})
		await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve))
		origin = `http://127.0.0.1:${server.address().port}`
	})
	after(async () => {
		server.close()
		await rm(tmp, { recursive: true })
	})

	const deckWithImage = (path) => {
		requests = []
		const pptx = new PPTForge()
		pptx.addSlide().addImage({ path })
		return pptx
	}

	it('loads local files and file URLs', async () => {
		const file = path.join(tmp, 'Photo.PNG')
		await writeFile(file, PNG_BYTES)
		for (const src of [file, pathToFileURL(file).href]) {
			const deck = await exportDeck(deckWithImage(src))
			assert.deepEqual(await deck.bytes('ppt/media/image1.png'), PNG_BYTES)
		}
	})

	it('loads http images, following redirects', async () => {
		for (const url of ['/image.png?size=1#top', '/redirect.png', '/no-extension']) {
			const deck = await exportDeck(deckWithImage(origin + url))
			assert.deepEqual(await deck.bytes('ppt/media/image1.png'), PNG_BYTES)
		}
	})

	it('only requests an image used on many slides once', async () => {
		const pptx = deckWithImage(`${origin}/logo.png`)
		for (let idx = 0; idx < 3; idx++) pptx.addSlide().addImage({ path: `${origin}/logo.png` })
		await exportDeck(pptx)
		assert.deepEqual(requests, ['/logo.png'])
		assert.equal((await exportDeck(pptx)).names.filter((name) => name.startsWith('ppt/media/')).length, 1)
	})

	it('rejects when media cannot be loaded', async () => {
		await assert.rejects(deckWithImage(`${origin}/missing.png`).write(), /missing\.png" \(HTTP 404/)
		await assert.rejects(deckWithImage(path.join(tmp, 'missing.png')).write(), /ENOENT/)
		await assert.rejects(deckWithImage('http://127.0.0.1:1/image.png').write(), /Unable to load media/)
	})

	it('stops a download which is of no use', async () => {
		await assert.rejects(deckWithImage(`${origin}/endless.png`).write(), /endless\.png" \(HTTP 500/)
		// The server sees that nobody is listening anymore
		for (let tries = 0; tries < 50 && closed.length === 0; tries++) await new Promise((resolve) => setTimeout(resolve, 20))
		assert.deepEqual(closed, ['/endless.png'])
	})

	it('loads a few files at a time, and stops when one of them cannot be used', async () => {
		const many = new PPTForge()
		for (let idx = 0; idx < 20; idx++) many.addSlide().addImage({ path: `${origin}/slow-${idx}.png` })
		await many.write()
		assert.ok(slow.most > 1 && slow.most <= 6, `${slow.most} at the same time`)

		closed.length = 0
		const pptx = new PPTForge()
		pptx.addSlide().addImage({ path: `${origin}/trickle.png` }).addImage({ path: `${origin}/missing.png` })
		await assert.rejects(pptx.write(), /missing\.png" \(HTTP 404/)
		for (let tries = 0; tries < 50 && closed.length === 0; tries++) await new Promise((resolve) => setTimeout(resolve, 20))
		assert.deepEqual(closed, ['/trickle.png'])
	})

	it('only reads files which are images, audio or video, whatever they are called', async () => {
		const files = {
			// Text of two bytes per character, a database, the settings of a process, and text which starts like an image does
			'notes.png': Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from('SECRET=1\n', 'utf16le')]),
			'app.png': Buffer.concat([Buffer.from('SQLite format 3\0'), Buffer.alloc(84), Buffer.from('SECRET=1')]),
			'environ.png': Buffer.from('PATH=/usr/bin\0SECRET=1\0'),
			'upload.gif': Buffer.from('GIF89a SECRET=1\n'),
		}
		for (const [name, content] of Object.entries(files)) {
			const file = path.join(tmp, name)
			await writeFile(file, content)
			// NOTE: The error does not repeat what the file says
			await assert.rejects(deckWithImage(file).write(), (error) => /^Unable to use media: ".*" is not an image/.test(error.message) && !error.message.includes('SECRET'), name)
			const video = new PPTForge()
			video.addSlide().addMedia({ type: 'video', extn: 'mp4', path: file })
			await assert.rejects(video.write(), /is not audio or video/, name)
			// The same goes for what `loadMedia` returns
			const loaded = deckWithImage('anything.png')
			loaded.loadMedia = () => content
			await assert.rejects(loaded.write(), /is not an image/, name)
		}
		// A folder, a pipe or a device is not read at all
		await assert.rejects(deckWithImage(tmp).write(), /\(it is not a file\)$/)
	})

	it('recognizes the common kinds of audio and video', async () => {
		const starts = {
			'a.mp4': '\0\0\0\x18ftypmp42', 'a.mov': '\0\0\0\x08wide\0\0\0\0mdat', 'a.m4a': '\0\0\0\x20ftypM4A ', 'a.mp3': 'ID3\x03\0\0\0', 'b.mp3': '\xff\xfb\x90\x64\0', 'a.aac': '\xff\xf1\x50\x80\x02\x1f',
			'a.wav': 'RIFF\x24\0\0\0WAVEfmt ', 'a.avi': 'RIFF\x24\0\0\0AVI LIST', 'a.ogg': 'OggS\0\x02', 'a.webm': '\x1a\x45\xdf\xa3\x01', 'a.wmv': '\x30\x26\xb2\x75\x8e\x66\xcf\x11\xa6\xd9\0\xaa', 'a.mpg': '\0\0\x01\xba\x44',
			'a.flac': 'fLaC\0\0\0\x22', 'a.aif': 'FORM\0\0\0\x10AIFF', 'a.mid': 'MThd\0\0\0\x06',
		}
		const pptx = new PPTForge()
		const slide = pptx.addSlide()
		for (const [name, start] of Object.entries(starts)) {
			await writeFile(path.join(tmp, name), Buffer.from(start, 'latin1'))
			slide.addMedia({ type: /\.(mp4|mov|avi|webm|wmv|mpg)$/.test(name) ? 'video' : 'audio', path: path.join(tmp, name) })
		}
		const deck = await exportDeck(pptx)
		assert.equal(deck.names.filter((name) => name.startsWith('ppt/media/media')).length, Object.keys(starts).length)
	})

	it('leaves it to the caller what to give as `data`', async (t) => {
		const warnings = collectWarnings(t)
		const pptx = new PPTForge()
		pptx.addSlide()
			.addImage({ data: `data:image/ico;base64,${btoa('\0\0\x01\0\x01\0')}`, x: 1, y: 1, w: 1, h: 1 })
			.addMedia({ type: 'audio', data: `data:audio/ogg;base64,${btoa('\0\x01\x02\x03')}` })
		const deck = await exportDeck(pptx)
		assert.deepEqual(deck.names.filter((name) => name.startsWith('ppt/media/')).sort(), ['ppt/media/image1.ico', 'ppt/media/image3.png', 'ppt/media/media2.ogg'])
		assert.deepEqual(warnings, ['"data:image/ico;base64,AAABAAEA..." is not an image of a kind which is recognized (PNG, JPEG, GIF, SVG, WebP, BMP, TIFF, EMF or WMF), so PowerPoint may not show it'])
	})

	it('does not spend long on files which are made to be slow to read', async () => {
		// 20,000 notes of a camera which all lead to the same long list, which does not say how to hold the photo
		const count = 20000
		const list = Buffer.alloc(2 + 65535 * 12)
		list.writeUInt16BE(65535, 0)
		const listAt = 2 + count * 18 + 13
		const notes = Array.from({ length: count }, (_, idx) => {
			const note = Buffer.from([0xff, 0xe1, 0, 16, 0x45, 0x78, 0x69, 0x66, 0, 0, 0x4d, 0x4d, 0, 42, 0, 0, 0, 0])
			note.writeUInt32BE(listAt - (2 + idx * 18 + 10), 14)
			return note
		})
		const jpeg = Buffer.concat([Buffer.from([0xff, 0xd8]), ...notes, Buffer.from([0xff, 0xc0, 0, 11, 8, 0, 1, 0, 2, 1, 1, 0x11, 0]), list, Buffer.from([0xff, 0xd9])])
		// A million declarations before the image starts
		const svg = path.join(tmp, 'slow.svg')
		await writeFile(svg, `${'<!a>'.repeat(1000000)}${SVG_TEXT}`)

		const start = performance.now()
		const pptx = new PPTForge()
		pptx.addSlide().addImage({ data: `data:image/jpeg;base64,${jpeg.toString('base64')}`, w: 2 })
		assert.match((await exportDeck(pptx)).slide(), /cx="1828800" cy="914400"/)
		await assert.rejects(deckWithImage(svg).write(), /is not an image/)
		assert.ok(performance.now() - start < 3000, `${Math.round(performance.now() - start)} ms`)
	})

	it('does not believe a file which says that it is larger than an image can be', async () => {
		const png = Buffer.from(PNG_BYTES)
		png.writeUInt32BE(1, 16)
		png.writeUInt32BE(4294967295, 20)
		const pptx = new PPTForge()
		pptx.addSlide().addImage({ data: `data:image/png;base64,${png.toString('base64')}`, x: 1, y: 1, w: 2 })
		const [, height] = /<a:ext cx="(\d+)" cy="(\d+)"/.exec((await exportDeck(pptx)).slide()).slice(1).map(Number)
		assert.ok(height <= 1828800 * 4, String(height))
	})

	it('adds a PNG fallback to SVG images', async () => {
		const file = path.join(tmp, 'image.svg')
		await writeFile(file, SVG_TEXT)
		const deck = await exportDeck(deckWithImage(file))
		assert.equal((await deck.bytes('ppt/media/image1.png')).subarray(1, 4).toString(), 'PNG')
		assert.equal((await deck.bytes('ppt/media/image1.svg')).toString(), SVG_TEXT)
	})

	it('accepts base64 and URL-encoded data', async () => {
		const pptx = new PPTForge()
		const slide = pptx.addSlide()
		for (const data of [SVG, SVG.replace('data:', ''), `data:image/svg+xml;utf8,${encodeURIComponent(SVG_TEXT)}`, `data:image/svg+xml,${encodeURIComponent(SVG_TEXT)}`]) slide.addImage({ data })
		const deck = await exportDeck(pptx)
		for (const name of deck.names.filter((name) => name.endsWith('.svg'))) assert.equal((await deck.bytes(name)).toString(), SVG_TEXT)
		assert.throws(() => slide.addImage({ data: 'iVBORw0KGgo=' }), /should be a data URL/)
		assert.throws(() => slide.addImage({}), /requires either `path` or `data`/)
	})

	it('keeps the proportions of images', async () => {
		const size = async (options) => {
			const pptx = new PPTForge()
			pptx.addSlide().addImage({ data: SVG, ...options }) // 20 x 10 pixels
			const [, w, h] = (await exportDeck(pptx)).slide().match(/<p:pic>.*<a:ext cx="(\d+)" cy="(\d+)"/)
			return [w / 914400, h / 914400]
		}
		assert.deepEqual(await size({ w: 4 }), [4, 2])
		assert.deepEqual(await size({ h: 4 }), [8, 4])
		assert.deepEqual(await size({ w: 3, h: 3 }), [3, 3])
		assert.deepEqual(await size({ w: 3, h: 3, sizing: { type: 'contain' } }), [3, 1.5])
	})

	it('supports adding the same audio/video more than once', async () => {
		const pptx = new PPTForge()
		const slide = pptx.addSlide()
		const file = path.join(tmp, 'clip.mp4')
		await writeFile(file, Buffer.from([0, 0, 0, 24, ...Buffer.from('ftypmp42')]))
		for (let idx = 0; idx < 2; idx++) {
			slide.addMedia({ type: 'online', link: 'https://example.com/embed/1' })
			slide.addMedia({ type: 'video', path: file })
		}
		const rels = (await exportDeck(pptx)).read('ppt/slides/_rels/slide1.xml.rels')
		assert.equal(rels.match(/relationships\/video"/g).length, 4)
		assert.equal(rels.match(/relationships\/media"/g).length, 2)
		assert.equal(rels.match(/TargetMode="External"/g).length, 2)
	})

	it('recognizes images by their content, instead of their name', async () => {
		const pptx = new PPTForge()
		pptx.addSlide().addImage({ data: `data:image/png;base64,${btoa('\xff\xd8\xff\xc0\x00\x11\x08\x00\x0a\x00\x14')}`, w: 2 })
		const deck = await exportDeck(pptx)
		assert.ok(deck.names.includes('ppt/media/image1.jpeg'))
		assert.match(deck.slide(), /cx="1828800" cy="914400"/)
	})

	it('declares content types of media only used by a master', async () => {
		const pptx = new PPTForge()
		pptx.defineSlideMaster({ title: 'MAIN', background: { data: `data:image/webp;base64,${btoa('RIFF\0\0\0\0WEBPVP8 ')}` } })
		pptx.addSlide({ masterName: 'MAIN' })
		assert.match((await exportDeck(pptx)).read('[Content_Types].xml'), /Extension="webp" ContentType="image\/webp"/)
	})
})
