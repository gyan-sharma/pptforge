import assert from 'node:assert/strict'
import { spawnSync } from 'node:child_process'
import { cp, mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import path from 'node:path'
import { describe, it } from 'node:test'
import { fileURLToPath } from 'node:url'
import { applyBrand, loadBrand } from '../brand/brand.mjs'
import { exportDeck, PPTForge } from './helpers.mjs'

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..')
const run = (...args) => spawnSync(process.execPath, [path.join(root, 'bin/pptforge.mjs'), ...args], { encoding: 'utf8' })

describe('font weight', () => {
	const faces = async (options) => {
		const pptx = new PPTForge()
		pptx.addSlide().addText('Text', { x: 1, y: 1, w: 3, h: 1, ...options })
		const slide = (await exportDeck(pptx)).slide()
		return { faces: [...new Set([...slide.matchAll(/<a:latin typeface="([^"]*)"/g)].map(match => match[1]))], bold: /<a:rPr[^>]* b="1"/.test(slide), notBold: /<a:rPr[^>]* b="0"/.test(slide) }
	}

	it('names the face of the weight, as fonts do', async () => {
		assert.deepEqual((await faces({ fontFace: 'Figtree', fontWeight: 600 })).faces, ['Figtree SemiBold'])
		assert.deepEqual((await faces({ fontFace: 'Figtree', fontWeight: 300 })).faces, ['Figtree Light'])
		assert.deepEqual((await faces({ fontFace: 'Figtree', fontWeight: 900 })).faces, ['Figtree Black'])
	})

	it('uses bold for 700 and the regular face for 400', async () => {
		assert.deepEqual(await faces({ fontFace: 'Figtree', fontWeight: 700 }), { faces: ['Figtree'], bold: true, notBold: false })
		assert.deepEqual(await faces({ fontFace: 'Figtree', fontWeight: 400, bold: true }), { faces: ['Figtree'], bold: false, notBold: true })
	})

	it('warns about weights which cannot be used', async () => {
		const warnings = []
		const pptx = new PPTForge()
		pptx.onWarning = (message) => warnings.push(message)
		pptx.addSlide().addText('a', { x: 1, y: 1, w: 3, h: 1, fontWeight: 600 }).addText('b', { x: 1, y: 2, w: 3, h: 1, fontFace: 'Arial', fontWeight: 650 })
		await exportDeck(pptx)
		assert.equal(warnings.length, 2)
		assert.match(warnings[0], /needs a `fontFace`/)
		assert.match(warnings[1], /Use 100, 200/)
	})
})

describe('chart axes', () => {
	it('follow the text color of the theme', async () => {
		const pptx = new PPTForge()
		pptx.theme = { colors: { dark1: '102A43' } }
		pptx.addSlide().addChart('bar', [{ name: 'a', labels: ['x', 'y'], values: [1, 2] }], { x: 1, y: 1, w: 5, h: 3 })
		const deck = await exportDeck(pptx)
		const chart = deck.names.find(name => /charts\/chart\d+\.xml$/.test(name))
		assert.doesNotMatch(deck.read(chart), /888888/)
		assert.match(deck.read(chart), /<a:schemeClr val="tx1"><a:lumMod val="50000"\/><a:lumOff val="50000"\/>/)
	})
})

describe('brand folder', () => {
	it('builds a deck which passes both checks', async () => {
		const brand = await loadBrand()
		const pptx = new PPTForge()
		applyBrand(pptx, brand)
		pptx.addSlide({ masterName: 'BRAND_COVER', title: 'Cover' })
		pptx.addSlide({ masterName: 'BRAND_CONTENT', title: 'Content' }).addText('Body', { x: 0.8, y: 1.7, w: 6, h: 1, fontSize: 18, color: brand.color('ink') })
		assert.deepEqual(pptx.checkLayout(), [])
		assert.deepEqual(pptx.checkAccessibility().filter(({ severity }) => severity === 'warning'), [])
		await exportDeck(pptx)
	})

	it('explains a colour which is not a hex value', async () => {
		const dir = await mkdtemp(path.join(tmpdir(), 'brand-'))
		await cp(path.join(root, 'brand'), dir, { recursive: true })
		const file = path.join(dir, 'brand.json')
		await writeFile(file, (await readFile(file, 'utf8')).replace('"0F766E"', '"#0F766E"'))
		await assert.rejects(() => loadBrand(dir), /colors\.primary must be a 6-digit hex value/)
	})

	it('is checked by `npx pptforge brand-check`, which fails on poor contrast', async () => {
		assert.equal(run('brand-check').status, 0)
		const dir = await mkdtemp(path.join(tmpdir(), 'brand-'))
		await cp(path.join(root, 'brand'), dir, { recursive: true })
		const file = path.join(dir, 'brand.json')
		await writeFile(file, (await readFile(file, 'utf8')).replace('"muted": "52606D"', '"muted": "C0C8D0"'))
		const result = run('brand-check', dir)
		assert.equal(result.status, 1)
		assert.match(result.stderr, /muted on background is 1\.\d+:1, needs 4\.5:1/)
	})

	it('fails when a logo does not have the aspect which brand.json says, or a chart series cannot be seen', async () => {
		const edit = async (replace) => {
			const dir = await mkdtemp(path.join(tmpdir(), 'brand-'))
			await cp(path.join(root, 'brand'), dir, { recursive: true })
			const file = path.join(dir, 'brand.json')
			await writeFile(file, replace(await readFile(file, 'utf8')))
			return run('brand-check', dir)
		}
		const squashed = await edit((json) => json.replace('"aspect": 4', '"aspect": 3'))
		assert.equal(squashed.status, 1)
		assert.match(squashed.stderr, /logos\.onLight .* is 4\.00 times as wide as it is high, but logos\.aspect says 3/)
		const faint = await edit((json) => json.replace('"chartSeries": ["primary"', '"chartSeries": ["tertiary", "primary"'))
		assert.equal(faint.status, 1)
		assert.match(faint.stderr, /chartSeries 'tertiary' is 1\.\d+:1 on the background, needs 3:1/)
	})

	it('is copied by `npx pptforge init`, never over an existing folder', async () => {
		const dir = path.join(await mkdtemp(path.join(tmpdir(), 'init-')), 'my-brand')
		assert.equal(run('init', dir).status, 0)
		assert.equal(run('brand-check', dir).status, 0)
		const again = run('init', dir)
		assert.equal(again.status, 1)
		assert.match(again.stderr, /exists already/)
	})
})
