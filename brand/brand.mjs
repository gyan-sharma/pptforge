/**
 * Reads brand.json and turns it into what a deck needs: colours, fonts, logos and two slide masters.
 * Decks import this file instead of typing a colour, so changing brand.json rebrands every deck.
 *
 *   import PPTForge from 'pptforge'
 *   import { loadBrand, applyBrand } from './brand/brand.mjs'
 *   const brand = await loadBrand()
 *   const pptx = new PPTForge()
 *   applyBrand(pptx, brand)
 *   pptx.addSlide({ masterName: 'BRAND_COVER', title: 'Hello' })
 *   pptx.addSlide({ masterName: 'BRAND_CONTENT', title: 'One message per slide' })
 */
import { readFile } from 'node:fs/promises'
import { dirname, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const HERE = dirname(fileURLToPath(import.meta.url))

/** @returns {Promise<object>} the brand, with `dir` (absolute) and `path(name)` for a logo file */
export async function loadBrand (dir = HERE) {
	const brand = JSON.parse(await readFile(resolve(dir, 'brand.json'), 'utf8'))
	const color = (name) => {
		const value = brand.colors[name]
		if (!/^[0-9A-Fa-f]{6}$/.test(value ?? '')) throw new Error(`brand.json: colors.${name} must be a 6-digit hex value like '0F766E', not ${JSON.stringify(value)}`)
		return value.toUpperCase()
	}
	for (const name of Object.keys(brand.colors)) color(name)
	return { ...brand, dir: resolve(dir), color, series: brand.chartSeries.map(color), logo: (name) => resolve(dir, brand.logos[name]) }
}

/** Sets theme and layout, and defines the masters BRAND_CONTENT (light) and BRAND_COVER (deep background, for the cover and the last slide) */
export function applyBrand (pptx, brand) {
	const { color } = brand
	pptx.layout = 'LAYOUT_WIDE' // 13.33 x 7.5 inches. Set before adding anything
	pptx.title = brand.name
	pptx.theme = {
		headFontFace: brand.fonts.heading,
		bodyFontFace: brand.fonts.body,
		colors: {
			dark1: color('ink'), light1: color('background'), dark2: color('deep'), light2: color('tint'),
			accent1: color('primary'), accent2: color('secondary'), accent3: color('tertiary'), accent4: color('deep'), accent5: color('muted'), accent6: color('positive'),
			hyperlink: color('primary'), followedHyperlink: color('deep'),
		},
	}
	const logoH = 0.45
	const logoW = logoH * brand.logos.aspect
	pptx.defineSlideMaster({
		title: 'BRAND_CONTENT',
		background: { color: color('background') },
		objects: [
			{ image: { path: brand.logo('onLight'), x: 13.33 - 0.8 - logoW, y: 0.4, w: logoW, h: logoH } },
			{ placeholder: { options: { name: 'title', type: 'title', x: 0.8, y: 0.5, w: 9.6, h: 0.9, fontFace: brand.fonts.heading, fontSize: 28, bold: true, color: color('ink'), align: 'left', valign: 'middle', margin: 0, fit: 'shrink' }, text: 'Title' } },
		],
		slideNumber: { x: 11.9, y: 6.95, w: 0.6, h: 0.3, fontFace: brand.fonts.body, fontSize: 10, color: color('muted'), align: 'right' },
	})
	pptx.defineSlideMaster({
		title: 'BRAND_COVER',
		background: { color: color('deep') },
		objects: [
			{ image: { path: brand.logo('onDark'), x: 0.8, y: 0.6, w: logoW * 1.3, h: logoH * 1.3 } },
			{ placeholder: { options: { name: 'title', type: 'title', x: 0.8, y: 2.4, w: 11.7, h: 1.6, fontFace: brand.fonts.heading, fontSize: 44, bold: true, color: color('onDark'), align: 'left', valign: 'middle', margin: 0, fit: 'shrink' }, text: 'Title' } },
		],
	})
	return pptx
}
