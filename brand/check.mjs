/**
 * Checks brand.json: every colour is a hex value, the logo files exist and have the aspect which brand.json says (or decks squash them),
 * each text pair in `textPairs` has enough contrast, and every chart series is visible against the background (3:1, WCAG for graphics).
 * Usage: node brand/check.mjs [brand folder]      or      npx pptforge brand-check [brand folder]
 * Exit code 1 when something is wrong, so it can run in CI.
 */
import { access, readFile } from 'node:fs/promises'
import { dirname, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const dir = resolve(process.argv[2] ?? dirname(fileURLToPath(import.meta.url)))
const stop = (message) => { console.error(message); process.exit(1) }
const isObject = (value) => typeof value === 'object' && value !== null && !Array.isArray(value)
const source = await readFile(resolve(dir, 'brand.json'), 'utf8').catch(() => stop(`${resolve(dir, 'brand.json')} does not exist. Create a brand folder with: npx pptforge init`))
let brand
try { brand = JSON.parse(source) } catch (error) { stop(`${resolve(dir, 'brand.json')} is not valid JSON: ${error.message}`) }
if (!isObject(brand)) stop(`${resolve(dir, 'brand.json')} has to be an object with colors, fonts and logos`)
for (const key of ['colors', 'logos']) if (!isObject(brand[key])) stop(`${resolve(dir, 'brand.json')} has no "${key}". Compare it with the brand.json which npx pptforge init creates`)
const problems = []
const isHex = (value) => typeof value === 'string' && /^[0-9A-Fa-f]{6}$/.test(value)

const channel = (hex, at) => {
	const value = parseInt(hex.slice(at, at + 2), 16) / 255
	return value <= 0.03928 ? value / 12.92 : ((value + 0.055) / 1.055) ** 2.4
}
const luminance = (hex) => 0.2126 * channel(hex, 0) + 0.7152 * channel(hex, 2) + 0.0722 * channel(hex, 4)
const contrast = (a, b) => {
	const [high, low] = [luminance(a), luminance(b)].sort((x, y) => y - x)
	return (high + 0.05) / (low + 0.05)
}

for (const [name, value] of Object.entries(brand.colors)) {
	if (!isHex(value)) problems.push(`colors.${name} is ${JSON.stringify(value)}, use 6 hex digits like '0F766E' (no #)`)
}
for (const name of brand.chartSeries ?? []) if (!(name in brand.colors)) problems.push(`chartSeries names '${name}', which is not in colors`)

console.log(`Brand: ${brand.name}\n`)
console.log('Text pairs (foreground on background):')
for (const [fg, bg, min = 4.5] of brand.textPairs ?? []) {
	if (!brand.colors[fg] || !brand.colors[bg]) { problems.push(`textPairs uses '${fg}' on '${bg}', and one is not in colors`); continue }
	// A colour which is not a hex value is a problem already, and has no contrast to measure
	if (!isHex(brand.colors[fg]) || !isHex(brand.colors[bg])) continue
	const ratio = contrast(brand.colors[fg], brand.colors[bg])
	const ok = ratio >= min
	console.log(`  ${ok ? 'ok  ' : 'FAIL'} ${fg} on ${bg}: ${ratio.toFixed(2)}:1 (needs ${min}:1)`)
	if (!ok) problems.push(`${fg} on ${bg} is ${ratio.toFixed(2)}:1, needs ${min}:1. Darken or lighten one of them`)
}
if (!(brand.textPairs ?? []).length) problems.push('textPairs is empty: list every text colour and background that decks use together')

console.log('\nChart series (against the background):')
for (const name of brand.chartSeries ?? []) {
	if (!isHex(brand.colors[name]) || !isHex(brand.colors.background)) continue
	const ratio = contrast(brand.colors[name], brand.colors.background)
	console.log(`  ${ratio >= 3 ? 'ok  ' : 'FAIL'} ${name}: ${ratio.toFixed(2)}:1 (needs 3:1)`)
	if (ratio < 3) problems.push(`chartSeries '${name}' is ${ratio.toFixed(2)}:1 on the background, needs 3:1. Take a darker color for a chart series, and keep this one for fills`)
}

/** Width divided by height of a logo, from the file itself: the viewBox or size of an SVG, or the header of a PNG */
const aspectOf = (bytes) => {
	if (bytes[0] === 0x89 && bytes[1] === 0x50) return bytes.readUInt32BE(16) / bytes.readUInt32BE(20)
	const text = bytes.toString('utf8', 0, 4000)
	const box = /viewBox\s*=\s*["']\s*[-\d.]+[ ,]+[-\d.]+[ ,]+([\d.]+)[ ,]+([\d.]+)/.exec(text)
	if (box) return Number(box[1]) / Number(box[2])
	const [w, h] = [/<svg[^>]*\swidth\s*=\s*["']([\d.]+)/.exec(text)?.[1], /<svg[^>]*\sheight\s*=\s*["']([\d.]+)/.exec(text)?.[1]]
	return w && h ? Number(w) / Number(h) : undefined
}

console.log('\nLogos:')
for (const [key, file] of Object.entries(brand.logos)) {
	if (key.startsWith('$') || typeof file !== 'string') continue
	try { await access(resolve(dir, file)) } catch { problems.push(`logos.${key} points to ${file}, which does not exist`); continue }
	// Only the horizontal logos have the aspect of brand.json. The icon is square
	const found = aspectOf(await readFile(resolve(dir, file)))
	const expected = key === 'icon' ? 1 : brand.logos.aspect
	if (found !== undefined && expected > 0 && Math.abs(found / expected - 1) > 0.03) {
		problems.push(`logos.${key} (${file}) is ${found.toFixed(2)} times as wide as it is high, but ${key === 'icon' ? 'an icon is square' : `logos.aspect says ${expected}`}. Decks would squash it: ${key === 'icon' ? 'use a square icon' : `set logos.aspect to ${found.toFixed(2)}`}`)
		console.log(`  FAIL ${key}: ${file} (aspect ${found.toFixed(2)})`)
	} else console.log(`  ok   ${key}: ${file}${found === undefined ? ' (aspect not found in the file)' : ''}`)
}
if (!(brand.logos.aspect > 0)) problems.push('logos.aspect must be the width divided by the height of the horizontal logo')
if (typeof brand.logos.onLight === 'string' && /YOUR LOGO/.test(await readFile(resolve(dir, brand.logos.onLight), 'utf8').catch(() => ''))) console.log('\nNote: the logos are still the dummy ones. Replace the files in logos/ with your own.')
if (brand.name === 'Your Company') console.log('Note: brand.json is still the dummy brand. Put your own colours, fonts and logos there.')

if (problems.length > 0) {
	console.error(`\n${problems.length} problem${problems.length === 1 ? '' : 's'}:\n${problems.map(problem => `  - ${problem}`).join('\n')}`)
	process.exit(1)
}
console.log('\nBrand is valid.')
