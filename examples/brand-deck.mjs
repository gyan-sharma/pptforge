/**
 * A deck which takes every colour, font and logo from the brand folder. Change brand/brand.json and the deck follows.
 *
 * Usage: `node examples/brand-deck.mjs`
 * Output: `examples/brand-deck.pptx`
 */
import { fileURLToPath } from 'node:url'
import PPTForge from '../dist/pptforge.mjs' // in your own project: import PPTForge from 'pptforge'
import { applyBrand, loadBrand } from '../brand/brand.mjs'

const brand = await loadBrand()
const { color, fonts } = brand
const pptx = new PPTForge()
pptx.onWarning = (message) => { throw new Error(message) } // stop at the first mistake
applyBrand(pptx, brand)

pptx.addSlide({ masterName: 'BRAND_COVER', title: 'A deck which follows your brand' })
	.addText('Colours, fonts and logos come from brand/brand.json', { x: 0.8, y: 4.2, w: 11.7, h: 0.6, fontFace: fonts.body, fontSize: 20, color: color('onDark'), margin: 0 })

const points = pptx.addSlide({ masterName: 'BRAND_CONTENT', title: 'Change brand.json once and every deck follows' })
points.addText(
	[
		{ text: 'Colours are roles such as primary and ink, never typed hex values', options: { bullet: true, breakLine: true } },
		{ text: 'Logos are the files in brand/logos, used unaltered', options: { bullet: true, breakLine: true } },
		{ text: 'npx pptforge brand-check tests the contrast of every text pair', options: { bullet: true } },
	],
	{ x: 0.8, y: 1.7, w: 6.4, h: 3, fontFace: fonts.body, fontSize: 18, color: color('ink'), valign: 'top', margin: 0, paraSpaceAfter: 10 },
)
points.addText('One brand file', { x: 7.8, y: 1.7, w: 4.7, h: 0.6, fontFace: fonts.heading, bold: true, fontSize: 20, color: color('primary'), margin: 0 })
points.addText('Fonts, colours, logos and the order of chart series live in brand/brand.json.', { x: 7.8, y: 2.4, w: 4.7, h: 1.2, fontFace: fonts.body, fontSize: 16, color: color('muted'), valign: 'top', margin: 0 })

const growth = pptx.addSlide({ masterName: 'BRAND_CONTENT', title: 'Chart series follow the brand order' })
const labels = ['Q1', 'Q2', 'Q3', 'Q4']
growth.addChart('bar', [
	{ name: 'North', labels, values: [12, 15, 19, 24] },
	{ name: 'South', labels, values: [8, 11, 12, 17] },
], { x: 0.8, y: 1.6, w: 11.7, h: 5, chartColors: brand.series, showLegend: true, legendPos: 'b', showValue: true, valAxisHidden: true, valGridLine: { style: 'none' }, catAxisLabelFontFace: fonts.body, catAxisLabelFontSize: 14, dataLabelFontSize: 12, catAxisLineColor: color('line'), altText: 'Bar chart of two regions, growing every quarter' })

const table = pptx.addSlide({ masterName: 'BRAND_CONTENT', title: 'Tables use the same roles' })
const head = (text) => ({ text, options: { bold: true, color: color('onDark'), fill: { color: color('deep') } } })
table.addTable([[head('Region'), head('2025'), head('2026')], ['North', '12', '24'], ['South', '8', '17']],
	{ x: 0.8, y: 1.7, w: 11.7, colW: [5.7, 3, 3], rowH: 0.5, headerRow: true, fontFace: fonts.body, fontSize: 14, color: color('ink'), valign: 'middle', border: { pt: 0.75, color: color('line') }, altText: 'Sales by region' })

const issues = [...pptx.checkLayout(), ...pptx.checkAccessibility()]
if (issues.length > 0) console.table(issues)

export async function createBrandDeck (fileName = fileURLToPath(new URL('brand-deck.pptx', import.meta.url))) {
	await pptx.writeFile({ fileName })
	return issues
}
if (process.argv[1] === fileURLToPath(import.meta.url)) console.log('Created', fileURLToPath(new URL('brand-deck.pptx', import.meta.url)), await createBrandDeck().then(found => `with ${found.length} issues`))
