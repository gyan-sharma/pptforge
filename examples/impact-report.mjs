/**
 * Creates the sustainability report of a made-up food company as an infographic deck.
 * The rings, pictograms, charts and the table are computed from a few numbers at the top,
 * and the landscape on the cover is drawn with shapes, so there is not a single picture in the file
 *
 * Usage: `node examples/impact-report.mjs`
 * Output: `examples/impact-report.pptx`
 */
import { fileURLToPath } from 'node:url'
import PPTForge from '../dist/pptforge.mjs' // in your own project: import PPTForge from 'pptforge'
import { addIcon } from './icons.mjs'

// Stop at the first mistake, such as an option which does not exist
PPTForge.onWarning = (message) => { throw new Error(message) }

const PAPER = 'F6F8F2'
const WHITE = 'FFFFFF'
const INK = '1B2E24'
const MUTED = '5B6B61'
const LINE = 'D9E2D5'
const GREEN = '2F855A'
const BLUE = '2B6CB0'
const GOLD = 'C2850C'
const GREEN_TINT = 'DDEEDF'
const BLUE_TINT = 'DCE8F5'
const GOLD_TINT = 'F5E8C8'
const SUN = 'F2B84B' // sun and sky are only used in the drawing on the cover
const SKY = 'CFE6F2'
const SERIF = 'Georgia'
const SANS = 'Arial'
const [WIDTH, HEIGHT] = [13.333, 7.5]

// ---------------------------------------------------------------- The numbers of the report

const YEARS = [2021, 2022, 2023, 2024, 2025, 2026]
/** Thousand tonnes of CO2e in each of the `YEARS` */
const EMISSIONS = [
	{ name: 'Scope 1 (own sites)', values: [64, 62, 60, 57, 55, 52] },
	{ name: 'Scope 2 (purchased energy)', values: [86, 78, 64, 49, 34, 22] },
	{ name: 'Scope 3 (supply chain)', values: [260, 254, 246, 236, 224, 210] },
]
/** Our own icon for wind, as the others come from icons.mjs: path data in a square of 24, like theirs */
const WIND = 'M12 12V21.5M9 21.5H15M12 8.5A1.5 1.5 0 1 0 12 11.5A1.5 1.5 0 1 0 12 8.5ZM12 8.5V2.5M10.7 10.75L5.5 13.75M13.3 10.75L18.5 13.75'
/** Percent of the electricity used in 2026 */
const ELECTRICITY = [
	{ name: 'Solar', icon: 'sun', share: 34, color: GREEN, tint: GREEN_TINT, note: 'Panels on the roofs of all six plants' },
	{ name: 'Wind', icon: WIND, share: 48, color: BLUE, tint: BLUE_TINT, note: 'Two wind farms under 15-year contracts' },
	{ name: 'Grid', icon: 'bolt', share: 18, color: GOLD, tint: GOLD_TINT, note: 'The standard mix, bought for calm nights' },
]
const WATER_REUSED = 71 // percent
const PACKAGING_RECYCLABLE = 91 // percent

const totals = YEARS.map((_, idx) => EMISSIONS.reduce((sum, { values }) => sum + values[idx], 0))
const cut = (values) => Math.round((1 - values.at(-1) / values[0]) * 100)
const renewable = ELECTRICITY[0].share + ELECTRICITY[1].share

/** Percent reached in 2026, the milestone we had planned for 2026, and the target for 2030 */
const GOALS = [
	{ name: 'Renewable electricity', detail: 'of the electricity our plants and offices use', value: renewable, plan: 75, target: 100 },
	{ name: 'Recyclable packaging', detail: 'of our packaging by weight can be recycled', value: PACKAGING_RECYCLABLE, plan: 90, target: 100 },
	{ name: 'Food waste cut', detail: 'less food wasted than in 2020 for each tonne made', value: 37, plan: 35, target: 50 },
	{ name: 'Suppliers audited', detail: 'of our spend is with audited farms and suppliers', value: 64, plan: 70, target: 100 },
	{ name: 'Emissions cut since 2021', value: cut(totals), plan: 28, target: 50 },
]
const onTrack = GOALS.filter(({ value, plan }) => value >= plan).length

// ---------------------------------------------------------------- Drawing with shapes

const SHADOW = { type: 'outer', blur: 12, offset: 3, angle: 90, color: INK, opacity: 0.08 }
const addCard = (target, x, y, w, h) => target.addShape('roundRect', { x, y, w, h, rectRadius: 0.15, fill: { color: WHITE }, shadow: SHADOW, decorative: true })
const addRule = (target, x, y, w) => target.addShape('line', { x, y, w, h: 0, line: { color: LINE, width: 0.75 }, decorative: true })
const addNote = (slide, text) => slide.addText(text, { x: 0.8, y: 6.95, w: 10, h: 0.3, fontFace: SANS, fontSize: 10, color: MUTED, margin: 0 })

/** Progress ring: a light full ring, and on top of it an arc which starts at 12 o'clock and covers `share` (0 to 1) of it */
function addRing (target, x, y, size, share, altText) {
	const ring = { x, y, w: size, h: size, arcThicknessRatio: 0.2, decorative: true }
	target.addGroup((group) => {
		group.addShape('blockArc', { ...ring, angleRange: [270, 269.9], fill: { color: GREEN_TINT } })
		group.addShape('blockArc', { ...ring, angleRange: [270, (270 + Math.min(share, 0.999) * 360) % 360], fill: { color: GREEN } })
	}, { altText })
}

/** Line icon on a round tint. `icon` is a name from icons.mjs, or path data of our own (which has spaces) */
function addChip (target, icon, x, y, size, color, tint) {
	target.addShape('ellipse', { x, y, w: size, h: size, fill: { color: tint }, decorative: true })
	const box = { x: x + size * 0.25, y: y + size * 0.25, size: size * 0.5 }
	if (icon.includes(' ')) target.addShape('custGeom', { svgPath: icon, viewBox: [24, 24], x: box.x, y: box.y, w: box.size, h: box.size, line: { color, width: 1.5 }, decorative: true })
	else addIcon(target, icon, { ...box, color })
}

/** Row of ten icons, of which `count` are filled. The other ones only have an outline on a tint */
function addPictogram (slide, svgPath, count, x, y, color, tint, altText) {
	slide.addGroup((group) => {
		for (let idx = 0; idx < 10; idx++) {
			const look = idx < count ? { fill: { color }, line: { color: WHITE, width: 1.25 } } : { fill: { color: tint }, line: { color, width: 1 } }
			group.addShape('custGeom', { svgPath, viewBox: [24, 24], x: x + idx * 0.72, y, w: 0.6, h: 0.6, decorative: true, ...look })
		}
	}, { altText })
}
const DROP = 'M12 2C12 2 4.5 10.2 4.5 15A7.5 7.5 0 0 0 19.5 15C19.5 10.2 12 2 12 2Z'
const PARCEL = 'M2 4H22V8.5H2ZM3.5 8.5H20.5V21H3.5ZM12 8.5V14'

/** Height of a hill at `x`: a wave through a few heights, which are spread evenly over the width of the slide */
function ridge (heights, x) {
	const position = (x / WIDTH) * (heights.length - 1)
	const idx = Math.min(Math.floor(position), heights.length - 2)
	return heights[idx] + ((heights[idx + 1] - heights[idx]) * (1 - Math.cos(Math.PI * (position - idx)))) / 2
}

/** The same wave as SVG path data. A cubic curve with flat ends is very close to half a cosine wave */
function hillPath (heights) {
	const step = WIDTH / (heights.length - 1)
	const curves = heights.slice(1).map((y, idx) => `C${((idx + 0.36) * step).toFixed(2)} ${heights[idx]} ${((idx + 0.64) * step).toFixed(2)} ${y} ${((idx + 1) * step).toFixed(2)} ${y}`)
	return `M0 ${heights[0]}${curves.join('')}V${HEIGHT}H0Z`
}
const addHill = (target, heights, color) => target.addShape('custGeom', { svgPath: hillPath(heights), viewBox: [WIDTH, HEIGHT], x: 0, y: 0, w: WIDTH, h: HEIGHT, fill: { color }, decorative: true })

/** Both trees are one outline in a square of 100, with the foot of the trunk in the middle of the lower side */
const TREES = { round: 'M46 100V71.8A34 34 0 1 1 54 71.8V100Z', pine: 'M50 0L74 40H62L82 74H55V100H45V74H18L38 40H26Z' }
function addTree (target, heights, kind, x, size, color) {
	const w = kind === 'pine' ? size * 0.6 : size
	target.addShape('custGeom', { svgPath: TREES[kind], viewBox: [100, 100], x: x - w / 2, y: ridge(heights, x) + 0.05 - size, w, h: size, fill: { color }, decorative: true })
}

/** The blade points up from the middle of a square of 100, so turning the shape turns the blade around the hub */
const BLADE = 'M48.4 50Q44 36 49.4 2H50.6Q53.6 30 51.6 50Z'
function addTurbine (target, heights, x, size, turn) {
	const [fill, hub, radius] = [{ color: INK }, ridge(heights, x) + 0.05 - size, size * 0.45]
	target.addShape('custGeom', { svgPath: 'M3.6 0H6.4L10 100H0Z', viewBox: [10, 100], x: x - size * 0.022, y: hub, w: size * 0.044, h: size, fill, decorative: true })
	for (const angle of [0, 120, 240]) target.addShape('custGeom', { svgPath: BLADE, viewBox: [100, 100], x: x - radius, y: hub - radius, w: radius * 2, h: radius * 2, rotate: turn + angle, fill, decorative: true })
	target.addShape('ellipse', { x: x - size * 0.03, y: hub - size * 0.03, w: size * 0.06, h: size * 0.06, fill, decorative: true })
}

// ---------------------------------------------------------------- Presentation and slide masters

const pptx = new PPTForge()
pptx.layout = 'LAYOUT_WIDE' // 13.33 x 7.5 inches
pptx.title = 'Impact report 2026'
pptx.author = 'PPTForge'
pptx.company = 'Fernhill Foods'
pptx.theme = { headFontFace: SERIF, bodyFontFace: SANS, colors: { dark1: INK, accent1: GREEN, accent2: BLUE, accent3: GOLD } }

const title = { name: 'title', type: 'title', x: 0.8, y: 0.5, w: 11.7, h: 0.9, fontFace: SERIF, fontSize: 30, color: INK, align: 'left', valign: 'middle', margin: 0 }
pptx.defineSlideMaster({ title: 'COVER', background: { color: PAPER }, objects: [{ placeholder: { options: { ...title, y: 1.25, w: 7, h: 2.1, fontSize: 60, valign: 'top' }, text: '' } }] })
pptx.defineSlideMaster({ title: 'CONTENT', background: { color: PAPER }, objects: [{ placeholder: { options: title, text: '' } }], slideNumber: { x: 11.9, y: 6.95, w: 0.63, h: 0.3, fontFace: SANS, fontSize: 10, color: MUTED, align: 'right', margin: 0 } })

// ---------------------------------------------------------------- 1: Cover
{
	const slide = pptx.addSlide({ masterName: 'COVER' })
	// From the far hills to the near ones: seven heights each, in greens between the tint and the accent
	const hills = [[5, 4.6, 4.95, 4.45, 4.8, 4.25, 4.6], [5.45, 5.75, 5.3, 5.65, 5.15, 5.5, 5.05], [6.1, 5.8, 6.15, 5.75, 6.05, 5.7, 5.95], [6.45, 6.75, 6.4, 6.7, 6.35, 6.65, 6.3], [7.1, 6.85, 7.15, 6.9, 7.2, 6.85, 7.05]]
	slide.addGroup((group) => {
		group.addShape('rect', { x: 0, y: 1.6, w: WIDTH, h: 4.4, fill: { gradient: { angle: 90, stops: [PAPER, { color: PAPER, position: 25 }, SKY] } }, decorative: true })
		for (const [size, transparency] of [[3.4, 88], [2.5, 76], [1.6, 0]]) group.addShape('ellipse', { x: 7.9 - size / 2, y: 4.3 - size / 2, w: size, h: size, fill: { color: SUN, transparency }, decorative: true })
		addHill(group, hills[0], 'CFE6D2')
		addTurbine(group, hills[0], 9.3, 1.5, 20)
		addTurbine(group, hills[0], 10.6, 1.9, 75)
		addHill(group, hills[1], 'A6CFB1')
		addTurbine(group, hills[1], 12.1, 2.5, 45)
		// The fields: the same hill four times, each a bit lower and in turn lighter and darker
		for (let row = 0; row < 4; row++) addHill(group, hills[2].map((y) => y + row * 0.15), row % 2 ? '8CC09C' : '7DB790')
		addHill(group, hills[3], '529E72')
		for (const [kind, x, size] of [['pine', 0.7, 0.75], ['round', 1.25, 0.6], ['pine', 1.75, 0.95], ['round', 5.6, 0.55], ['pine', 6.1, 0.85], ['round', 6.55, 0.5], ['pine', 10.9, 0.7]]) addTree(group, hills[3], kind, x, size, GREEN)
		addHill(group, hills[4], GREEN)
		for (const [kind, x, size] of [['pine', 3.2, 0.9], ['round', 3.8, 0.7], ['round', 8.5, 0.65], ['pine', 9.05, 1], ['pine', 9.55, 0.7], ['round', 12.6, 0.7]]) addTree(group, hills[4], kind, x, size, INK)
	}, { objectName: 'Landscape', altText: 'Drawing of green hills with fields and trees, three wind turbines and a rising sun' })

	addChip(slide, 'leaf', 0.8, 0.55, 0.44, WHITE, GREEN)
	slide.addText('Fernhill Foods', { x: 1.38, y: 0.55, w: 3, h: 0.44, fontFace: SERIF, fontSize: 16, bold: true, color: INK, margin: 0 })
	slide.addText('Sustainability report for the financial year 2026', { x: 7.5, y: 0.55, w: 5.03, h: 0.44, fontFace: SANS, fontSize: 11, color: MUTED, align: 'right', margin: 0 })
	slide.addText([{ text: 'Impact report', options: { breakLine: true } }, { text: '2026', options: { color: GREEN } }], { placeholder: 'title' })
	slide.addText('Growing good food with less carbon, water and waste', { x: 0.8, y: 3.45, w: 5.6, h: 0.4, fontFace: SANS, fontSize: 16, color: MUTED, margin: 0 })
	slide.addNotes('Welcome to the impact report of Fernhill Foods for 2026. Every drawing and chart in this deck is computed from a few numbers at the top of the script.')
}

// ---------------------------------------------------------------- 2: Progress rings
{
	const slide = pptx.addSlide({ masterName: 'CONTENT', title: 'Four numbers show how far we came in 2026' })
	const [w, gap] = [2.7, 0.31]
	GOALS.slice(0, 4).forEach(({ name, detail, value, target }, idx) => {
		const x = 0.8 + idx * (w + gap)
		addCard(slide, x, 1.75, w, 4.65)
		addRing(slide, x + 0.45, 2.1, 1.8, value / target, `${name}: ${value}% in 2026, and the target for 2030 is ${target}%`)
		slide.addText(`${value}%`, { x: x + 0.45, y: 2.1, w: 1.8, h: 1.8, fontFace: SERIF, fontSize: 32, color: INK, align: 'center', valign: 'middle', margin: 0 })
		slide.addText(
			[{ text: name, options: { fontSize: 15, bold: true, color: INK, breakLine: true } }, { text: detail, options: { fontSize: 12, color: MUTED } }],
			{ x: x + 0.15, y: 4.15, w: w - 0.3, h: 1.2, fontFace: SANS, align: 'center', valign: 'top', margin: 0, lineSpacingMultiple: 1.1 }
		)
		addRule(slide, x + 0.3, 5.6, w - 0.6)
		addIcon(slide, 'target', { x: x + 0.3, y: 5.88, size: 0.24, color: GREEN, width: 1.25 })
		slide.addText('Target for 2030', { x: x + 0.64, y: 5.8, w: 1.2, h: 0.4, fontFace: SANS, fontSize: 11, color: MUTED, margin: 0 })
		slide.addText(`${target}%`, { x: x + w - 1, y: 5.8, w: 0.7, h: 0.4, fontFace: SANS, fontSize: 12, bold: true, color: INK, align: 'right', margin: 0 })
	})
	addNote(slide, 'Each ring shows how much of the target for 2030 has been reached')
}

// ---------------------------------------------------------------- 3: Stacked column chart
{
	const slide = pptx.addSlide({ masterName: 'CONTENT', title: `Emissions are down ${cut(totals)}% since 2021` })
	const axis = { fontFace: SANS, fontSize: 11, color: MUTED }
	addCard(slide, 0.8, 1.75, 7.5, 4.85)
	slide.addText('Emissions by scope (thousand tonnes CO2e)', { x: 1.1, y: 1.95, w: 6.9, h: 0.3, fontFace: SANS, fontSize: 12, bold: true, color: MUTED, margin: 0 })
	slide.addChart(
		'bar',
		EMISSIONS.map(({ name, values }) => ({ name, labels: YEARS.map(String), values })),
		{
			x: 1, y: 2.35, w: 7.1, h: 4.1, barGrouping: 'stacked', barGapWidthPct: 60, chartColors: [GREEN, BLUE, GOLD],
			altText: `Stacked column chart: emissions fell every year, from ${totals[0]} thousand tonnes of CO2e in 2021 to ${totals.at(-1)} in 2026. Scope 3 is the largest part, and scope 2 fell the most`,
			legendPos: 'b', legendFontFace: axis.fontFace, legendFontSize: axis.fontSize, legendColor: axis.color,
			catAxisLabelFontFace: axis.fontFace, catAxisLabelFontSize: axis.fontSize, catAxisLabelColor: axis.color, catAxisLineColor: LINE, catAxisMajorTickMark: 'none',
			valAxisLabelFontFace: axis.fontFace, valAxisLabelFontSize: axis.fontSize, valAxisLabelColor: axis.color, valAxisLineShow: false, valAxisMajorTickMark: 'none',
			valAxisMinVal: 0, valAxisMaxVal: 500, valAxisMajorUnit: 100, valGridLine: { color: LINE, size: 0.75 },
		}
	)

	const column = { x: 8.9, w: 3.63, fontFace: SANS, color: INK, margin: 0 }
	slide.addText(`−${cut(totals)}%`, { ...column, y: 1.75, h: 1, fontFace: SERIF, fontSize: 60 })
	slide.addText('total emissions since 2021', { ...column, y: 2.8, h: 0.3, fontSize: 13, color: MUTED })
	slide.addText(
		`We emitted ${totals.at(-1)} thousand tonnes of CO2e in 2026, after ${totals[0]} in 2021. Purchased energy fell the most, by ${cut(EMISSIONS[1].values)}%, as our plants switched to solar and wind.`,
		{ ...column, y: 3.4, h: 1.7, fontSize: 16, valign: 'top', lineSpacingMultiple: 1.1 }
	)
	addRule(slide, column.x, 5.4, column.w)
	slide.addText('Target for 2030', { ...column, y: 5.55, h: 0.3, fontSize: 12, bold: true, color: MUTED })
	slide.addText(String(totals[0] / 2), { ...column, y: 5.85, w: 1.2, h: 0.75, fontFace: SERIF, fontSize: 36 })
	slide.addText('thousand tonnes of CO2e,\nhalf of what it was in 2021', { ...column, x: 10.1, y: 5.85, w: 2.43, h: 0.75, fontSize: 12, color: MUTED })
	addNote(slide, 'Scopes as defined by the Greenhouse Gas Protocol. Scope 2 is market-based')
}

// ---------------------------------------------------------------- 4: Doughnut chart
{
	const slide = pptx.addSlide({ masterName: 'CONTENT', title: `${renewable}% of our electricity now comes from sun and wind` })
	addCard(slide, 0.8, 1.75, 5.2, 4.85)
	slide.addChart(
		'doughnut',
		[{ name: 'Electricity', labels: ELECTRICITY.map(({ name }) => name), values: ELECTRICITY.map(({ share }) => share) }],
		{ x: 1.4, y: 2.18, w: 4, h: 4, holeSize: 66, chartColors: ELECTRICITY.map(({ color }) => color), dataBorder: { pt: 3, color: WHITE }, showPercent: false, showLegend: false, altText: `Doughnut chart of the electricity we used in 2026: ${ELECTRICITY.map(({ name, share }) => `${share}% ${name.toLowerCase()}`).join(', ')}` }
	)
	slide.addText([{ text: `${renewable}%`, options: { fontFace: SERIF, fontSize: 40, color: INK, breakLine: true } }, { text: 'renewable', options: { fontFace: SANS, fontSize: 13, color: MUTED } }], { x: 2.4, y: 3.53, w: 2, h: 1.3, align: 'center', valign: 'middle', margin: 0 })

	ELECTRICITY.forEach(({ name, icon, share, color, tint, note }, idx) => {
		const y = 1.85 + idx * 1.2
		addChip(slide, icon, 6.6, y + 0.1, 0.7, color, tint)
		slide.addText([{ text: name, options: { fontSize: 16, bold: true, color: INK, breakLine: true } }, { text: note, options: { fontSize: 12, color: MUTED } }], { x: 7.55, y, w: 3.6, h: 0.9, fontFace: SANS, valign: 'middle', margin: 0 })
		slide.addText(`${share}%`, { x: 11.2, y, w: 1.33, h: 0.9, fontFace: SERIF, fontSize: 28, color: INK, align: 'right', margin: 0 })
		addRule(slide, 6.6, y + 1.05, 5.93)
	})
	slide.addText('A third wind contract starts in 2028. It replaces most of the grid power which is left, on the way to 100% renewable electricity in 2030.', { x: 6.6, y: 5.6, w: 5.93, h: 1, fontFace: SANS, fontSize: 14, color: INK, valign: 'top', margin: 0, lineSpacingMultiple: 1.1 })
	addNote(slide, 'Share of the 61 GWh of electricity which our six plants and two offices used in 2026')
}

// ---------------------------------------------------------------- 5: Pictograms
{
	const slide = pptx.addSlide({ masterName: 'CONTENT', title: 'Most of our water and packaging goes around again' })
	const rows = [
		{ share: WATER_REUSED, path: DROP, color: BLUE, tint: BLUE_TINT, what: 'litres of water are reused', caption: `Our plants clean and reuse ${WATER_REUSED}% of their process water, mostly for washing and cooling.` },
		{ share: PACKAGING_RECYCLABLE, path: PARCEL, color: GREEN, tint: GREEN_TINT, what: 'packages are recyclable', caption: `${PACKAGING_RECYCLABLE}% of our packaging is paper, glass or a single plastic. Films with several layers are what is left.` },
	]
	rows.forEach(({ share, path, color, tint, what, caption }, idx) => {
		const [y, count] = [1.75 + idx * 2.5, Math.round(share / 10)]
		addCard(slide, 0.8, y, 11.73, 2.25)
		slide.addText(
			[{ text: `${count} of 10`, options: { fontFace: SERIF, fontSize: 36, color: INK, breakLine: true } }, { text: what, options: { fontSize: 15, bold: true, color: INK, breakLine: true } }, { text: caption, options: { fontSize: 12, color: MUTED } }],
			{ x: 1.15, y: y + 0.2, w: 3.6, h: 1.85, fontFace: SANS, valign: 'middle', margin: 0 }
		)
		addPictogram(slide, path, count, 5.1, y + 0.82, color, tint, `${count} of 10 icons are filled: ${count} of 10 ${what}`)
	})
	addNote(slide, 'One icon stands for 10%, rounded. Packaging is measured by weight')
}

// ---------------------------------------------------------------- 6: Table with progress bars
{
	const slide = pptx.addSlide({ masterName: 'CONTENT', title: `${onTrack} of our ${GOALS.length} goals for 2030 are on track` })
	const [x, y, colW, headH, rowH] = [1.1, 1.95, [3.7, 1.3, 1.6, 2.7, 1.83], 0.55, 0.7]
	const none = { type: 'none' }
	const head = (text, align = 'right', left = 0.1) => ({ text, options: { align, bold: true, fontSize: 12, color: MUTED, margin: [0.05, 0.1, 0.05, left], border: [none, none, { pt: 1.5, color: INK }, none] } })
	addCard(slide, 0.8, 1.75, 11.73, 4.45)
	slide.addTable(
		[
			[head('Goal', 'left'), head('2026'), head('Target for 2030'), head('Progress', 'left', 0.5), head('Status', 'left', 0.55)],
			...GOALS.map(({ name, value, plan, target }, idx) => {
				const border = [none, none, idx < GOALS.length - 1 ? { pt: 0.75, color: LINE } : none, none]
				return [
					{ text: name, options: { bold: true, border } },
					{ text: `${value}%`, options: { align: 'right', border } },
					{ text: `${target}%`, options: { align: 'right', color: MUTED, border } },
					{ text: `${Math.round((value / target) * 100)}%`, options: { align: 'right', fontSize: 12, color: MUTED, border } },
					{ text: value >= plan ? 'On track' : 'Behind plan', options: { margin: [0.05, 0.1, 0.05, 0.55], border } },
				]
			}),
		],
		{ x, y, w: 11.13, colW, rowH: [headH, ...GOALS.map(() => rowH)], headerRow: true, fontFace: SANS, fontSize: 14, color: INK, valign: 'middle', altText: 'Our five goals for 2030, with the value of 2026, the target, the progress and the status' }
	)
	// The bars and dots lie on top of the table, in the middle of each row
	GOALS.forEach(({ value, plan, target }, idx) => {
		const [middle, color, tint] = [y + headH + rowH * (idx + 0.5), ...(value >= plan ? [GREEN, GREEN_TINT] : [GOLD, GOLD_TINT])]
		const bar = { x: 8.2, y: middle - 0.07, h: 0.14, rectRadius: 0.07, decorative: true }
		slide.addShape('roundRect', { ...bar, w: 1.45, fill: { color: tint } })
		slide.addShape('roundRect', { ...bar, w: (1.45 * value) / target, fill: { color } })
		slide.addShape('ellipse', { x: 10.72, y: middle - 0.07, w: 0.14, h: 0.14, fill: { color }, decorative: true })
	})
	addNote(slide, 'Progress is the value of 2026 as a share of the target. A goal is on track when it has reached the milestone we planned for 2026')
}

const fileName = await pptx.writeFile({ fileName: fileURLToPath(new URL('impact-report.pptx', import.meta.url)) })
const issues = [...pptx.checkLayout(), ...pptx.checkAccessibility()]
if (issues.length > 0) console.table(issues)
console.log(`Created ${fileName}`)
