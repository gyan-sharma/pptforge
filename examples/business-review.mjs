/**
 * Creates a quarterly business review: cards with sparklines, charts, a table, a funnel and a timeline.
 * The company and its numbers are made up. Everything is computed from the data at the top, so next quarter only the numbers change.
 * All of it is native: the charts and the table can be edited in PowerPoint, and the drawings are shapes
 *
 * Usage: `node examples/business-review.mjs`
 * Output: `examples/business-review.pptx`
 */
import { fileURLToPath } from 'node:url'
import PPTForge from '../dist/pptforge.mjs' // in your own project: import PPTForge from 'pptforge'
import { addIcon } from './icons.mjs'

// Stop at the first mistake, such as an option which does not exist
PPTForge.onWarning = (message) => { throw new Error(message) }

const INK = '0F172A'
const MUTED = '5B6B82'
const LINE = 'E2E8F0'
const PAPER = 'F7F9FC'
const WHITE = 'FFFFFF'
// Colors of the series, in this order. Together they can be told apart by people who are color-blind
const BLUE = '2563EB'
const TEAL = '0D9488'
const AMBER = 'D97706'
const TINT = { blue: 'DBEAFE', teal: 'CCFBF1', amber: 'FEF3C7', good: 'DCFCE7', bad: 'FEE2E2' }
// Text on a tint needs a darker shade to be readable
const DEEP = { blue: '1D4ED8', good: '166534', bad: 'B91C1C' }
const FONT = 'Arial'

// ---------------------------------------------------------------- Data

const QUARTERS = ['Q3 2025', 'Q4 2025', 'Q1 2026', 'Q2 2026', 'Q3 2026']
/** Revenue in millions of dollars */
const SEGMENTS = [
	{ name: 'Wholesale', values: [8.9, 9.3, 9.0, 9.4, 9.6] },
	{ name: 'Direct', values: [4.2, 4.6, 4.7, 5.0, 5.3] },
	{ name: 'Subscriptions', values: [1.7, 2.1, 2.5, 3.0, 3.5] },
]
const REGIONS = [
	{ name: 'Europe', revenue: 6.9, growth: 38, margin: 43.0 },
	{ name: 'North America', revenue: 6.6, growth: 11, margin: 40.1 },
	{ name: 'Asia Pacific', revenue: 3.4, growth: 29, margin: 39.4 },
	{ name: 'Latin America', revenue: 1.5, growth: 19, margin: 41.5 },
]
const FUNNEL = [
	{ stage: 'Leads', count: 8400 },
	{ stage: 'Qualified', count: 2940, before: 33 },
	{ stage: 'Proposals', count: 1180, before: 38 },
	{ stage: 'Won', count: 312, before: 25 },
]
const MARGIN = [39.4, 39.9, 40.3, 40.8, 41.2]
const CUSTOMERS = [264, 281, 275, 298, 312]
const ON_TIME = [96.8, 97.1, 96.5, 96.3, 96.1]

const revenue = QUARTERS.map((_, idx) => SEGMENTS.reduce((sum, segment) => sum + segment.values[idx], 0))
const [yearAgo, now] = [0, QUARTERS.length - 1]
const growth = (values) => Math.round((values[now] / values[yearAgo] - 1) * 100)
const money = (value) => `$${value.toFixed(1)}M`
const signed = (value, unit) => `${value < 0 ? '−' : '+'}${Math.abs(value)}${unit}`

// ---------------------------------------------------------------- Building blocks

const SHADOW = { type: 'outer', blur: 14, offset: 3, angle: 90, color: INK, opacity: 0.08 }

/** White card. It is decorative, so that the text on top of it is not reported as overlapping */
const addCard = (slide, x, y, w, h, options) => slide.addShape('roundRect', { x, y, w, h, rectRadius: 0.16, fill: { color: WHITE }, shadow: SHADOW, decorative: true, ...options })

/** Small label above the title, which names the part of the review */
const addSection = (slide, text) => slide.addText(text.toUpperCase(), { x: 0.8, y: 0.52, w: 6, h: 0.28, fontFace: FONT, fontSize: 11, bold: true, color: DEEP.blue, charSpacing: 1.5, margin: 0 })

/** Change against last year: green when that is good news, red when it is not */
function addDelta (slide, text, isGood, x, y, w = 1.05) {
	slide.addText(text, {
		shape: 'roundRect', rectRadius: 0.15, x, y, w, h: 0.3, margin: 0, align: 'center', valign: 'middle',
		fontFace: FONT, fontSize: 11, bold: true, color: isGood ? DEEP.good : DEEP.bad, fill: { color: isGood ? TINT.good : TINT.bad },
	})
}

/** Icon on a tinted tile */
function addIconTile (slide, name, x, y, tint = TINT.blue, color = DEEP.blue, size = 0.52) {
	slide.addShape('roundRect', { x, y, w: size, h: size, rectRadius: 0.12, fill: { color: tint }, decorative: true })
	addIcon(slide, name, { x: x + size * 0.21, y: y + size * 0.21, size: size * 0.58, color, width: 1.5 })
}

/** Small line chart without axes, drawn as two shapes: the area under the line, and the line */
function addSparkline (slide, values, x, y, w, h, color) {
	const [low, high] = [Math.min(...values), Math.max(...values)]
	const last = values.length - 1
	// The drawing is as many units wide as there are steps, and 1 high
	const points = values.map((value, idx) => `${idx} ${(0.9 - ((value - low) / (high - low)) * 0.8).toFixed(3)}`)
	const viewBox = [last, 1]
	slide.addShape('custGeom', { x, y, w, h, viewBox, svgPath: `M${points.join('L')}V1H0Z`, fill: { color, transparency: 88 }, decorative: true })
	slide.addShape('custGeom', { x, y, w, h, viewBox, svgPath: `M${points.join('L')}`, line: { color, width: 2 }, decorative: true })
	const [, endY] = points[last].split(' ').map(Number)
	slide.addShape('ellipse', { x: x + w - 0.07, y: y + endY * h - 0.07, w: 0.14, h: 0.14, fill: { color: WHITE }, line: { color, width: 2 }, decorative: true })
}

// ---------------------------------------------------------------- Presentation and slide masters

const pptx = new PPTForge()
pptx.layout = 'LAYOUT_WIDE' // 13.33 x 7.5 inches
pptx.title = 'Q3 2026 business review'
pptx.author = 'PPTForge'
pptx.company = 'Meridian Supply Co.'
pptx.theme = { headFontFace: FONT, bodyFontFace: FONT, colors: { dark1: INK, accent1: BLUE, accent2: TEAL, accent3: AMBER } }

pptx.defineSlideMaster({ title: 'COVER', background: { color: PAPER } })
pptx.defineSlideMaster({
	title: 'CONTENT',
	background: { color: PAPER },
	objects: [
		{ placeholder: { options: { name: 'title', type: 'title', x: 0.8, y: 0.82, w: 11.73, h: 0.7, fontFace: FONT, fontSize: 26, bold: true, color: INK, align: 'left', valign: 'middle', margin: 0 }, text: '' } },
		{ line: { x: 0.8, y: 6.88, w: 11.73, h: 0, line: { color: LINE, width: 0.75 } } },
		{ text: { text: 'Meridian Supply Co.  ·  Q3 2026 business review', options: { x: 0.8, y: 6.98, w: 8, h: 0.26, fontFace: FONT, fontSize: 10, color: MUTED, margin: 0 } } },
	],
	slideNumber: { x: 11.53, y: 6.98, w: 1, h: 0.26, fontFace: FONT, fontSize: 10, color: MUTED, align: 'right', margin: 0 },
})

// ---------------------------------------------------------------- 1: Cover
{
	const slide = pptx.addSlide({ masterName: 'COVER', title: 'Third quarter 2026: business review' })
	// The mark of the company: a letter drawn with a line
	slide.addShape('roundRect', { x: 0.8, y: 0.7, w: 0.46, h: 0.46, rectRadius: 0.11, fill: { color: BLUE }, decorative: true })
	slide.addShape('custGeom', { x: 0.89, y: 0.79, w: 0.28, h: 0.28, svgPath: 'M3 20V4L12 15L21 4V20', viewBox: [24, 24], line: { color: WHITE, width: 2.25 }, decorative: true })
	slide.addText('Meridian', { x: 1.4, y: 0.7, w: 3, h: 0.46, fontFace: FONT, fontSize: 16, bold: true, color: INK, margin: 0, valign: 'middle' })

	slide.addText('QUARTERLY BUSINESS REVIEW', {
		shape: 'roundRect', rectRadius: 0.17, x: 0.8, y: 2.3, w: 3.15, h: 0.34, margin: 0, align: 'center', valign: 'middle',
		fontFace: FONT, fontSize: 10.5, bold: true, charSpacing: 1.2, color: DEEP.blue, fill: { color: TINT.blue },
	})
	slide.addText('Third quarter\n2026', { x: 0.8, y: 2.85, w: 6, h: 2.15, fontFace: FONT, fontSize: 60, bold: true, color: INK, margin: 0, valign: 'top', lineSpacingMultiple: 0.95 })
	slide.addText('Revenue, regions, the sales funnel and the plan for the fourth quarter', { x: 0.8, y: 5.15, w: 5.2, h: 0.75, fontFace: FONT, fontSize: 17, color: MUTED, margin: 0, valign: 'top' })
	slide.addText('Meridian Supply Co.  ·  Finance team  ·  14 October 2026', { x: 0.8, y: 6.7, w: 6, h: 0.3, fontFace: FONT, fontSize: 11, color: MUTED, margin: 0 })

	// The drawing: the five quarters as bars, with a line which rises over them
	slide.addShape('roundRect', { x: 7.1, y: 0.75, w: 5.45, h: 6, rectRadius: 0.3, fill: { gradient: { angle: 45, stops: ['E8F0FF', 'E3FAF4'] } }, decorative: true })
	for (let idx = 0; idx < 4; idx++) slide.addShape('line', { x: 7.6, y: 2.3 + idx * 0.9, w: 4.45, h: 0, line: { color: WHITE, width: 1.25 }, decorative: true })
	const [base, tallest] = [5.9, 3.3]
	revenue.forEach((value, idx) => {
		const height = ((value - 12) / (revenue[now] - 12)) * tallest
		const isLast = idx === now
		slide.addShape('round2SameRect', {
			x: 7.9 + idx * 0.82, y: base - height, w: 0.58, h: height, rectRadius: 0.12, decorative: true,
			fill: { gradient: { angle: 90, stops: isLast ? ['2DD4BF', TEAL] : ['7FB2FB', BLUE] } },
		})
	})
	slide.addShape('custGeom', { x: 7.6, y: 1.75, w: 4.5, h: 3.1, svgPath: 'M2 54C20 52 26 40 42 40S66 22 96 8', viewBox: [100, 60], line: { color: INK, width: 2.5 }, decorative: true })
	slide.addShape('ellipse', { x: 11.8, y: 2.04, w: 0.24, h: 0.24, fill: { color: WHITE }, line: { color: INK, width: 2.5 }, decorative: true })

	// Two notes which float over the drawing
	const note = { type: 'outer', blur: 18, offset: 5, angle: 90, color: INK, opacity: 0.14 }
	addCard(slide, 10.25, 0.45, 2.75, 1.1, { shadow: note })
	addIconTile(slide, 'trend', 10.45, 0.72, TINT.good, DEEP.good, 0.56)
	slide.addText(signed(growth(revenue), '%'), { x: 11.15, y: 0.6, w: 1.75, h: 0.48, fontFace: FONT, fontSize: 24, bold: true, color: INK, margin: 0, valign: 'middle' })
	slide.addText('revenue in a year', { x: 11.15, y: 1.06, w: 1.75, h: 0.28, fontFace: FONT, fontSize: 10.5, color: MUTED, margin: 0, valign: 'middle' })

	addCard(slide, 6.6, 3.0, 2.6, 1.1, { shadow: note })
	// A ring which is filled for the share of orders which arrived on time
	slide.addShape('ellipse', { x: 6.82, y: 3.25, w: 0.6, h: 0.6, line: { color: TINT.blue, width: 5 }, decorative: true })
	slide.addShape('arc', { x: 6.82, y: 3.25, w: 0.6, h: 0.6, angleRange: [270, 270 + ON_TIME[now] * 3.6], line: { color: BLUE, width: 5 }, altText: `Ring filled for ${ON_TIME[now]}%` })
	slide.addText(`${ON_TIME[now]}%`, { x: 7.62, y: 3.15, w: 1.5, h: 0.48, fontFace: FONT, fontSize: 22, bold: true, color: INK, margin: 0, valign: 'middle' })
	slide.addText('delivered on time', { x: 7.62, y: 3.61, w: 1.5, h: 0.28, fontFace: FONT, fontSize: 10.5, color: MUTED, margin: 0, valign: 'middle' })

	slide.addNotes('Open with the headline: revenue is up 24% on last year, and subscriptions doubled. The one number which went the wrong way is on-time delivery.')
	slide.transition = { type: 'fade' }
}

// ---------------------------------------------------------------- 2: The quarter in four numbers
{
	const slide = pptx.addSlide({ masterName: 'CONTENT', title: 'Four numbers sum up the quarter' })
	addSection(slide, 'Overview')

	const numbers = [
		{ label: 'Revenue', value: money(revenue[now]), delta: signed(growth(revenue), '%'), isGood: true, values: revenue, icon: 'dollar' },
		{ label: 'Gross margin', value: `${MARGIN[now]}%`, delta: signed(Number((MARGIN[now] - MARGIN[yearAgo]).toFixed(1)), ' pts'), isGood: true, values: MARGIN, icon: 'chart' },
		{ label: 'New customers', value: String(CUSTOMERS[now]), delta: signed(growth(CUSTOMERS), '%'), isGood: true, values: CUSTOMERS, icon: 'people' },
		{ label: 'Delivered on time', value: `${ON_TIME[now]}%`, delta: signed(Number((ON_TIME[now] - ON_TIME[yearAgo]).toFixed(1)), ' pts'), isGood: false, values: ON_TIME, icon: 'truck' },
	]
	const [width, gap] = [2.7, 0.31]
	numbers.forEach(({ label, value, delta, isGood, values, icon }, idx) => {
		const x = 0.8 + idx * (width + gap)
		addCard(slide, x, 1.85, width, 2.85)
		addIconTile(slide, icon, x + 0.28, 2.13)
		addDelta(slide, delta, isGood, x + width - 1.33, 2.24)
		slide.addText(value, { x: x + 0.28, y: 2.82, w: width - 0.56, h: 0.6, fontFace: FONT, fontSize: 30, bold: true, color: INK, margin: 0, valign: 'middle' })
		slide.addText(label, { x: x + 0.28, y: 3.42, w: width - 0.56, h: 0.3, fontFace: FONT, fontSize: 12.5, color: MUTED, margin: 0, valign: 'middle' })
		addSparkline(slide, values, x + 0.28, 3.88, width - 0.56, 0.55, isGood ? BLUE : DEEP.bad)
	})
	slide.addText('Change against the third quarter of 2025. The lines show the last five quarters.', { x: 0.8, y: 4.82, w: 11.73, h: 0.28, fontFace: FONT, fontSize: 10.5, color: MUTED, margin: 0 })

	const reasons = [
		['refresh', 'Subscriptions passed $3.5M a quarter, twice the level of a year ago.'],
		['truck', 'Freight contracts renewed in July lifted the gross margin by 0.9 points.'],
		['building', 'The move to the Rotterdam warehouse delayed 1,100 orders in August.'],
	]
	addCard(slide, 0.8, 5.25, 11.73, 1.35)
	reasons.forEach(([icon, text], idx) => {
		const x = 1.08 + idx * 3.85
		addIconTile(slide, icon, x, 5.66)
		slide.addText(text, { x: x + 0.7, y: 5.5, w: 2.9, h: 0.85, fontFace: FONT, fontSize: 12.5, color: INK, margin: 0, valign: 'middle' })
	})
}

// ---------------------------------------------------------------- 3: Revenue by segment
{
	const slide = pptx.addSlide({ masterName: 'CONTENT', title: `Revenue grew ${growth(revenue)}%, and subscriptions doubled` })
	addSection(slide, 'Revenue')

	addCard(slide, 0.8, 1.85, 7.7, 4.75)
	slide.addText('Revenue by segment, in millions of dollars', { x: 1.1, y: 2.05, w: 7, h: 0.3, fontFace: FONT, fontSize: 12.5, bold: true, color: INK, margin: 0 })
	slide.addChart('bar', SEGMENTS.map(({ name, values }) => ({ name, labels: QUARTERS, values })), {
		x: 0.95, y: 2.4, w: 7.4, h: 4.1,
		barGrouping: 'stacked', barGapWidthPct: 70, chartColors: [BLUE, TEAL, AMBER],
		// A thin white line keeps the parts of a bar apart
		dataBorder: { color: WHITE, pt: 1.5 },
		valAxisMaxVal: 20, valAxisMajorUnit: 5, valAxisLabelFormatCode: '"$"0"M"', valAxisLineShow: false,
		valGridLine: { color: LINE, size: 0.75 }, catGridLine: { style: 'none' }, catAxisLineColor: LINE,
		catAxisLabelColor: MUTED, valAxisLabelColor: MUTED, catAxisLabelFontSize: 11, valAxisLabelFontSize: 11, catAxisLabelFontFace: FONT, valAxisLabelFontFace: FONT,
		legendPos: 'b', legendFontSize: 11, legendColor: MUTED, legendFontFace: FONT,
		altText: `Stacked bars of revenue per quarter. It rose from ${money(revenue[yearAgo])} to ${money(revenue[now])}, and subscriptions grew from $1.7M to $3.5M`,
	})

	const [wholesale, , subscriptions] = SEGMENTS
	const facts = [
		[money(revenue[now]), `revenue this quarter, up from ${money(revenue[yearAgo])} a year ago`],
		[signed(growth(subscriptions.values), '%'), `subscriptions, now ${Math.round((subscriptions.values[now] / revenue[now]) * 100)}% of all revenue`],
		[signed(growth(wholesale.values), '%'), `wholesale, still the largest segment at ${money(wholesale.values[now])}`],
	]
	facts.forEach(([number, text], idx) => {
		const y = 1.95 + idx * 1.6
		if (idx > 0) slide.addShape('line', { x: 8.95, y: y - 0.18, w: 3.58, h: 0, line: { color: LINE, width: 0.75 }, decorative: true })
		slide.addText(number, { x: 8.95, y, w: 3.58, h: 0.6, fontFace: FONT, fontSize: 30, bold: true, color: INK, margin: 0, valign: 'middle' })
		slide.addText(text, { x: 8.95, y: y + 0.62, w: 3.4, h: 0.6, fontFace: FONT, fontSize: 13, color: MUTED, margin: 0, valign: 'top' })
	})
}

// ---------------------------------------------------------------- 4: Regions
{
	const [largest] = REGIONS
	const slide = pptx.addSlide({ masterName: 'CONTENT', title: `${largest.name} became the largest region` })
	addSection(slide, 'Regions')

	addCard(slide, 0.8, 1.85, 5.6, 4.75)
	slide.addText('Revenue by region', { x: 1.1, y: 2.05, w: 5, h: 0.3, fontFace: FONT, fontSize: 12.5, bold: true, color: INK, margin: 0 })
	slide.addChart('bar', [{ name: 'Revenue', labels: REGIONS.map(({ name }) => name), values: REGIONS.map((region) => region.revenue), color: 'CBD5E1', pointColors: [BLUE] }], {
		x: 0.95, y: 2.45, w: 5.3, h: 4,
		// The first region is at the top
		barDir: 'bar', catAxisOrientation: 'maxMin', barGapWidthPct: 55,
		valAxisHidden: true, valGridLine: { style: 'none' }, catGridLine: { style: 'none' }, catAxisLineShow: false,
		catAxisLabelColor: INK, catAxisLabelFontSize: 12, catAxisLabelFontFace: FONT,
		showValue: true, dataLabelFormatCode: '"$"0.0"M"', dataLabelColor: INK, dataLabelFontSize: 12, dataLabelFontFace: FONT,
		altText: `Bars of revenue by region: ${REGIONS.map(({ name, revenue: value }) => `${name} ${money(value)}`).join(', ')}`,
	})

	const head = { bold: true, color: MUTED, fontSize: 11 }
	const total = { bold: true }
	const average = REGIONS.reduce((sum, region) => sum + region.revenue * region.margin, 0) / revenue[now]
	slide.addTable(
		[
			[{ text: 'Region', options: head }, { text: 'Revenue', options: { ...head, align: 'right' } }, { text: 'Growth', options: { ...head, align: 'right' } }, { text: 'Gross margin', options: { ...head, align: 'right' } }],
			...REGIONS.map(({ name, revenue: value, growth: change, margin }) => [
				name,
				{ text: money(value), options: { align: 'right' } },
				{ text: signed(change, '%'), options: { align: 'right', bold: true, color: DEEP.good } },
				{ text: `${margin.toFixed(1)}%`, options: { align: 'right' } },
			]),
			[
				{ text: 'All regions', options: total },
				{ text: money(revenue[now]), options: { ...total, align: 'right' } },
				{ text: signed(growth(revenue), '%'), options: { ...total, align: 'right', color: DEEP.good } },
				{ text: `${average.toFixed(1)}%`, options: { ...total, align: 'right' } },
			],
		],
		{
			x: 6.8, y: 1.85, w: 5.73, colW: [1.93, 1.2, 1.1, 1.5], rowH: 0.52, fontFace: FONT, fontSize: 13, color: INK, valign: 'middle', margin: [0, 6, 0, 6],
			// Only lines between the rows
			border: [{ type: 'none' }, { type: 'none' }, { type: 'solid', color: LINE, pt: 0.75 }, { type: 'none' }], headerRow: true,
		}
	)

	slide.addShape('roundRect', { x: 6.8, y: 5.3, w: 5.73, h: 1.3, rectRadius: 0.16, fill: { color: TINT.blue }, decorative: true })
	addIconTile(slide, 'globe', 7.05, 5.69, WHITE)
	slide.addText('Europe grew 38% after the Rotterdam warehouse opened in May. North America waits for two contract renewals which moved to October.', {
		x: 7.8, y: 5.4, w: 4.5, h: 1.1, fontFace: FONT, fontSize: 12.5, color: INK, margin: 0, valign: 'middle',
	})
}

// ---------------------------------------------------------------- 5: Sales funnel
{
	const [leads] = FUNNEL
	const won = FUNNEL[FUNNEL.length - 1]
	const slide = pptx.addSlide({ masterName: 'CONTENT', title: `One in ${Math.round(leads.count / won.count)} leads became a customer` })
	addSection(slide, 'Sales funnel')

	// One hue from light to dark, as the stages follow each other
	const shades = ['BFDBFE', '93C5FD', '60A5FA', BLUE]
	const widths = [6, 4.9, 3.8, 2.7, 1.95]
	const [center, top, height, gap] = [3.8, 1.9, 1.05, 0.1]
	FUNNEL.forEach(({ stage, count }, idx) => {
		const [upper, lower] = [widths[idx], widths[idx + 1]]
		const [x, y, inset] = [center - upper / 2, top + idx * (height + gap), (upper - lower) / 2]
		// Without a `viewBox`, the positions of a path are inches
		slide.addShape('custGeom', { x, y, w: upper, h: height, svgPath: `M0 0H${upper}L${upper - inset} ${height}H${inset}Z`, fill: { color: shades[idx] }, altText: `${stage}: ${count.toLocaleString('en-US')}` })
		const color = idx === FUNNEL.length - 1 ? WHITE : INK
		slide.addText([
			{ text: count.toLocaleString('en-US'), options: { fontSize: 20, bold: true, color, breakLine: true } },
			{ text: stage, options: { fontSize: 12, color } },
		], { x: center - lower / 2, y, w: lower, h: height, fontFace: FONT, align: 'center', valign: 'middle', margin: 0, fill: { color: shades[idx] } })
	})

	FUNNEL.slice(1).forEach(({ count, before }, idx) => {
		const rate = Math.round((count / FUNNEL[idx].count) * 100)
		const y = 2.05 + idx * 1.15
		slide.addText(`${rate}%`, { x: 7.5, y, w: 1.15, h: 0.75, fontFace: FONT, fontSize: 26, bold: true, color: INK, margin: 0, valign: 'middle' })
		slide.addText(`of ${FUNNEL[idx].stage.toLowerCase()} ${['were qualified', 'got a proposal', 'were won'][idx]}`, { x: 8.75, y: y + 0.05, w: 2.4, h: 0.35, fontFace: FONT, fontSize: 13, color: INK, margin: 0, valign: 'middle' })
		slide.addText(`${before}% last quarter`, { x: 8.75, y: y + 0.4, w: 2.4, h: 0.3, fontFace: FONT, fontSize: 11, color: MUTED, margin: 0, valign: 'middle' })
		addDelta(slide, signed(rate - before, ' pts'), rate >= before, 11.38, y + 0.22, 1.15)
		slide.addShape('line', { x: 7.5, y: y + 0.95, w: 5.03, h: 0, line: { color: LINE, width: 0.75 }, decorative: true })
	})

	slide.addShape('roundRect', { x: 7.5, y: 5.6, w: 5.03, h: 1, rectRadius: 0.16, fill: { color: TINT.blue }, decorative: true })
	addIconTile(slide, 'target', 7.72, 5.84, WHITE)
	slide.addText('Every stage converts better than last quarter, when one in 31 leads was won.', { x: 8.45, y: 5.68, w: 3.9, h: 0.84, fontFace: FONT, fontSize: 12.5, color: INK, margin: 0, valign: 'middle' })
}

// ---------------------------------------------------------------- 6: Plan for the next quarter
{
	const slide = pptx.addSlide({ masterName: 'CONTENT', title: 'Three priorities for the fourth quarter' })
	addSection(slide, 'Outlook')

	const priorities = [
		{ icon: 'truck', title: 'Bring on-time delivery back to 97%', text: 'Clear the backlog in Rotterdam, and add an evening shift until the end of the year.', owner: 'Operations', date: '20 Oct', day: 19, milestone: 'Backlog cleared' },
		{ icon: 'box', title: 'Launch subscription bundles', text: 'Three bundles for repeat buyers, priced to lift the value of an order by 10%.', owner: 'Product', date: '10 Nov', day: 40, milestone: 'Bundles live' },
		{ icon: 'globe', title: 'Sign a distributor in Asia Pacific', text: 'Two candidates are in final talks. A contract opens four new markets.', owner: 'Sales', date: '1 Dec', day: 61, milestone: 'Contract signed' },
	]
	const [width, gap] = [3.7, 0.315]
	priorities.forEach(({ icon, title, text, owner, date }, idx) => {
		const x = 0.8 + idx * (width + gap)
		addCard(slide, x, 1.85, width, 2.75)
		addIconTile(slide, icon, x + 0.3, 2.13)
		slide.addText(`0${idx + 1}`, { x: x + width - 1.1, y: 2.13, w: 0.8, h: 0.52, fontFace: FONT, fontSize: 22, bold: true, color: 'CBD5E1', align: 'right', margin: 0, valign: 'middle' })
		slide.addText(title, { x: x + 0.3, y: 2.85, w: width - 0.6, h: 0.4, fontFace: FONT, fontSize: 15, bold: true, color: INK, margin: 0, valign: 'middle' })
		slide.addText(text, { x: x + 0.3, y: 3.27, w: width - 0.6, h: 0.72, fontFace: FONT, fontSize: 12.5, color: MUTED, margin: 0, valign: 'top' })
		slide.addText(`${owner}  ·  by ${date}`, { x: x + 0.3, y: 4.08, w: width - 0.6, h: 0.28, fontFace: FONT, fontSize: 11, bold: true, color: DEEP.blue, margin: 0, valign: 'middle' })
	})

	// The quarter as a line of 92 days, with a dot where each priority is due
	const [left, right, lineY, days] = [0.8, 12.53, 5.55, 92]
	const at = (day) => left + ((right - left) * day) / days
	slide.addShape('line', { x: left, y: lineY, w: right - left, h: 0, line: { color: 'CBD5E1', width: 2 }, decorative: true })
	;[['October', 0], ['November', 31], ['December', 61]].forEach(([month, day]) => {
		slide.addShape('line', { x: at(day), y: lineY - 0.12, w: 0, h: 0.24, line: { color: 'CBD5E1', width: 2 }, decorative: true })
		slide.addText(month, { x: at(day) + 0.1, y: lineY - 0.48, w: 2, h: 0.28, fontFace: FONT, fontSize: 11, color: MUTED, margin: 0, valign: 'middle' })
	})
	const milestones = [...priorities.map(({ day, date, milestone }) => ({ day, date, milestone })), { day: 91, date: '31 Dec', milestone: 'Quarter closes' }]
	milestones.forEach(({ day, date, milestone }, idx) => {
		const isEnd = idx === milestones.length - 1
		const x = at(day)
		slide.addShape('ellipse', { x: x - 0.11, y: lineY - 0.11, w: 0.22, h: 0.22, fill: { color: isEnd ? INK : BLUE }, line: { color: WHITE, width: 2 }, altText: `${date}: ${milestone}` })
		slide.addText([
			{ text: date, options: { bold: true, color: INK, breakLine: true } },
			{ text: milestone, options: { color: MUTED } },
		], { x: isEnd ? x - 2 : x - 0.11, y: lineY + 0.22, w: 2.1, h: 0.55, fontFace: FONT, fontSize: 11.5, margin: 0, valign: 'top', align: isEnd ? 'right' : 'left' })
	})
}

const fileName = await pptx.writeFile({ fileName: fileURLToPath(new URL('business-review.pptx', import.meta.url)) })
// Text which does not fit, objects which are off the slide, and what screen readers would miss
const issues = [...pptx.checkLayout(), ...pptx.checkAccessibility()]
if (issues.length > 0) console.table(issues)
console.log(`Created ${fileName}`)
