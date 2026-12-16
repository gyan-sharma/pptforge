/**
 * Creates the seed-round pitch of Kite Solar, a made-up startup which puts solar panels on apartment buildings.
 * The illustration, the icons, the charts and the diagrams are native objects, so there is not a single picture in the file
 *
 * Usage: `node examples/pitch-deck.mjs`
 * Output: `examples/pitch-deck.pptx`
 */
import { fileURLToPath } from 'node:url'
import PPTForge from '../dist/pptforge.mjs' // in your own project: import PPTForge from 'pptforge'
import { addIcon } from './icons.mjs'

// Stop at the first mistake, such as an option which does not exist
PPTForge.onWarning = (message) => { throw new Error(message) }

const PAPER = 'FFFBF7'
const WHITE = 'FFFFFF'
const INK = '1F1A17'
const MUTED = '6B625C'
const LINE = 'EADFD6'
const CORAL = 'E8590C'
const INDIGO = '4338CA'
const TEAL = '0D9488'
const CORAL_SOFT = 'F3A174' // halfway between coral and its tint, for values which lead up to the one that matters
const CORAL_TINT = 'FDE8DC'
const INDIGO_TINT = 'E7E5FB'
const TEAL_TINT = 'D7F0EC'
const SUN = 'F5B83D' // only inside illustrations
const HEAD = 'Trebuchet MS'
const BODY = 'Arial'

// The figures which more than one slide uses
const MONTHS = ['Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec', 'Jan', 'Feb']
const MRR = [38, 45, 53, 62, 74, 88, 102, 118] // $ thousand
const FUNDS = [
	{ name: 'New installations', share: 45, color: CORAL },
	{ name: 'App and metering', share: 30, color: INDIGO },
	{ name: 'Sales to landlords', share: 15, color: TEAL },
	{ name: 'Operations', share: 10, color: CORAL_TINT },
]

// ---------------------------------------------------------------- Helpers

const HEADING = { fontFace: HEAD, bold: true, color: INK, margin: 0 }
const TEXT = { fontFace: BODY, color: INK, margin: 0, valign: 'top' }
const LABEL = { fontFace: BODY, fontSize: 11.5, bold: true, color: MUTED, margin: 0 }
const SHADOW = { type: 'outer', blur: 12, offset: 3, angle: 90, color: INK, opacity: 0.08 }

/** White card. It has no text of its own, so what is put on top of it is not reported as an overlap */
const addCard = (slide, x, y, w, h, options) => slide.addShape('roundRect', { x, y, w, h, rectRadius: 0.16, fill: { color: WHITE }, shadow: SHADOW, decorative: true, ...options })
const addRule = (slide, x, y, w, color = LINE) => slide.addShape('line', { x, y, w, h: 0, line: { color, width: 0.75 }, decorative: true })
const addNote = (slide, text) => slide.addText(text, { ...TEXT, x: 0.8, y: 6.95, w: 10, h: 0.3, fontSize: 10, color: MUTED, valign: 'middle' })

/** Icons which the set does not have, drawn the same way: lines in a square of 24 by 24 */
const OWN_ICONS = {
	panel: 'M5 4H19L22 15H2ZM12 4V15M3.5 9.5H20.5M12 15V20M8 20H16',
	phone: 'M8 2H16A2 2 0 0 1 18 4V20A2 2 0 0 1 16 22H8A2 2 0 0 1 6 20V4A2 2 0 0 1 8 2ZM10.5 18.5H13.5',
}

/** Icon on a rounded square in the tint of the accent */
function addChip (slide, name, x, y, size = 0.7) {
	const icon = { x: x + size * 0.23, y: y + size * 0.23, size: size * 0.54, color: CORAL, width: 1.75 }
	slide.addShape('roundRect', { x, y, w: size, h: size, rectRadius: 0.14, fill: { color: CORAL_TINT }, decorative: true })
	if (OWN_ICONS[name]) slide.addShape('custGeom', { x: icon.x, y: icon.y, w: icon.size, h: icon.size, svgPath: OWN_ICONS[name], viewBox: [24, 24], line: { color: CORAL, width: 1.75 }, decorative: true })
	else addIcon(slide, name, icon)
}

// ---------------------------------------------------------------- Drawing with shapes

const GROUND = 6.55
const BUILDINGS = [
	{ x: 6.75, w: 1.2, h: 2.1, color: TEAL, glass: TEAL_TINT, cols: 3, rows: 4, panels: 2 },
	{ x: 8.1, w: 1.5, h: 3.5, color: INDIGO, glass: INDIGO_TINT, cols: 4, rows: 7, panels: 3 },
	{ x: 9.75, w: 1.25, h: 2.5, color: WHITE, glass: CORAL_TINT, cols: 3, rows: 5, panels: 2 },
	{ x: 11.15, w: 1.4, h: 3.1, color: INK, glass: MUTED, cols: 4, rows: 6, panels: 3 },
	{ x: 12.7, w: 1.1, h: 1.9, color: CORAL, glass: CORAL_TINT, cols: 3, rows: 3, panels: 2 },
]

/** Path data for the windows of a building, which are lit or dark: a square of 2 by 2 for each, with a gap of 1 */
const windows = (cols, rows, isLit) => Array.from({ length: cols * rows }, (_, idx) => [idx % cols, Math.floor(idx / cols)])
	.filter(([col, row]) => ((col * 3 + row * 5 + cols) % 7 === 0) === isLit)
	.map(([col, row]) => `M${col * 3} ${row * 3}h2v2h-2Z`).join('')

function addBuilding (target, { x, w, h, color, glass, cols, rows, panels }) {
	const top = GROUND - h
	const art = { decorative: true }
	target.addShape('rect', { ...art, x, y: top, w, h, fill: { color } })
	target.addShape('rect', { ...art, x: x - 0.05, y: top - 0.07, w: w + 0.1, h: 0.07, fill: { color } })
	target.addShape('rect', { ...art, x: x + w / 2 - 0.12, y: GROUND - 0.32, w: 0.24, h: 0.32, fill: { color: glass } })
	// All windows of one color are a single shape. The `viewBox` stretches the grid over the front of the building
	const front = { ...art, x: x + 0.15, y: top + 0.2, w: w - 0.3, h: h - 0.75, viewBox: [cols * 3 - 1, rows * 3 - 1] }
	target.addShape('custGeom', { ...front, svgPath: windows(cols, rows, false), fill: { color: glass } })
	target.addShape('custGeom', { ...front, svgPath: windows(cols, rows, true), fill: { color: SUN } })
	// Solar panels on the roof: the glass, and the lines between its cells
	for (let idx = 0; idx < panels; idx++) {
		const panel = { ...art, x: x + 0.08 + (idx * (w - 0.16)) / panels, y: top - 0.31, w: 0.4, h: 0.24, viewBox: [20, 12] }
		target.addShape('custGeom', { ...panel, svgPath: 'M1 12L6 0H20L15 12Z', fill: { color: color === INDIGO ? INK : INDIGO } })
		target.addShape('custGeom', { ...panel, svgPath: 'M3.5 6H17.5M10.7 0L5.7 12M15.3 0L10.3 12', line: { color: WHITE, width: 0.5 } })
	}
}

/** The cover illustration: a big sun, a row of apartment buildings with solar panels, and a kite */
function addSkyline (slide) {
	slide.addGroup((group) => {
		const art = { decorative: true }
		for (const [size, transparency] of [[7.6, 90], [6.2, 82]]) group.addShape('ellipse', { ...art, x: 10.2 - size / 2, y: 3.1 - size / 2, w: size, h: size, fill: { color: SUN, transparency } })
		group.addShape('ellipse', { ...art, x: 7.8, y: 0.7, w: 4.8, h: 4.8, fill: { gradient: { angle: 90, stops: [SUN, CORAL] } } })
		// Hides what is left of the glow below the ground
		group.addShape('rect', { ...art, x: 6.2, y: GROUND, w: 7.13, h: 0.95, fill: { color: PAPER } })
		BUILDINGS.forEach((building) => addBuilding(group, building))
		group.addShape('line', { ...art, x: 6.3, y: GROUND, w: 7.03, h: 0, line: { color: INK, width: 1.5 } })
		// The kite, and the string which ties it to the first roof
		group.addShape('custGeom', { ...art, x: 6.8, y: 1.95, w: 0.45, h: 2.43, viewBox: [10, 50], svgPath: 'M6 0C10 16 0 32 1 50', line: { color: INK, width: 0.75 } })
		group.addShape('custGeom', { ...art, x: 6.95, y: 1.2, w: 0.62, h: 0.78, viewBox: [26, 30], svgPath: 'M17 1L4 9L5 29Z', fill: { color: CORAL } })
		group.addShape('custGeom', { ...art, x: 6.95, y: 1.2, w: 0.62, h: 0.78, viewBox: [26, 30], svgPath: 'M17 1L22 15L5 29Z', fill: { color: INDIGO } })
	}, { objectName: 'Skyline', altText: 'Illustration: a row of five apartment buildings with solar panels on their roofs under a large sun, and a kite flying above them' })
}

// ---------------------------------------------------------------- Presentation and slide masters

const pptx = new PPTForge()
pptx.layout = 'LAYOUT_WIDE' // 13.33 x 7.5 inches
pptx.title = 'Kite Solar: seed round'
pptx.author = 'PPTForge'
pptx.company = 'Kite Solar'
pptx.theme = { headFontFace: HEAD, bodyFontFace: BODY, colors: { dark1: INK, dark2: MUTED, light2: PAPER, accent1: CORAL, accent2: INDIGO, accent3: TEAL } }

const title = { ...HEADING, name: 'title', type: 'title', x: 0.8, y: 0.5, w: 11.7, h: 0.9, fontSize: 30, align: 'left', valign: 'middle' }
const slideNumber = { x: 11.9, y: 6.95, w: 0.6, h: 0.3, fontFace: BODY, fontSize: 10, color: MUTED, align: 'right', margin: 0 }

pptx.defineSlideMaster({ title: 'COVER', background: { color: PAPER }, objects: [{ placeholder: { options: { ...title, y: 2.05, w: 6, h: 1.3, fontSize: 68 }, text: '' } }], slideNumber })
pptx.defineSlideMaster({ title: 'CONTENT', background: { color: PAPER }, objects: [{ placeholder: { options: title, text: '' } }], slideNumber })

// ---------------------------------------------------------------- 1: Cover
{
	const slide = pptx.addSlide({ masterName: 'COVER', title: 'Kite Solar' })
	addSkyline(slide)
	slide.addText('SEED ROUND', { ...LABEL, shape: 'roundRect', rectRadius: 0.18, x: 0.8, y: 1.2, w: 1.45, h: 0.36, fill: { color: CORAL_TINT }, color: INK, align: 'center', charSpacing: 1 })
	slide.addText([{ text: 'Rooftop solar for the ' }, { text: '40%', options: { bold: true, color: CORAL } }, { text: ' who rent' }], { ...TEXT, x: 0.8, y: 3.5, w: 5.7, h: 0.5, fontSize: 22 })
	slide.addText('We put solar panels on apartment buildings, and share the power between the tenants through an app.', { ...TEXT, x: 0.8, y: 4.2, w: 4.9, h: 0.9, fontSize: 15, color: MUTED, lineSpacingMultiple: 1.1 })
	slide.addShape('line', { x: 0.8, y: 5.95, w: 0.6, h: 0, line: { color: CORAL, width: 2.25 }, decorative: true })
	slide.addText([{ text: 'Raising $4M', options: { bold: true, breakLine: true } }, { text: 'March 2026', options: { color: MUTED } }], { ...TEXT, x: 0.8, y: 6.1, w: 4, h: 0.55, fontSize: 14 })
	slide.addNotes('Four out of ten households rent, so they cannot put solar panels on their roof. Kite Solar does it for the whole building. We are raising a seed round of $4M.')
}

// ---------------------------------------------------------------- 2: Problem
{
	const slide = pptx.addSlide({ masterName: 'CONTENT', title: 'Renters pay rising power bills and cannot go solar' })
	const stats = [
		['people', '40%', 'of households rent their home, and cannot put solar on the roof', 'Company estimate, census data'],
		['trend', '+38%', 'rise of household electricity prices since 2020', 'Company estimate, utility tariffs'],
		['sun', '86%', 'of apartment roofs which suit solar panels are still empty', 'Company estimate, 1,200 roof survey'],
	]
	stats.forEach(([icon, value, label, source], idx) => {
		const x = 0.8 + idx * 4.033
		addCard(slide, x, 1.85, 3.633, 4.4)
		addChip(slide, icon, x + 0.4, 2.25)
		slide.addText(value, { ...HEADING, x: x + 0.4, y: 3.25, w: 2.83, h: 1, fontSize: 60, color: CORAL })
		slide.addText(label, { ...TEXT, x: x + 0.4, y: 4.35, w: 2.83, h: 0.9, fontSize: 16 })
		addRule(slide, x + 0.4, 5.5, 2.83)
		slide.addText(source, { ...TEXT, x: x + 0.4, y: 5.62, w: 2.83, h: 0.3, fontSize: 10.5, color: MUTED, valign: 'middle' })
	})
	addNote(slide, 'All figures on this slide are company estimates for our launch market.')
}

// ---------------------------------------------------------------- 3: Solution
{
	const slide = pptx.addSlide({ masterName: 'CONTENT', title: 'One roof powers the building, and every tenant saves' })
	const steps = [
		['panel', 'Install on the roof', 'Free for the landlord.\nLive within six weeks.'],
		['phone', 'Share through the app', 'Every flat gets its share,\nmetered by the minute.'],
		['dollar', 'Everyone saves', 'Solar costs less than the\ngrid, with no deposit.'],
	]
	steps.forEach(([icon, name, text], idx) => {
		const x = 0.8 + idx * 4.2
		addCard(slide, x, 1.85, 3.3, 2.75, { objectName: `Step ${idx + 1}` })
		addChip(slide, icon, x + 0.3, 2.15)
		slide.addText(`STEP ${idx + 1}`, { ...LABEL, x: x + 2, y: 2.15, w: 1, h: 0.3, align: 'right', charSpacing: 1 })
		slide.addText(name, { ...HEADING, x: x + 0.3, y: 3.15, w: 2.8, h: 0.4, fontSize: 17 })
		slide.addText(text, { ...TEXT, x: x + 0.3, y: 3.62, w: 2.8, h: 0.75, fontSize: 13.5, color: MUTED, lineSpacingMultiple: 1.1 })
		// The arrows stay attached when someone moves a card in PowerPoint
		if (idx > 0) slide.addConnector({ from: `Step ${idx}`, to: `Step ${idx + 1}`, line: { color: CORAL, width: 2, endArrowType: 'triangle' }, altText: `${steps[idx - 1][1]} comes before ${name}` })
	})

	// The saving of one tenant, as a strip under the three steps
	slide.addShape('roundRect', { x: 0.8, y: 5.05, w: 11.7, h: 1.35, rectRadius: 0.16, fill: { color: CORAL_TINT }, decorative: true })
	slide.addText([{ text: 'A typical tenant', options: { bold: true, fontSize: 15, breakLine: true } }, { text: 'pays $98 a month instead of $120', options: { color: MUTED } }], { ...TEXT, x: 1.15, y: 5.4, w: 3.2, h: 0.65, fontSize: 12, valign: 'middle' })
	const savings = [['$22', 'saved every month'], ['$264', 'saved every year'], ['$0', 'paid upfront']]
	savings.forEach(([value, label], idx) => {
		const x = 5 + idx * 2.6
		slide.addShape('line', { x: x - 0.3, y: 5.35, w: 0, h: 0.75, line: { color: CORAL_SOFT, width: 0.75 }, decorative: true })
		slide.addText(value, { ...HEADING, x, y: 5.27, w: 2.1, h: 0.5, fontSize: 28 })
		slide.addText(label, { ...TEXT, x, y: 5.82, w: 2.1, h: 0.3, fontSize: 12, color: MUTED, valign: 'middle' })
	})
	addNote(slide, 'Typical tenant: a two-room flat which uses 310 kWh a month.')
}

// ---------------------------------------------------------------- 4: Market
{
	const slide = pptx.addSlide({ masterName: 'CONTENT', title: 'Renters are a $21B market, and $4.6B is open today' })
	// From the whole market to our share: one hue from light to dark
	const markets = [
		{ name: 'TAM · Total market', amount: '$21B', who: '44M households which rent', how: 'at $480 of solar power a year', radius: 2.3, color: CORAL_TINT },
		{ name: 'SAM · Market we can serve', amount: '$4.6B', who: '9.5M of them, in large buildings', how: 'where power sharing is legal', radius: 1.5, color: CORAL_SOFT },
		{ name: 'SOM · Our target', amount: '$120M', who: '250,000 households in five years', how: 'in our first three cities', radius: 0.7, color: CORAL },
	]
	const [centerX, bottom] = [3.1, 6.3]
	slide.addGroup((group) => {
		for (const { radius, color } of markets) group.addShape('ellipse', { x: centerX - radius, y: bottom - radius * 2, w: radius * 2, h: radius * 2, fill: { color }, decorative: true })
	}, { objectName: 'Market sizes', altText: 'Three nested circles: the total market of $21B contains the market we can serve of $4.6B, which contains our target of $120M' })

	markets.forEach(({ name, amount, who, how, radius }, idx) => {
		// A leader line from the top of each circle carries its row of text
		const y = bottom - radius * 2
		addRule(slide, centerX, y, 12.5 - centerX, MUTED)
		slide.addShape('ellipse', { x: centerX - 0.05, y: y - 0.05, w: 0.1, h: 0.1, fill: { color: INK }, decorative: true })
		slide.addText(name, { ...LABEL, x: 6.6, y: y + 0.2, w: 5.9, h: 0.3 })
		slide.addText(amount, { ...HEADING, x: 6.6, y: y + 0.55, w: 2.5, h: 0.75, fontSize: 40, color: idx === 2 ? CORAL : INK })
		slide.addText([{ text: who, options: { breakLine: true } }, { text: how, options: { color: MUTED } }], { ...TEXT, x: 9.2, y: y + 0.55, w: 3.3, h: 0.75, fontSize: 13.5, valign: 'middle', lineSpacingMultiple: 1.15 })
	})
	addNote(slide, '$480 a year is the $40 a month we earn per household today. Company estimates.')
}

// ---------------------------------------------------------------- 5: Traction
{
	const slide = pptx.addSlide({ masterName: 'CONTENT', title: 'Monthly recurring revenue has tripled since July' })
	const last = MRR.length - 1
	addCard(slide, 0.8, 1.85, 7.6, 4.65)
	slide.addText('Monthly recurring revenue ($ thousand)', { ...LABEL, x: 1.15, y: 2.1, w: 6, h: 0.3 })
	slide.addChart(
		'bar',
		// Only the first and the last bar have a label, as these two make the point
		[{ name: 'MRR ($k)', labels: MONTHS, values: MRR, color: CORAL_SOFT, pointColors: MRR.map((_, idx) => (idx === last ? CORAL : null)), dataLabels: MRR.map((_, idx) => (idx === 0 || idx === last ? null : '')) }],
		{
			x: 1, y: 2.5, w: 7.2, h: 3.85, barGapWidthPct: 55, altText: `Bar chart: monthly recurring revenue grew every month, from $${MRR[0]}k in July 2025 to $${MRR[last]}k in February 2026`,
			showValue: true, dataLabelPosition: 'outEnd', dataLabelFormatCode: '$0"k"', dataLabelFontFace: BODY, dataLabelFontSize: 12, dataLabelFontBold: true, dataLabelColor: INK,
			catAxisLabelFontFace: BODY, catAxisLabelFontSize: 11, catAxisLabelColor: MUTED, catAxisLineColor: LINE,
			valAxisLabelFontFace: BODY, valAxisLabelFontSize: 10.5, valAxisLabelColor: MUTED, valAxisLabelFormatCode: '$0"k"', valAxisLineShow: false, valAxisMinVal: 0, valAxisMaxVal: 140, valAxisMajorUnit: 20, valGridLine: { color: LINE, size: 0.75 },
		}
	)

	const milestones = [['building', '42', 'buildings with panels live'], ['people', '2,950', 'tenant households on the app'], ['heart', '0.6%', 'monthly churn of tenants']]
	milestones.forEach(([icon, value, label], idx) => {
		const y = 1.85 + idx * 1.55
		if (idx > 0) addRule(slide, 8.9, y, 3.6)
		addChip(slide, icon, 8.9, y + 0.42)
		slide.addText(value, { ...HEADING, x: 9.9, y: y + 0.3, w: 2.6, h: 0.6, fontSize: 32 })
		slide.addText(label, { ...TEXT, x: 9.9, y: y + 0.92, w: 2.6, h: 0.3, fontSize: 12.5, color: MUTED, valign: 'middle' })
	})
	addNote(slide, 'July 2025 to February 2026, from management accounts which are not audited.')
	slide.addNotes('Every household pays about $40 a month: 2,950 households make $118k of monthly recurring revenue.')
}

// ---------------------------------------------------------------- 6: The ask
{
	const slide = pptx.addSlide({ masterName: 'CONTENT', title: '$4M takes us from 42 to 250 buildings in 18 months' })
	addCard(slide, 0.8, 1.85, 5.2, 4.65)
	slide.addText('Use of funds', { ...LABEL, x: 1.15, y: 2.1, w: 3, h: 0.3 })
	slide.addChart(
		'doughnut',
		[{ name: 'Use of funds', labels: FUNDS.map(({ name }) => name), values: FUNDS.map(({ share }) => share) }],
		{ x: 2.1, y: 2.45, w: 2.6, h: 2.6, holeSize: 66, chartColors: FUNDS.map(({ color }) => color), dataBorder: { pt: 2.5, color: WHITE }, showPercent: false, showLegend: false, altText: `Doughnut chart: ${FUNDS.map(({ name, share }) => `${share}% of the $4M is for ${name.toLowerCase()}`).join(', ')}` }
	)
	slide.addText([{ text: '$4M', options: { ...HEADING, fontSize: 30, breakLine: true } }, { text: 'seed round', options: { fontSize: 11, color: MUTED } }], { ...TEXT, x: 2.65, y: 3.3, w: 1.5, h: 0.9, align: 'center', valign: 'middle' })
	// The legend, with the amounts which the chart does not show
	FUNDS.forEach(({ name, share, color }, idx) => {
		const [x, y] = [1.15 + (idx % 2) * 2.4, 5.3 + Math.floor(idx / 2) * 0.55]
		slide.addShape('ellipse', { x, y: y + 0.05, w: 0.14, h: 0.14, fill: { color }, decorative: true })
		slide.addText([{ text: `${share}%  `, options: { bold: true } }, { text: name, options: { breakLine: true } }, { text: `$${((share * 4) / 100).toFixed(1)}M`, options: { color: MUTED } }], { ...TEXT, x: x + 0.25, y, w: 2.05, h: 0.45, fontSize: 11.5 })
	})

	addCard(slide, 6.4, 1.85, 6.1, 4.65)
	slide.addText('The next 18 months', { ...LABEL, x: 6.75, y: 2.1, w: 3, h: 0.3 })
	const milestones = [['Jun 2026', 'Round closes', '$4M seed'], ['Dec 2026', '100 buildings', '$280k MRR'], ['Jun 2027', 'Second city', '170 buildings'], ['Dec 2027', '250 buildings', '$700k MRR, ready\nfor Series A']]
	const at = (idx) => 7.425 + idx * 1.35
	slide.addGroup((group) => {
		group.addShape('line', { x: at(0), y: 3.6, w: at(3) - at(0), h: 0, line: { color: CORAL_SOFT, width: 2 }, decorative: true })
		milestones.forEach((_, idx) => {
			// The goal is the only dot which is filled
			const size = idx === 3 ? 0.34 : 0.24
			group.addShape('ellipse', { x: at(idx) - size / 2, y: 3.6 - size / 2, w: size, h: size, fill: { color: idx === 3 ? CORAL : WHITE }, line: { color: CORAL, width: 2 }, decorative: true })
		})
	}, { objectName: 'Timeline', altText: `Timeline of four milestones: ${milestones.map(([date, name]) => `${name.toLowerCase()} in ${date}`).join(', ')}` })
	milestones.forEach(([date, name, text], idx) => {
		const box = { x: at(idx) - 0.65, w: 1.3, align: 'center' }
		slide.addText(date, { ...LABEL, ...box, y: 3, h: 0.3, fontSize: 11 })
		slide.addText(name, { ...HEADING, ...box, y: 3.92, h: 0.32, fontSize: 13 })
		slide.addText(text, { ...TEXT, ...box, y: 4.28, h: 0.5, fontSize: 11, color: MUTED })
	})
	slide.addText('Revenue grows from $118k to $700k a month', { ...TEXT, shape: 'roundRect', rectRadius: 0.14, x: 6.75, y: 5.45, w: 5.4, h: 0.7, fill: { color: CORAL_TINT }, fontSize: 13.5, bold: true, align: 'center', valign: 'middle' })
	addNote(slide, 'Plan as of March 2026. The numbers of buildings are totals.')
	slide.addNotes('The round pays for 208 more buildings. At $2,800 of monthly revenue for each building, 250 buildings make $700k a month.')
}

const fileName = await pptx.writeFile({ fileName: fileURLToPath(new URL('pitch-deck.pptx', import.meta.url)) })
const issues = [...pptx.checkLayout(), ...pptx.checkAccessibility()]
if (issues.length > 0) console.table(issues)
console.log(`Created ${fileName}`)
