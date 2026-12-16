/**
 * Creates the architecture review of a made-up checkout platform, to show that diagrams can be code.
 * Boxes are joined by connectors, so the arrows follow when someone moves a box in PowerPoint
 *
 * Usage: `node examples/architecture.mjs`
 * Output: `examples/architecture.pptx`
 */
import { fileURLToPath } from 'node:url'
import PPTForge from '../dist/pptforge.mjs' // in your own project: import PPTForge from 'pptforge'
import { addIcon } from './icons.mjs'

// Stop at the first mistake, such as an option which does not exist
PPTForge.onWarning = (message) => { throw new Error(message) }

const PAPER = 'F8FAFC'
const WHITE = 'FFFFFF'
const INK = '0F172A'
const MUTED = '64748B'
const LINE = 'CBD5E1'
const VIOLET = '7C3AED'
const CYAN = '0891B2'
const GREEN = '16A34A'
const AMBER = 'D97706' // only for warnings and risks
const TINT = { [VIOLET]: 'EDE9FE', [CYAN]: 'CFFAFE', [GREEN]: 'DCFCE7', [AMBER]: 'FEF3C7', [MUTED]: PAPER }
/** One hue from light to dark, for series which are in an order such as p50, p95 and p99 */
const RAMP = ['C4B5FD', '8B5CF6', '5B21B6']
const SANS = 'Tahoma'
const MONO = 'Courier New' // names of services, endpoints and numbers in diagrams


/** What happens when a customer pays. The diagram, the request flow and the risks all use these names and numbers */
const STEPS = [
	{ name: 'api-gateway', icon: 'shield', ms: 12, does: 'Checks the session token and the rate limit' },
	{ name: 'cart', icon: 'box', ms: 18, does: 'Locks the cart and reserves the stock' },
	{ name: 'pricing', icon: 'dollar', ms: 35, does: 'Works out totals, tax and discounts' },
	{ name: 'payments', icon: 'lock', ms: 240, does: 'Asks the payment provider to authorize the card' },
	{ name: 'orders', icon: 'truck', ms: 45, does: 'Writes the order and publishes order.placed' },
]
const BUDGET = STEPS.reduce((sum, { ms }) => sum + ms, 0) // 350 ms

// ---------------------------------------------------------------- Presentation and slide masters

const pptx = new PPTForge()
pptx.layout = 'LAYOUT_WIDE' // 13.33 x 7.5 inches
pptx.title = 'Orbit: checkout platform'
pptx.subject = 'Architecture review, Q2 2026'
pptx.author = 'PPTForge'
pptx.company = 'Fernhill Market'
pptx.theme = { headFontFace: SANS, bodyFontFace: SANS, colors: { dark1: INK, accent1: VIOLET, accent2: CYAN, accent3: GREEN, accent4: AMBER } }

const title = { name: 'title', type: 'title', x: 0.8, y: 0.68, w: 11.7, h: 0.75, fontFace: SANS, fontSize: 28, color: INK, align: 'left', valign: 'middle', margin: 0 }
pptx.defineSlideMaster({ title: 'COVER', background: { color: PAPER }, objects: [{ placeholder: { options: { ...title, y: 2.05, w: 5.6, h: 2.2, valign: 'top' }, text: '' } }] })
pptx.defineSlideMaster({
	title: 'CONTENT', background: { color: PAPER }, objects: [{ placeholder: { options: title, text: '' } }],
	slideNumber: { x: 11.9, y: 6.95, w: 0.6, h: 0.3, fontFace: SANS, fontSize: 10, color: MUTED, align: 'right', margin: 0 },
})

// ---------------------------------------------------------------- Helpers

const shadow = { type: 'outer', blur: 12, offset: 3, angle: 90, color: INK, opacity: 0.08 }

/** Content slide with the name of its chapter above the title, and a note at the bottom */
function addSlide (chapter, heading, note) {
	const slide = pptx.addSlide({ masterName: 'CONTENT', title: heading })
	slide.addText(chapter, { x: 0.8, y: 0.42, w: 8, h: 0.25, fontFace: MONO, fontSize: 11, bold: true, color: VIOLET, margin: 0 })
	slide.addText(note, { x: 0.8, y: 6.95, w: 10.5, h: 0.3, fontFace: SANS, fontSize: 10, color: MUTED, margin: 0 })
	return slide
}

/** White card. It is decorative: the text on top of it says what matters */
const addCard = (slide, x, y, w, h, options) => slide.addShape('roundRect', { x, y, w, h, rectRadius: 0.14, fill: { color: WHITE }, shadow, decorative: true, ...options })

/** Icon on a square in the tint of its color */
function addBadge (slide, icon, x, y, color = VIOLET) {
	slide.addShape('roundRect', { x, y, w: 0.46, h: 0.46, rectRadius: 0.1, fill: { color: TINT[color] }, decorative: true })
	addIcon(slide, icon, { x: x + 0.1, y: y + 0.1, size: 0.26, color })
}

/** Tinted box with an icon and one or two sentences. The first sentence is bold */
function addCallout (slide, icon, color, [lead, rest], y, h, x = 0.8, w = 11.7) {
	slide.addText([{ text: lead, options: { bold: true } }, { text: ` ${rest}` }], { shape: 'roundRect', rectRadius: 0.14, x, y, w, h, fill: { color: TINT[color] }, fontFace: SANS, fontSize: 13, color: INK, margin: [6, 14, 6, 58], valign: 'middle' })
	addIcon(slide, icon, { x: x + 0.24, y: y + h / 2 - 0.16, size: 0.32, color })
}

/** Name in the fixed-width font, with a line of normal text below it */
const named = (name, text, size = 13) => [{ text: name, options: { fontFace: MONO, fontSize: size, bold: true, color: INK, breakLine: true } }, { text, options: { fontFace: SANS, fontSize: size - 2, color: MUTED } }]

// ---------------------------------------------------------------- Drawing with SVG paths

/** Isometric view: `u` and `v` are positions on a layer (from -1 to 1), `z` is the height of the layer (inches) */
const iso = ([u, v], z) => [9.75 + (u - v) * 1.2, 4.85 + (u + v) * 0.69 - z]

/** Shape through positions on the slide: an open line, or a closed outline with rounded corners when there is a `radius` */
function addPath (target, points, { radius, ...options }) {
	const [xs, ys] = [points.map((point) => point[0]), points.map((point) => point[1])]
	const [x, y] = [Math.min(...xs), Math.min(...ys)]
	const at = (px, py) => `${(px - x).toFixed(3)} ${(py - y).toFixed(3)}`
	// Where the rounding of a corner starts: `radius` away from it, on the way to the next corner
	const near = ([px, py], [qx, qy]) => at(px + ((qx - px) * radius) / Math.hypot(qx - px, qy - py), py + ((qy - py) * radius) / Math.hypot(qx - px, qy - py))
	const svgPath = radius
		? `${points.map((point, idx) => `${idx ? 'L' : 'M'}${near(point, points.at(idx - 1))} Q${at(...point)} ${near(point, points[(idx + 1) % points.length])}`).join(' ')} Z`
		: points.map((point, idx) => `${idx ? 'L' : 'M'}${at(...point)}`).join(' ')
	target.addShape('custGeom', { x, y, w: Math.max(...xs) - x, h: Math.max(...ys) - y, svgPath, decorative: true, ...options })
}

/** Square which lies flat on a layer: the layers themselves, and the tiles on them */
const addTile = (target, [u, v], half, z, options) => addPath(target, [[u - half, v - half], [u + half, v - half], [u + half, v + half], [u - half, v + half]].map((corner) => iso(corner, z)), { radius: half * 0.3, ...options })

const RING = [[-0.5, -0.5], [0.5, -0.5], [0.5, 0.5], [-0.5, 0.5], [-0.5, -0.5]]
/** From the bottom to the top: three data stores, four services and one gateway, as on the slide about the system */
const LAYERS = [
	{ color: CYAN, face: [WHITE, TINT[CYAN]], nodes: RING.slice(1, 4), wires: [RING.slice(1, 4)] },
	{ color: RAMP[1], face: [WHITE, TINT[VIOLET]], nodes: RING.slice(1), wires: [RING] },
	{ color: VIOLET, face: [TINT[VIOLET], RAMP[0]], nodes: [[0, 0]], wires: [RING, [[-0.5, 0], [0.5, 0]]] },
]

function addStack (art) {
	// Orbits on the floor, around the stack
	for (const size of [1, 1.3]) art.addShape('ellipse', { x: 9.75 - 3.2 * size, y: 4.95 - 1.85 * size, w: 6.4 * size, h: 3.7 * size, line: { color: LINE, width: 1 }, decorative: true })
	for (const [x, y, color] of [[6.62, 4.57, VIOLET], [11.9, 6.32, CYAN], [13.05, 3.47, RAMP[1]]]) art.addShape('ellipse', { x, y, w: 0.16, h: 0.16, fill: { color }, line: { color: WHITE, width: 1.5 }, decorative: true })

	LAYERS.forEach(({ color, face, nodes, wires }, idx) => {
		const z = idx * 1.2
		const [left, middle] = iso([-1, 1], z)
		// The side of a layer is its outline again, a little lower, and a band which closes the gap at the two outer corners
		addTile(art, [0, 0], 1, z - 0.16, { fill: { color } })
		art.addShape('rect', { x: left + 0.13, y: middle, w: 4.54, h: 0.16, fill: { color }, decorative: true })
		addTile(art, [0, 0], 1, z, { fill: { gradient: { angle: 90, stops: face } }, line: { color: WHITE, width: 1 }, shadow: { ...shadow, blur: 24, offset: 14, opacity: 0.12 } })
		for (const wire of wires) addPath(art, wire.map((point) => iso(point, z)), { line: { color, width: 1.25 } })
		for (const node of nodes) {
			const [x, y] = iso(node, z)
			// The line up to the layer above comes before that layer, which hides the upper part of it
			if (idx < 2) art.addShape('line', { x, y: y - 1.2, w: 0, h: 1.2, line: { color, width: 1.25, dashType: 'sysDash' }, decorative: true })
			addTile(art, node, idx < 2 ? 0.17 : 0.26, z, { fill: { color: WHITE }, line: { color, width: 1 } })
			addTile(art, node, idx < 2 ? 0.07 : 0.12, z, { fill: { color } })
		}
	})
}

// ---------------------------------------------------------------- 1: Cover
{
	const slide = pptx.addSlide({ masterName: 'COVER' })
	slide.addShape('ellipse', { x: 5.75, y: 0, w: 8, h: 7.5, decorative: true, fill: { gradient: { type: 'radial', stops: [{ color: TINT[VIOLET] }, { color: TINT[VIOLET], position: 30 }, { color: TINT[VIOLET], transparency: 100, position: 71 }] } } })
	slide.addGroup(addStack, { objectName: 'Stack', altText: 'Illustration: three layers of a platform on top of each other. One gateway on the top layer, four services in the middle and three data stores at the bottom, joined by thin lines' })

	slide.addText('FERNHILL MARKET  ·  PLATFORM ENGINEERING', { x: 0.8, y: 0.75, w: 6, h: 0.3, fontFace: SANS, fontSize: 11, bold: true, color: MUTED, charSpacing: 2, margin: 0 })
	slide.addText([{ text: 'Orbit', options: { fontSize: 88, bold: true } }, { text: ':', options: { fontSize: 88, bold: true, color: VIOLET, breakLine: true } }, { text: 'checkout platform', options: { fontSize: 36 } }], { placeholder: 'title' })
	slide.addShape('rect', { x: 0.8, y: 4.5, w: 0.7, h: 0.05, fill: { color: VIOLET }, decorative: true })
	slide.addText('Architecture review, Q2 2026', { x: 0.8, y: 4.75, w: 5.6, h: 0.45, fontFace: SANS, fontSize: 20, color: MUTED, margin: 0 })
	slide.addText('25 June 2026 · for the engineering leadership', { x: 0.8, y: 6.55, w: 5.6, h: 0.3, fontFace: MONO, fontSize: 11, color: MUTED, margin: 0 })
	slide.addNotes('Orbit is the platform behind every checkout of the shop. Twenty minutes: how it is built, how reliable it is, how we ship it, and the four risks we want a decision on.')
}

// ---------------------------------------------------------------- 2: System overview
{
	const slide = addSlide('02 / SYSTEM OVERVIEW', 'One gateway and four services carry every checkout', 'Every arrow is a connector between two named boxes: move a box in PowerPoint, and its arrows follow')
	const [top, rowH, pitch] = [2.2, 0.84, 1.11] // rows of the diagram, which all four columns share

	const addZone = (label, x, w, color) => {
		slide.addShape('roundRect', { x, y: 1.7, w, h: 4.9, rectRadius: 0.16, decorative: true, ...(color ? { fill: { color: TINT[color] } } : { line: { color: LINE, width: 1, dashType: 'dash' } }) })
		slide.addText(label, { x: x + 0.2, y: 1.84, w: w - 0.4, h: 0.25, fontFace: SANS, fontSize: 10, bold: true, color: INK, charSpacing: 1.5, margin: 0 })
	}
	/** The text is inside the box, and the `objectName` is what connectors refer to */
	const addNode = (name, text, icon, color, x, row, w = 2.3) => {
		slide.addText(named(name, text, 12.5), { shape: 'roundRect', rectRadius: 0.12, x, y: top + row * pitch, w, h: rowH, objectName: name, fill: { color: WHITE }, line: { color: LINE, width: 0.75 }, margin: [0, 4, 0, 54], valign: 'middle' })
		addBadge(slide, icon, x + 0.16, top + row * pitch + 0.19, color)
	}

	addZone('CLIENTS', 0.8, 2.3)
	addNode('web', 'Shop website', 'globe', MUTED, 1, 1, 1.9)
	addNode('mobile', 'Phone apps', 'phone', MUTED, 1, 2, 1.9)

	// The gateway is two rows high, so its middle is the middle of the diagram
	addZone('EDGE', 3.7, 2.2, VIOLET)
	slide.addText(named('api-gateway', 'Sign-in, rate limits\nand routing', 12.5), { shape: 'roundRect', rectRadius: 0.12, x: 3.9, y: top + pitch, w: 1.8, h: pitch + rowH, objectName: 'api-gateway', fill: { color: WHITE }, line: { color: VIOLET, width: 1.25 }, margin: [70, 4, 0, 4], align: 'center', valign: 'top' })
	addBadge(slide, 'shield', 4.57, top + pitch + 0.42)

	addZone('SERVICES', 6.5, 2.7, CYAN)
	const roles = ['Baskets and stock', 'Totals and tax', 'Authorizes cards', 'Places the order']
	STEPS.slice(1).forEach(({ name, icon }, row) => addNode(name, roles[row], icon, CYAN, 6.7, row))

	// Three stores next to four services: the one in the middle is on the same line as the gateway
	addZone('DATA STORES', 9.8, 2.7, GREEN)
	addNode('cart-cache', 'Cache, in memory', 'bolt', GREEN, 10, 0)
	addNode('checkout-db', 'Database, SQL', 'database', GREEN, 10, 1.5)
	addNode('order-events', 'Event stream', 'message', GREEN, 10, 3)

	// Lines which share a part all start at one box or all end at one box, so the diagram can be read in one way only
	const links = [
		['web', 'api-gateway', 'calls'], ['mobile', 'api-gateway', 'calls'],
		...STEPS.slice(1).map(({ name }) => ['api-gateway', name, 'sends requests to']),
		['cart', 'cart-cache', 'keeps carts in'], ['pricing', 'checkout-db', 'reads prices from'], ['payments', 'checkout-db', 'writes payments to'], ['orders', 'checkout-db', 'writes orders to'],
		['checkout-db', 'order-events', 'publishes changes to'],
	]
	for (const [from, to, verb] of links) slide.addConnector({ from, to, type: 'elbow', line: { color: MUTED, width: 1.25, endArrowType: 'triangle' }, altText: `${from} ${verb} ${to}` })
	slide.addNotes('Read it from left to right. The database publishes its changes to the event stream, so no service has to write to two places.')
}

// ---------------------------------------------------------------- 3: Request flow
{
	const slide = addSlide('03 / REQUEST FLOW', 'The payment provider takes 240 of our 350 ms budget', 'Budgets are for the 95th percentile, measured at the gateway')
	slide.addText('POST /v1/checkout/pay', { shape: 'roundRect', rectRadius: 0.18, x: 0.8, y: 1.7, w: 2.5, h: 0.36, fontFace: MONO, fontSize: 12, bold: true, color: INK, fill: { color: TINT[VIOLET] }, align: 'center', margin: 0 })
	slide.addText(`A customer presses Pay. The answer has to be there within ${BUDGET} ms.`, { x: 3.5, y: 1.7, w: 9, h: 0.36, fontFace: SANS, fontSize: 14, color: MUTED, margin: 0 })

	STEPS.forEach(({ name, icon, ms, does }, idx) => {
		const [x, w] = [0.8 + idx * 2.43, 1.98]
		const color = ms > 100 ? AMBER : VIOLET // amber marks the slow step
		addCard(slide, x, 2.4, w, 1.9, { objectName: `Step ${idx + 1}`, ...(ms > 100 ? { line: { color, width: 1.5 } } : {}) })
		slide.addText(String(idx + 1), { shape: 'ellipse', x: x + 0.2, y: 2.6, w: 0.42, h: 0.42, fill: { color: TINT[color] }, fontFace: SANS, fontSize: 13, bold: true, color: INK, align: 'center', margin: 0 })
		addIcon(slide, icon, { x: x + w - 0.5, y: 2.66, size: 0.3, color: MUTED })
		slide.addText(named(name, does, 14), { x: x + 0.2, y: 3.15, w: w - 0.35, h: 1.05, valign: 'top', margin: 0 })
		if (idx > 0) slide.addConnector({ from: `Step ${idx}`, to: `Step ${idx + 1}`, line: { color: MUTED, width: 1.5, endArrowType: 'triangle' }, altText: `Step ${idx} is followed by step ${idx + 1}` })

		// The budget of the step, and a bar for its share of the whole
		slide.addText([{ text: String(ms), options: { fontSize: 26, bold: true, color: INK } }, { text: ' ms', options: { fontSize: 14, color: MUTED } }], { x, y: 4.55, w, h: 0.5, fontFace: MONO, margin: 0 })
		slide.addShape('rect', { x, y: 5.12, w, h: 0.1, fill: { color: LINE, transparency: 50 }, decorative: true })
		slide.addShape('rect', { x, y: 5.12, w: (w * ms) / BUDGET, h: 0.1, fill: { color }, decorative: true })
		slide.addText(`${Math.round((ms / BUDGET) * 100)}% of the budget`, { x, y: 5.28, w, h: 0.25, fontFace: SANS, fontSize: 10, color: MUTED, margin: 0 })
	})
	addCallout(slide, 'clock', AMBER, ['Step 4 is the slow one.', 'It waits for the payment provider, outside of our network. The other four steps need 110 ms together.'], 5.8, 0.8)
	slide.addNotes('The only step we do not control is the one which takes two thirds of the time.')
}

// ---------------------------------------------------------------- 4: Reliability
{
	const slide = addSlide('04 / RELIABILITY', 'Latency keeps falling, but p99 is still above target', 'Latency of POST /v1/checkout/pay at the gateway. Weeks from 30 March to 21 June 2026')
	const heading = { h: 0.3, fontFace: SANS, fontSize: 13, bold: true, color: INK, margin: 0 }
	const latency = {
		p50: [148, 146, 143, 141, 138, 136, 133, 131, 128, 127, 126, 125],
		p95: [418, 409, 401, 392, 384, 375, 366, 358, 350, 346, 342, 338],
		p99: [1010, 992, 1004, 968, 951, 940, 915, 897, 872, 861, 853, 846],
	}
	addCard(slide, 0.8, 1.7, 6.3, 4.9)
	slide.addText('Latency per week (ms)', { ...heading, x: 1.05, y: 1.9, w: 5.8 })
	slide.addChart(
		'line',
		Object.entries(latency).map(([name, values], idx) => ({ name, labels: values.map((_, week) => `W${week + 1}`), values, color: RAMP[idx] })),
		{
			x: 0.95, y: 2.3, w: 6, h: 4.15, altText: 'Line chart of the latency per week for 12 weeks: p50 fell from 148 to 125 ms, p95 from 418 to 338 ms and p99 from 1010 to 846 ms',
			lineSize: 2.25, lineDataSymbol: 'none', legendPos: 'b', legendFontFace: SANS, legendFontSize: 11, legendColor: MUTED,
			catAxisLabelFontFace: SANS, catAxisLabelFontSize: 10, catAxisLabelColor: MUTED, catAxisLineColor: LINE, catAxisMajorTickMark: 'none',
			valAxisLabelFontFace: SANS, valAxisLabelFontSize: 10, valAxisLabelColor: MUTED, valAxisLineShow: false, valAxisMajorTickMark: 'none',
			valAxisMinVal: 0, valAxisMaxVal: 1200, valAxisMajorUnit: 200, valGridLine: { color: LINE, size: 0.75 },
		}
	)

	// "Last 30 days" is the mean of the last four weeks of the chart
	const objectives = [['Availability', '99.95%', '99.97%'], ['Latency, p95', '350 ms', '344 ms'], ['Latency, p99', '800 ms', '858 ms', AMBER], ['Payment success', '99.90%', '99.94%']]
	const [rule, none] = [{ pt: 0.75, color: LINE }, { type: 'none' }]
	const head = (text, align = 'right') => ({ text, options: { align, bold: true, fontSize: 11, color: MUTED, border: [none, none, { pt: 1, color: INK }, none] } })
	addCard(slide, 7.4, 1.7, 5.1, 3.75)
	slide.addText('Service level objectives', { ...heading, x: 7.65, y: 1.9, w: 4.6 })
	slide.addTable(
		[
			[head('Objective', 'left'), head('Target'), head('Last 30 days'), head('Status', 'center')],
			...objectives.map(([name, target, actual, missed]) => [
				name, { text: target, options: { align: 'right' } }, { text: actual, options: { align: 'right', bold: Boolean(missed) } },
				{ text: missed ? 'Missed' : 'Met', options: { align: 'center', bold: true, fill: { color: TINT[missed ?? GREEN] } } },
			]),
		],
		{ x: 7.65, y: 2.3, w: 4.6, colW: [1.7, 0.8, 1.25, 0.85], rowH: 0.58, headerRow: true, fontFace: SANS, fontSize: 12, color: INK, valign: 'middle', border: [none, none, rule, none], altText: 'Four service level objectives. Three are met. The p99 latency was 858 ms against a target of 800 ms' }
	)
	addCallout(slide, 'target', AMBER, ['58 ms to go.', 'The slowest requests wait for the payment provider.'], 5.7, 0.9, 7.4, 5.1)
	slide.addNotes('Three of four objectives are met. p99 improves by about 15 ms a week, which is not fast enough to reach 800 ms this quarter.')
}

// ---------------------------------------------------------------- 5: Delivery pipeline
{
	const slide = addSlide('05 / DELIVERY PIPELINE', 'A commit is live in 35 minutes, 15 of them in canary', 'Median of the 164 deployments of the last four weeks')
	const stages = [
		{ name: 'commit', icon: 'code', minutes: 1, does: 'Lint, types and a scan for secrets' },
		{ name: 'build', icon: 'box', minutes: 4, does: 'One signed container image' },
		{ name: 'test', icon: 'check', minutes: 9, does: '2,140 unit and contract tests' },
		{ name: 'canary', icon: 'target', minutes: 15, does: '5% of the traffic, and an automatic rollback' },
		{ name: 'production', icon: 'rocket', minutes: 6, does: 'Three regions, one at a time' },
	]
	const [pitch, point, scale] = [2.286, 0.35, 0.32] // `scale` is the width of a minute on the bar
	addCard(slide, 0.8, 4.2, 11.7, 1.3)
	slide.addText('Where the 35 minutes go', { x: 1.05, y: 4.35, w: 6, h: 0.3, fontFace: SANS, fontSize: 13, bold: true, color: INK, margin: 0 })

	let start = 0
	stages.forEach(({ name, icon, minutes, does }, idx) => {
		const x = 0.8 + idx * pitch
		const isLongest = name === 'canary'
		// Each chevron ends in the notch of the next one. Their names are separate, so that no two text boxes overlap
		slide.addShape(idx ? 'chevron' : 'homePlate', { x, y: 1.75, w: pitch + point - 0.08, h: 0.7, fill: { color: isLongest ? VIOLET : TINT[VIOLET] }, decorative: true })
		addIcon(slide, icon, { x: x + 0.5, y: 1.97, size: 0.26, color: isLongest ? WHITE : VIOLET })
		slide.addText(name, { x: x + 0.88, y: 1.75, w: 1.38, h: 0.7, fontFace: MONO, fontSize: 14, bold: true, color: isLongest ? WHITE : INK, margin: 0 })
		slide.addText([{ text: String(minutes), options: { fontSize: 26, bold: true, color: INK } }, { text: ' min', options: { fontSize: 14, color: MUTED } }], { x: x + 0.5, y: 2.7, w: 1.7, h: 0.5, fontFace: MONO, margin: 0 })
		slide.addText(does, { x: x + 0.5, y: 3.25, w: 1.7, h: 0.6, fontFace: SANS, fontSize: 12, color: MUTED, valign: 'top', margin: 0 })

		slide.addShape('rect', { x: 1.05 + start * scale, y: 4.75, w: minutes * scale - 0.03, h: 0.3, fill: { color: isLongest ? VIOLET : RAMP[0] }, decorative: true })
		slide.addText(String(start), { x: 1.05 + start * scale, y: 5.1, w: 0.3, h: 0.25, fontFace: MONO, fontSize: 10, color: MUTED, margin: 0 })
		start += minutes
	})
	slide.addText(`${start} min`, { x: 11.25, y: 5.1, w: 1, h: 0.25, fontFace: MONO, fontSize: 10, color: MUTED, align: 'right', margin: 0 })
	addCallout(slide, 'refresh', VIOLET, ['41 deployments a week, about 8 on a working day.', 'Each one carries a single change, so a rollback is one step.'], 5.8, 0.8)
	slide.addNotes('The canary is the longest stage because it waits for enough payments to compare error rates.')
}

// ---------------------------------------------------------------- 6: Risks and next steps
{
	const slide = addSlide('06 / RISKS AND NEXT STEPS', 'A single payment provider is the risk to fix first', 'Owners report on these in the reliability review of every month')
	const risks = [
		['One payment provider', 'If it is down, nobody can pay', 'High', 'Payments', '31 Jul'],
		['p99 latency above target', '858 ms against a target of 800 ms', 'Medium', 'Payments', '15 Aug'],
		['The cache has no replica', 'A failure empties every open cart', 'Medium', 'Platform', '31 Aug'],
		['A slow canary', '15 of 35 minutes, also for urgent fixes', 'Low', 'Delivery', '30 Sep'],
	]
	const [rule, none] = [{ pt: 0.75, color: LINE }, { type: 'none' }]
	const head = (text) => ({ text, options: { bold: true, fontSize: 11, color: MUTED, border: [none, none, { pt: 1, color: INK }, none] } })
	addCard(slide, 0.8, 1.7, 7.2, 4.9)
	slide.addTable(
		[
			['Risk', 'Impact', 'Owner', 'Due'].map(head),
			...risks.map(([risk, effect, impact, owner, due], idx) => [
				{ text: [{ text: risk, options: { bold: true, breakLine: true } }, { text: effect, options: { fontSize: 11, color: MUTED } }] },
				{ text: impact, options: impact === 'High' ? { bold: true, fill: { color: TINT[AMBER] } } : {} }, owner, due,
			].map((cell) => (idx === risks.length - 1 ? { ...(typeof cell === 'string' ? { text: cell } : cell), options: { ...cell.options, border: none } } : cell))),
		],
		{ x: 1.05, y: 1.9, w: 6.7, colW: [3.6, 0.95, 1.15, 1], rowH: [0.45, 1, 1, 1, 1], headerRow: true, fontFace: SANS, fontSize: 13, color: INK, valign: 'middle', border: [none, none, rule, none], altText: 'Four open risks with their impact, owner and due date. The single payment provider is the only one with a high impact' }
	)

	const next = [
		['Add a second payment provider', 'Send 10% of the payments through it by 31 July, with automatic failover.'],
		['Take the fraud check off the request', 'Run it after the authorization: about 60 ms less at p99.'],
		['Give the cache a replica', 'A second node in another zone, so that open carts survive a failure.'],
	]
	next.forEach(([step, text], idx) => {
		const y = 1.7 + idx * 1.715
		addCard(slide, 8.4, y, 4.1, 1.47)
		slide.addText(String(idx + 1), { shape: 'ellipse', x: 8.62, y: y + 0.525, w: 0.42, h: 0.42, fill: { color: VIOLET }, fontFace: SANS, fontSize: 13, bold: true, color: WHITE, align: 'center', margin: 0 })
		slide.addText([{ text: step, options: { fontSize: 14, bold: true, color: INK, breakLine: true } }, { text, options: { fontSize: 12, color: MUTED } }], { x: 9.22, y: y + 0.16, w: 3.1, h: 1.15, fontFace: SANS, valign: 'middle', margin: 0 })
	})
	slide.addNotes('We ask for a decision on the second payment provider today. The other two steps are already planned.')
}

const fileName = await pptx.writeFile({ fileName: fileURLToPath(new URL('architecture.pptx', import.meta.url)) })
const issues = [...pptx.checkLayout(), ...pptx.checkAccessibility()]
if (issues.length > 0) console.table(issues)
console.log(`Created ${fileName}`)
