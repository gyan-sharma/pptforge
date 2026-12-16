/**
 * Creates a presentation about the planets, using the main features of PPTForge.
 * Everything on the slides is a native object, so there is not a single picture in the file
 *
 * Usage: `npm run example`
 * Output: `examples/showcase.pptx`
 *
 * Facts: https://nssdc.gsfc.nasa.gov/planetary/factsheet/ and https://science.nasa.gov/universe/stars/types/
 */
import { fileURLToPath } from 'node:url'
import PPTForge from '../dist/pptforge.mjs' // in your own project: import PPTForge from 'pptforge'

const INK = '1B1233'
const NIGHT = '130C26'
const MUTED = '6B6285'
const MIST = 'B9B0D0'
const PAPER = 'F7F5FB'
const WHITE = 'FFFFFF'
const SERIF = 'Georgia'
const SANS = 'Arial'

/** `bands` are the colors from pole to pole, `color` is used in charts and tables */
const PLANETS = [
	{ name: 'Mercury', color: '9C8F86', bands: ['CFC4B8', '9C8F86', '6F645E'], diameter: 4879, distance: 57.9, rotation: '58.6 days', orbit: 88, temperature: 167 },
	{ name: 'Venus', color: 'E89A2B', bands: ['FBE3A6', 'F0B95B', 'F7D48C', 'D98E35'], diameter: 12104, distance: 108.2, rotation: '243 days', orbit: 224.7, temperature: 464 },
	{ name: 'Earth', color: '2F7FD6', bands: ['DDF1FF', '4FA6EE', '2F7FD6', '3FA38C', '1F5FB0'], diameter: 12756, distance: 149.6, rotation: '23.9 hours', orbit: 365.2, temperature: 15 },
	{ name: 'Mars', color: 'CF4F35', bands: ['F6B38C', 'E2683F', 'B53E2A'], diameter: 6792, distance: 228, rotation: '24.6 hours', orbit: 687, temperature: -65 },
	{ name: 'Jupiter', color: 'C8683F', bands: ['B98A6B', 'F3DDC0', 'C9764C', 'F8E8D0', 'E9B58A', 'B85C3A', 'F5DEBF', 'D99A70', 'F1D3AE', 'A87757'], diameter: 142984, distance: 778.5, rotation: '9.9 hours', orbit: 4331, temperature: -110 },
	{ name: 'Saturn', color: 'DDB35A', bands: ['C9A35F', 'F3DCA0', 'E3BE74', 'FBEBC0', 'EBCB86', 'F6DDA2', 'CFA662', 'B98F52'], diameter: 120536, distance: 1432, rotation: '10.7 hours', orbit: 10747, temperature: -140 },
	{ name: 'Uranus', color: '4FB9C4', bands: ['C9F3F2', '8FDDE0', '6CC9D2', '4FB3C2'], diameter: 51118, distance: 2867, rotation: '17.2 hours', orbit: 30589, temperature: -195 },
	{ name: 'Neptune', color: '4461DB', bands: ['9DB8FF', '5F82F2', '4461DB', '2E43B0'], diameter: 49528, distance: 4515, rotation: '16.1 hours', orbit: 59800, temperature: -200 },
]
const planet = Object.fromEntries(PLANETS.map((item) => [item.name, item]))

// ---------------------------------------------------------------- Drawing with shapes

/** Circle around a center. Anything that can have a `fill` can have a gradient, with a transparency for each color */
const circle = (target, x, y, size, options) => target.addShape('ellipse', { x: x - size / 2, y: y - size / 2, w: size, h: size, decorative: true, ...options })
/** Radial gradients end in the corners of a shape, so the edge of a circle is at 71% */
const radial = (...colors) => ({ gradient: { type: 'radial', stops: colors.map((color, idx) => ({ ...(typeof color === 'string' ? { color } : color), position: (idx / (colors.length - 1)) * 71 })) } })

function addGlow (target, x, y, size, color, transparency = 45) {
	circle(target, x, y, size, { fill: radial({ color, transparency }, { color, transparency: 50 + transparency / 2 }, { color, transparency: 88 }, { color, transparency: 100 }) })
}

/** Half of a ring, so the planet can be between the back and the front of it */
function addHalfRing (target, x, y, outer, inner, tilt, color, isFront) {
	const overlap = 0.005
	const [w, h, gap] = [outer, (outer * tilt) / 2, (outer - inner) / 2]
	const edge = isFront ? 0 : h + overlap
	const base = isFront ? overlap : h
	const sweep = isFront ? -180 : 180
	const arc = (size, px, stAng, swAng) => ({ x: px, y: base, curve: { type: 'arc', wR: size / 2, hR: (size * tilt) / 2, stAng, swAng } })
	target.addShape('custGeom', {
		x: x - outer / 2, y: isFront ? y - overlap : y - h, w, h: h + overlap, fill: { color }, decorative: true,
		points: [
			{ x: 0, y: edge, moveTo: true }, { x: 0, y: base }, arc(outer, w, 180, sweep), { x: w, y: edge },
			{ x: w - gap, y: edge }, { x: w - gap, y: base }, arc(inner, gap, 0, -sweep), { x: gap, y: edge }, { close: true },
		],
	})
}

function addPlanet (slide, { name, bands }, x, y, size, options = {}) {
	const rings = name === 'Saturn' ? [[2.3, 2.02, 'B99C6B'], [1.97, 1.62, 'EAD3A0'], [1.6, 1.42, 'CDB07A'], [1.4, 1.28, '8F7650']] : []
	slide.addGroup((group) => {
		for (const [outer, inner, color] of rings) addHalfRing(group, x, y, outer * size, inner * size, 0.26, color, false)
		circle(group, x, y, size, { fill: { gradient: { angle: 90, stops: bands } } })
		// The night side
		circle(group, x, y, size, { fill: { gradient: { angle: options.shade ?? 25, stops: [{ color: NIGHT, transparency: 100 }, { color: NIGHT, transparency: 88, position: 42 }, { color: NIGHT, transparency: 12 }] } } })
		for (const [outer, inner, color] of rings) addHalfRing(group, x, y, outer * size, inner * size, 0.26, color, true)
	}, { objectName: `!!${name}`, altText: name, rotate: options.rotate })
}

// ---------------------------------------------------------------- Presentation and slide masters

const pptx = new PPTForge()
pptx.layout = 'LAYOUT_WIDE' // 13.33 x 7.5 inches
pptx.title = 'The Planets'
pptx.author = 'PPTForge'
pptx.theme = { headFontFace: SERIF, bodyFontFace: SANS, colors: { dark1: INK, accent1: planet.Jupiter.color, accent2: planet.Venus.color, accent3: planet.Neptune.color, accent4: planet.Uranus.color } }

// Always the same stars, at positions which look random
const random = (seed) => (Math.sin(seed * 127.1) * 43758.5453) % 1
const stars = Array.from({ length: 110 }, (_, idx) => {
	const size = 0.015 + Math.abs(random(idx + 3)) ** 3 * 0.045
	return { shape: { type: 'ellipse', options: { x: Math.abs(random(idx + 1)) * 13.3, y: Math.abs(random(idx + 200)) * 7.45, w: size, h: size, fill: { color: idx % 7 ? WHITE : 'FFD9A0', transparency: 15 + Math.abs(random(idx + 50)) * 65 } } } }
})

const title = { name: 'title', type: 'title', x: 0.8, y: 0.5, w: 11.7, h: 0.9, fontFace: SERIF, fontSize: 32, align: 'left', valign: 'middle', margin: 0 }
const slideNumber = { x: 11.9, y: 6.95, w: 0.6, h: 0.3, fontFace: SANS, fontSize: 10, align: 'right', margin: 0 }

pptx.defineSlideMaster({ title: 'NIGHT', background: { color: NIGHT }, objects: [...stars, { placeholder: { options: { ...title, color: WHITE }, text: '' } }], slideNumber: { ...slideNumber, color: MIST } })
pptx.defineSlideMaster({ title: 'PAPER', background: { color: PAPER }, objects: [{ placeholder: { options: { ...title, color: INK }, text: '' } }], slideNumber: { ...slideNumber, color: MUTED } })

const addNote = (slide, text, color = MUTED) => slide.addText(text, { x: 0.8, y: 6.95, w: 10, h: 0.3, fontFace: SANS, fontSize: 10, color, margin: 0 })

// ---------------------------------------------------------------- 1: Cover
{
	const slide = pptx.addSlide({ masterName: 'NIGHT' })
	addGlow(slide, 9.1, 4.05, 12, '8A4FD0', 40)
	addPlanet(slide, planet.Saturn, 9.1, 4.05, 4.1, { rotate: -20, shade: 45 })
	addPlanet(slide, planet.Neptune, 12.35, 6.35, 0.42)
	slide.addText('The\nPlanets', { placeholder: 'title', x: 0.8, y: 0.85, w: 6, h: 2.6, fontSize: 76, valign: 'top' })
	slide.addText('A short tour of the Solar System,\nwritten in JavaScript', { x: 0.85, y: 3.6, w: 5, h: 0.8, fontFace: SANS, fontSize: 17, color: 'CFC7E3', margin: 0, valign: 'top' })
	slide.addNotes('Speaker notes are supported as well.')
	slide.transition = { type: 'fade' }
}

// ---------------------------------------------------------------- 2: Shapes and groups
{
	const slide = pptx.addSlide({ masterName: 'NIGHT', title: 'Eleven Earths fit side by side across Jupiter' })
	const scale = 2.7 / planet.Jupiter.diameter
	const sun = 1392000 * scale // everything has the right size, so only the edge of the Sun fits on the slide
	circle(slide, 0.45 - sun / 2, 3.75, sun, { fill: { gradient: { angle: 0, stops: ['FFD777', { color: 'FFC04D', position: 98 }, 'FF8A2B'] } } })

	const positions = [1.3, 2.15, 3, 3.8, 5.65, 8.55, 10.6, 11.85]
	PLANETS.forEach((item, idx) => {
		const x = positions[idx]
		addPlanet(slide, item, x, 3.75, item.diameter * scale, { rotate: item.name === 'Saturn' ? -35 : undefined })
		slide.addText(
			[
				{ text: item.name, options: { color: WHITE, fontSize: 13, fontFace: SERIF, breakLine: true } },
				{ text: `${item.diameter.toLocaleString('en-US')} km`, options: { color: MIST, fontSize: 10, fontFace: SANS } },
			],
			{ x: x - 0.7, y: 5.75, w: 1.4, h: 0.55, align: 'center', valign: 'top', margin: 0 }
		)
	})
	addNote(slide, 'Diameters are to scale, distances are not. Source: NASA Planetary Fact Sheet', MIST)
	// Saturn and Neptune fly from their position on the cover to this one
	slide.transition = { type: 'morph', duration: 1.5 }
}

// ---------------------------------------------------------------- 3: Charts
{
	const slide = pptx.addSlide({ masterName: 'PAPER', title: 'Venus is the hottest planet, and Jupiter the heaviest' })
	const heading = { fontFace: SANS, fontSize: 13, bold: true, color: MUTED, margin: 0, h: 0.3, y: 1.65 }
	slide.addText('Mean temperature (°C)', { ...heading, x: 0.8, w: 7 })
	slide.addChart(
		'bar',
		[{ name: 'Mean temperature (°C)', labels: PLANETS.map(({ name }) => name), values: PLANETS.map(({ temperature }) => temperature), color: 'C9C2DB', pointColors: PLANETS.map(({ name, color }) => (name === 'Venus' ? color : undefined)) }],
		{
			x: 0.65, y: 2, w: 7.6, h: 4.75, barGapWidthPct: 35, altText: 'Bar chart: Venus has a mean temperature of 464 °C, followed by Mercury with 167 °C. The giant planets are below -100 °C',
			showValue: true, dataLabelPosition: 'outEnd', dataLabelFormatCode: '0"°"', dataLabelFontFace: SANS, dataLabelFontSize: 13, dataLabelColor: INK,
			catAxisLabelPos: 'low', catAxisLabelFontFace: SANS, catAxisLabelFontSize: 12, catAxisLabelColor: MUTED, catAxisLineShow: false, valAxisHidden: true, valGridLine: { style: 'none' }, valAxisMinVal: -250, valAxisMaxVal: 520,
		}
	)

	slide.addText('Share of the mass of all planets', { ...heading, x: 8.85, w: 3.7 })
	slide.addChart(
		'doughnut',
		[{ name: 'Mass', labels: ['Jupiter', 'Saturn', 'The other six'], values: [71.2, 21.3, 7.5] }],
		{ x: 8.75, y: 2.1, w: 3.7, h: 3.7, holeSize: 68, chartColors: [planet.Jupiter.color, planet.Saturn.color, 'C9C2DB'], dataBorder: { pt: 3, color: PAPER }, showPercent: false, showLegend: false, altText: 'Doughnut chart: Jupiter has 71% of the mass of all planets, Saturn 21% and the other six together 8%' }
	)
	slide.addText([{ text: '71%', options: { fontFace: SERIF, fontSize: 40, color: INK, breakLine: true } }, { text: 'is Jupiter', options: { fontFace: SANS, fontSize: 13, color: MUTED } }], { x: 9.6, y: 3.3, w: 2, h: 1.3, align: 'center', valign: 'middle', margin: 0 })
	slide.addText(
		[['Saturn', '21%', planet.Saturn.color], ['The other six', '8%', 'C9C2DB']].flatMap(([name, value, color], idx) => [
			{ text: '● ', options: { color } },
			{ text: `${name} ${value}${idx ? '' : '      '}`, options: { color: INK } },
		]),
		{ x: 8.6, y: 6.1, w: 4, h: 0.35, fontFace: SANS, fontSize: 13, align: 'center', margin: 0 }
	)
	addNote(slide, 'Source: NASA Planetary Fact Sheet')
}

// ---------------------------------------------------------------- 4: Table
{
	const slide = pptx.addSlide({ masterName: 'PAPER', title: 'On Venus, a single turn takes longer than a year' })
	const rule = { pt: 0.75, color: 'DCD6EA' }
	const none = { type: 'none' }
	const border = [rule, none, rule, none]
	const head = (text, align = 'right') => ({ text, options: { align, color: MUTED, fontSize: 12, bold: true, border: [none, none, { pt: 1.5, color: INK }, none] } })
	const kind = (text) => ({ text, options: { rowspan: 4, fontFace: SERIF, fontSize: 18, color: INK, valign: 'top', margin: [9, 0, 0, 0], border } })

	slide.addTable(
		[
			[head('', 'left'), head('Planet', 'left'), head('Diameter (km)'), head('From the Sun (million km)'), head('One turn'), head('One year')],
			...PLANETS.map(({ name, color, diameter, distance, rotation, orbit }, idx) => {
				const options = { border, ...(name === 'Venus' ? { bold: true, fill: { color: 'FBE6C2' } } : {}) }
				const year = orbit < 1000 ? `${Math.round(orbit)} days` : `${(orbit / 365.25).toFixed(1)} years`
				return [
					...(idx % 4 === 0 ? [kind(idx ? 'Giants' : 'Rocky worlds')] : []),
					{ text: [{ text: '●  ', options: { color, fontSize: 17 } }, { text: name }], options },
					...[diameter.toLocaleString('en-US'), distance.toLocaleString('en-US'), rotation, year].map((text) => ({ text, options: { ...options, align: 'right' } })),
				]
			}),
		],
		{ x: 0.8, y: 1.65, w: 11.7, colW: [2.2, 2.3, 1.8, 2.4, 1.5, 1.5], rowH: 0.55, headerRow: true, fontFace: SANS, fontSize: 14, color: INK, valign: 'middle', altText: 'Size, distance, rotation and year of the eight planets' }
	)
	addNote(slide, 'Source: NASA Planetary Fact Sheet. Long tables continue on new slides with the autoPage option')
}

// ---------------------------------------------------------------- 5: Connectors
{
	const slide = pptx.addSlide({ masterName: 'NIGHT', title: 'How a star ends depends on how heavy it is' })
	const addStar = (name, text, x, y, size, colors, label = {}) => {
		addGlow(slide, x, y, size * 2.1, label.line?.color ?? colors[2], 55)
		circle(slide, x, y, size, { objectName: name, decorative: false, altText: name, fill: radial(...colors), line: label.line })
		const box = label.right ? { x: x + size / 2 + 0.2, y: y - 0.35, align: 'left' } : { x: x - 1.2, y: y + size / 2 + 0.12, align: 'center' }
		slide.addText([{ text: name, options: { fontFace: SERIF, fontSize: 16, color: WHITE, breakLine: true } }, { text, options: { fontFace: SANS, fontSize: 11, color: MIST } }], { ...box, w: label.right ? 1.9 : 2.4, h: 0.7, valign: label.right ? 'middle' : 'top', margin: 0 })
	}
	addStar('Nebula', 'A cloud of gas collapses', 1.9, 3.9, 1.5, ['FFD0E8', 'C25FCB', '5B2A91'])
	addStar('Star', 'Burns hydrogen', 4.7, 3.9, 1.05, ['FFFFFF', 'FFE79A', 'FFB43A'])
	addStar('Red giant', 'Swells up and cools', 7.9, 2.55, 1.5, ['FFD694', 'FF7A45', 'C9302F'])
	addStar('Supernova', 'Explodes', 7.9, 5.2, 1.15, ['FFFFFF', '9FE8FF', '4461DB'])
	addStar('White dwarf', 'The core that is left', 10.8, 2.55, 0.36, ['FFFFFF', 'E4F1FF', '9CC0FF'], { right: true })
	addStar('Neutron star', 'Up to about 20 Suns', 10.8, 4.55, 0.3, ['FFFFFF', '8FF0E8', '4FB9C4'], { right: true })
	addStar('Black hole', 'Heavier than that', 10.8, 5.95, 0.62, ['000000', '000000', '000000'], { right: true, line: { color: 'FFB43A', width: 2.25 } })

	const line = { color: 'D8D0EC', width: 1.75, endArrowType: 'triangle' }
	slide
		.addConnector({ from: 'Nebula', to: 'Star', line, altText: 'A nebula becomes a star' })
		.addConnector({ from: 'Star', to: 'Red giant', type: 'curved', fromSide: 'right', toSide: 'left', line, altText: 'A light star becomes a red giant' })
		.addConnector({ from: 'Star', to: 'Supernova', type: 'curved', fromSide: 'right', toSide: 'left', line, altText: 'A heavy star becomes a supernova' })
		.addConnector({ from: 'Red giant', to: 'White dwarf', line, altText: 'A red giant becomes a white dwarf' })
		.addConnector({ from: 'Supernova', to: 'Neutron star', type: 'curved', fromSide: 'right', toSide: 'left', line, altText: 'A supernova can leave a neutron star' })
		.addConnector({ from: 'Supernova', to: 'Black hole', type: 'curved', fromSide: 'right', toSide: 'left', line, altText: 'A supernova can leave a black hole' })
	const condition = { w: 1.5, h: 0.3, fontFace: SANS, fontSize: 11, italic: true, color: 'FFD9A0', margin: 0 }
	slide.addText('Under 8 Suns', { ...condition, x: 5.05, y: 2.6, align: 'center' })
	slide.addText('8 Suns or more', { ...condition, x: 5, y: 5.1, align: 'center' })
	addNote(slide, 'Connectors stay attached when you move a star in PowerPoint. Source: NASA, Types of Stars', MIST)
}

// ---------------------------------------------------------------- 6: Trendline, labels and rich text
{
	const slide = pptx.addSlide({ masterName: 'PAPER', title: 'The farther from the Sun, the longer the year' })
	slide.background = { color: 'F6B73C' }
	slide.addChart(
		'scatter',
		[
			{ name: 'Distance', values: PLANETS.map(({ distance }) => Number((distance / 149.6).toFixed(2))) },
			{ name: 'Year', values: PLANETS.map(({ orbit }) => Number((orbit / 365.2).toFixed(2))), color: INK, dataLabels: PLANETS.map(({ name, distance }) => (distance > 500 ? `   ${name}` : '')), trendline: { type: 'power', color: INK, width: 2, dashType: 'sysDash' } },
		],
		{
			x: 0.65, y: 1.55, w: 8.3, h: 5.3, lineSize: 0, lineDataSymbol: 'circle', lineDataSymbolSize: 15, altText: 'Scatter chart: the length of a year rises faster and faster with the distance from the Sun, up to 164 Earth years for Neptune',
			showValue: true, dataLabelPosition: 'r', dataLabelFontFace: SERIF, dataLabelFontSize: 16, dataLabelColor: INK,
			showCatAxisTitle: true, catAxisTitle: 'Distance from the Sun (Earth = 1)', catAxisTitleFontFace: SANS, catAxisTitleFontSize: 12, catAxisTitleColor: INK,
			showValAxisTitle: true, valAxisTitle: 'Length of a year (Earth = 1)', valAxisTitleFontFace: SANS, valAxisTitleFontSize: 12, valAxisTitleColor: INK,
			catAxisLabelFontFace: SANS, catAxisLabelFontSize: 12, catAxisLabelColor: INK, valAxisLabelFontFace: SANS, valAxisLabelFontSize: 12, valAxisLabelColor: INK,
			catAxisMinVal: 0, catAxisMaxVal: 35, catAxisMajorUnit: 5, valAxisMinVal: 0, valAxisMaxVal: 200, valAxisMajorUnit: 50, catAxisLineColor: INK, valAxisLineShow: false, valGridLine: { color: 'D99A22', size: 0.75 }, catGridLine: { style: 'none' },
		}
	)
	slide.addText([{ text: 'T' }, { text: '2', options: { superscript: true } }, { text: ' = a' }, { text: '3', options: { superscript: true } }], { x: 9.3, y: 2.3, w: 3.3, h: 1.1, fontFace: SERIF, fontSize: 60, italic: true, color: INK, margin: 0 })
	slide.addText(
		[
			{ text: 'Kepler’s third law. ', options: { bold: true } },
			{ text: 'The square of a planet’s year (T) equals the cube of its distance (a), when both are measured in ' },
			{ text: 'Earth years and distances', options: { italic: true } },
			{ text: '.' },
		],
		{ x: 9.3, y: 3.65, w: 3.2, h: 1.9, fontFace: SANS, fontSize: 15, color: INK, margin: 0, valign: 'top', lineSpacingMultiple: 1.15 }
	)
	slide.slideNumber = { ...slideNumber, color: INK }
	addNote(slide, 'The four dots at the start are Mercury, Venus, Earth and Mars. Source: NASA Planetary Fact Sheet', INK)
}

// Lists missing titles, descriptions and headers, and text which is hard to read
console.table(pptx.checkAccessibility(), ['severity', 'slide', 'object', 'message'])

const fileName = await pptx.writeFile({ fileName: fileURLToPath(new URL('showcase.pptx', import.meta.url)) })
console.log(`Created ${fileName}`)
