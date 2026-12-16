/**
 * Creates presentations which together use every feature, to check them with other software
 * Usage: node tools/decks/create.mjs
 */
import { fileURLToPath } from 'node:url'
import PPTForge from '../../dist/pptforge.mjs'

const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='
const SVG = `data:image/svg+xml;base64,${btoa('<svg xmlns="http://www.w3.org/2000/svg" width="20" height="10"><rect width="20" height="10" fill="#2F6FED"/></svg>')}`
const labels = ['Q1', 'Q2', 'Q3', 'Q4']
const series = [{ name: 'Direct', labels, values: [42, null, 61, -8] }, { name: 'Partners', labels, values: [28, 30, 38, 49], sizes: [1, 2, 3, 4] }, { name: 'Online', labels, values: [12, 13, 18, 29], sizes: [4, 3, 2, 1] }]

const decks = {
	charts (pptx) {
		const names = { showTitle: true, title: 'Title', showLegend: true, showCatAxisTitle: true, showValAxisTitle: true }
		const dataLabels = { showValue: true, showPercent: true, showLabel: true, showSerName: true, showLeaderLines: true, dataLabelColor: '333333' }
		for (const type of Object.values(pptx.ChartType)) {
			const slide = pptx.addSlide()
			slide.addChart(type, series, { x: 0.2, y: 0.2, w: 4.6, h: 2.5 })
			slide.addChart(type, series, { x: 5, y: 0.2, w: 4.6, h: 2.5, ...names, ...dataLabels, shadow: { type: 'outer' }, dataBorder: { pt: 1 }, chartArea: { fill: { color: 'F4F6FB' }, border: { pt: 1 } } })
			for (const [idx, dataLabelPosition] of ['b', 'bestFit', 'ctr', 'inBase', 'inEnd', 'l', 'outEnd', 'r', 't'].entries()) {
				slide.addChart(type, series, { x: idx, y: 2.8, w: 1, h: 1.2, showValue: true, dataLabelPosition })
				slide.addChart(type, series, { x: idx, y: 4.1, w: 1, h: 1.2, showValue: true, dataLabelPosition, barGrouping: 'stacked', barDir: 'bar' })
			}
		}
		pptx.addSlide().addChart('area', series, { x: 0.2, y: 0.2, w: 4.6, h: 2.5, barGrouping: 'percentStacked', showDataTable: true, layout: { x: 0.1, y: 0.1, w: 0.8, h: 0.6 } })
			.addChart('line', [{ labels: [45000, 45031, 45059, 45090], values: [1, 2, 3, 4] }], { x: 5, y: 0.2, w: 4.6, h: 2.5, catLabelFormatCode: 'yyyy-mm', catAxisBaseTimeUnit: 'months', catAxisMajorTimeUnit: 'months', catAxisMajorUnit: 1, valAxisLogScaleBase: 10, valAxisDisplayUnit: 'thousands', valAxisDisplayUnitLabel: true })
			.addChart('bar', [{ labels: [['Jan', 'Feb', 'Jan', 'Feb'], ['2025', '', '2026', '']], values: [1, 2, 3, 4] }], { x: 0.2, y: 2.9, w: 4.6, h: 2.5 })
			.addChart([{ type: 'bar', data: series.slice(0, 1) }, { type: 'area', data: series.slice(1, 2) }, { type: 'line', data: series.slice(2), options: { secondaryValAxis: true } }], { x: 5, y: 2.9, w: 4.6, h: 2.5, valAxes: [{ showValAxisTitle: true, valAxisTitle: 'Left' }, { showValAxisTitle: true, valAxisTitle: 'Right' }] })
		for (const dataLabelFormatScatter of ['custom', 'customXY', 'XY']) pptx.addSlide().addChart('scatter', [{ name: 'X', values: [1, 2, 3] }, { name: 'Y', values: [3, 1, 2], labels: ['a', '', 'c'] }], { showLabel: true, dataLabelFormatScatter, lineSize: 0 })
	},

	objects (pptx) {
		pptx.defineSlideMaster({
			title: 'MAIN',
			background: { data: PNG },
			objects: [
				{ rect: { x: 0, y: 0, w: '100%', h: 0.2, fill: { color: 'accent1' } } },
				{ image: { data: PNG, x: 9, y: 5, w: 0.3, h: 0.3 } },
				...['title', 'body', 'pic', 'chart', 'tbl', 'media'].map((type, idx) => ({ placeholder: { options: { name: type, type, x: 0.3 + (idx % 3) * 3, y: 0.4 + Math.floor(idx / 3) * 2.4, w: 2.8, h: 2.2, bullet: type === 'body' }, text: `Add ${type}` } })),
			],
			slideNumber: { x: 0.5, y: '93%', color: 'accent2' },
		})
		pptx.addSection({ title: 'Placeholders' })
		pptx.addSlide({ masterName: 'MAIN', sectionTitle: 'Placeholders' })
		pptx.addSlide({ masterName: 'MAIN', sectionTitle: 'Placeholders' })
			.addText('Title', { placeholder: 'title' }).addText([{ text: 'One', options: { breakLine: true } }, { text: 'Two', options: { indentLevel: 1 } }], { placeholder: 'body' })
			.addImage({ data: PNG, placeholder: 'pic' }).addChart('bar', series, { placeholder: 'chart' }).addTable([['a', 'b']], { placeholder: 'tbl' })

		pptx.addSection({ title: 'Objects' })
		const shapes = Object.keys(pptx.ShapeType).filter((name) => name !== 'custGeom')
		for (let start = 0; start < shapes.length; start += 60) {
			const slide = pptx.addSlide({ sectionTitle: 'Objects' })
			shapes.slice(start, start + 60).forEach((name, idx) => slide.addShape(name, { x: 0.1 + (idx % 12) * 0.8, y: 0.1 + Math.floor(idx / 12) * 1.1, w: 0.7, h: 0.9, fill: { color: 'accent1' }, line: { color: 'accent2' } }))
		}

		const slide = pptx.addSlide({ sectionTitle: 'Objects' })
		slide.addShape('custGeom', { x: 0, y: 3, w: 1, h: 1, fill: { color: 'accent2' }, svgPath: 'M12 2A10 10 0 1 0 12 22A10 10 0 1 0 12 2ZM7 12l3.5 3.5L17 9v3l-6.5 6.5L7 15z', viewBox: [0, 0, 24, 24] })
		slide.addShape('custGeom', { x: 0, y: 0, w: 2, h: 2, fill: { color: 'accent3' }, points: [{ x: 0, y: 0 }, { x: 1, y: 0 }, { x: 2, y: 1, curve: { type: 'cubic', x1: 1.5, y1: 0, x2: 2, y2: 0.5 } }, { x: 1, y: 2, curve: { type: 'quadratic', x1: 2, y1: 2 } }, { x: 0, y: 1, curve: { type: 'arc', hR: 1, wR: 1, stAng: 90, swAng: 90 } }, { close: true }] })
		slide.addShape('roundRect', { x: 2, y: 0, w: 1, h: 1, rectRadius: 0.2, fill: { gradient: { type: 'radial', stops: ['FF0000', 'accent1'] } }, shadow: { type: 'inner' }, hyperlink: { slide: 1, tooltip: 'First' } })
		slide.addShape('blockArc', { x: 3, y: 0, w: 1, h: 1, angleRange: [200, 20], arcThicknessRatio: 0.4, fill: { pattern: { type: 'wdUpDiag', color: 'accent1' }, transparency: 20 } })
		slide.addShape('line', { x: 4, y: 0, w: 1, h: 1, flipV: true, line: { width: 2, dashType: 'sysDash', beginArrowType: 'oval', endArrowType: 'triangle' } })
		for (const sizing of [undefined, { type: 'contain' }, { type: 'cover' }, { type: 'crop', x: 0.1, y: 0.1, w: 0.5, h: 0.5 }]) slide.addImage({ data: sizing ? PNG : SVG, x: 5, y: 1, w: 1, h: 0.8, sizing, rotate: 10, transparency: 30, rounding: true, shadow: { type: 'outer' }, line: { color: 'accent4' }, altText: 'Image', hyperlink: { url: 'https://example.com/?a=1&b=2' } })
		slide.addMedia({ type: 'video', data: 'data:video/mp4;base64,AAAA', x: 6, y: 1, w: 1, h: 1 }).addMedia({ type: 'audio', data: 'data:audio/mpeg;base64,AAAA', x: 7, y: 1, w: 1, h: 1 }).addMedia({ type: 'online', link: 'https://www.youtube.com/embed/x', x: 8, y: 1, w: 1, h: 1 })
		slide.addGroup((group) => { group.addShape('rect', { x: 1, y: 3, w: 1, h: 1 }).addGroup((inner) => inner.addText('b', { x: 2, y: 3, w: 1, h: 1 })).addChart('pie', series.slice(0, 1), { x: 3, y: 3, w: 1, h: 1 }) })
		slide.addTable([[{ text: 'Wide', options: { colspan: 2, rowspan: 2, fill: { color: 'accent1' } } }, 'c'], ['d'], ['e', { text: [{ text: 'f', options: { hyperlink: { url: 'https://example.com' } } }], options: { border: [{ pt: 2 }, null, { type: 'dash' }, { type: 'none' }], textDirection: 'vert', valign: 'middle' } }, 'g']], { x: 5, y: 3, w: 4, border: { pt: 1 } })
		slide.addNotes('First line\nSecond line')
		slide.background = { gradient: { type: 'rectangular', stops: ['FFFFFF', { color: 'accent1', transparency: 80 }] } }
		pptx.addSlide({ sectionTitle: 'Objects' }).addTable(Array.from({ length: 40 }, (_, idx) => [idx, `Row ${idx}`]), { autoPage: true, autoPageRepeatHeader: true })
	},

	text (pptx) {
		const style = { bold: true, italic: true, underline: { style: 'wavy', color: 'FF0000' }, strike: true, color: 'accent1', transparency: 10, highlight: 'FFFF00', fontFace: 'Arial', fontSize: 14, charSpacing: 2, outline: { color: '000000', size: 1 }, glow: { color: 'accent2', size: 4 }, superscript: true, hyperlink: { url: 'https://example.com' }, lang: 'de-DE' }
		const paragraph = { align: 'justify', bullet: { type: 'number', numberType: 'romanLcPeriod', numberStartAt: 3, color: 'FF0000' }, indentLevel: 2, lineSpacingMultiple: 1.2, paraSpaceBefore: 3, paraSpaceAfter: 4, tabStops: [{ position: 1, alignment: 'r' }], breakLine: true }
		const slide = pptx.addSlide()
		slide.addText([{ text: 'All', options: { ...style, ...paragraph } }, { text: 'Next', options: { bullet: { characterCode: '25BA' }, lineSpacing: 20 } }, { text: 'Soft', options: { softBreakBefore: true, textFill: { gradient: { stops: ['FF0000', '0000FF'] } } } }], { x: 0.5, y: 0.5, w: 4, h: 2, fit: 'shrink', valign: 'top', margin: 4, rtlMode: true })
		for (const vert of ['eaVert', 'horz', 'mongolianVert', 'vert', 'vert270', 'wordArtVert', 'wordArtVertRtl']) slide.addText(vert, { x: 5, y: 1, w: 1, h: 1, vert, fit: 'resize', wrap: false, rotate: 30, flipH: true })
		for (const type of ['blinds', 'checker', 'circle', 'comb', 'cover', 'cut', 'diamond', 'dissolve', 'fade', 'newsflash', 'plus', 'pull', 'push', 'random', 'randomBar', 'split', 'strips', 'wedge', 'wheel', 'wipe', 'zoom']) {
			pptx.addSlide().addText(type).transition = { type, speed: 'fast', advanceAfter: 2, advanceOnClick: false }
		}
		pptx.rtlMode = true
		Object.assign(pptx, { title: 'Title', subject: 'Subject', company: 'Company', keywords: 'a, b', category: 'Category', description: 'Description', revision: '3' })
	},

	connectors (pptx) {
		// Every combination of position, type and side
		const line = { color: 'accent1', width: 2, beginArrowType: 'oval', endArrowType: 'triangle' }
		for (const type of ['straight', 'elbow', 'curved']) {
			const slide = pptx.addSlide({ title: `Connectors: ${type}` })
			slide.addText('Center', { x: 4, y: 2.2, w: 2, h: 1, shape: 'ellipse', fill: { color: 'accent1+80%' }, objectName: 'Center', align: 'center' })
			const around = { N: [4.5, 0.3], NE: [8, 0.5], E: [8.5, 2.45], SE: [7.6, 4.5], S: [4.5, 4.7], SW: [1, 4.4], W: [0.3, 2.45], NW: [1, 0.4] }
			for (const [name, [x, y]] of Object.entries(around)) {
				slide.addText(name, { x, y, w: 1, h: 0.5, shape: 'roundRect', fill: { color: 'accent2+60%' }, objectName: name, align: 'center' })
				slide.addConnector({ from: 'Center', to: name, type, line })
			}
		}
		const slide = pptx.addSlide({ title: 'Connectors: sides' })
		const sides = ['top', 'right', 'bottom', 'left']
		sides.forEach((side, idx) => {
			const x = 0.5 + (idx % 2) * 5
			const y = 0.7 + Math.floor(idx / 2) * 2.6
			slide.addText(`${side} 1`, { x, y, w: 1.2, h: 0.6, shape: 'rect', fill: { color: 'accent4+60%' }, objectName: `${side} 1` })
			slide.addText(`${side} 2`, { x: x + 2, y: y + 1, w: 1.2, h: 0.6, shape: 'diamond', fill: { color: 'accent4+60%' }, objectName: `${side} 2` })
			slide.addConnector({ from: `${side} 1`, to: `${side} 2`, fromSide: side, toSide: side, type: 'elbow', line })
		})
		slide.addConnector({ from: 'top 1', to: 'right 2', fromSide: 'right', toSide: 'top', type: 'elbow', line: { color: 'E5484D' } })
		slide.addConnector({ from: 'top 2', to: 'bottom 2', fromSide: 'bottom', toSide: 'top', type: 'curved', line: { color: 'E5484D' } })
		slide.addConnector({ from: { x: 9, y: 0.2 }, to: 'right 2', line: { dashType: 'dash' } })
		slide.addGroup((group) => {
			group.addImage({ data: PNG, x: 4.2, y: 4.6, w: 0.5, h: 0.5, rotate: 45, objectName: 'inside' }).addConnector({ from: 'inside', to: 'left 2', fromSide: 'right' })
		})
		slide.addGroup((group) => {
			group.addShape('rect', { x: 4, y: 3.2, w: 1, h: 0.3, fill: { color: 'accent1' } }).addShape('rect', { x: 5, y: 3.2, w: 0.5, h: 0.3, fill: { color: 'accent2' }, objectName: 'rotated' })
		}, { rotate: 60 })
		slide.addConnector({ from: 'rotated', to: { x: 7, y: 4 }, fromSide: 'right', line })
	},

	extras (pptx) {
		pptx.firstSlideNumber = 5
		pptx.defineSlideMaster({ title: 'TITLE', objects: [{ placeholder: { options: { name: 'heading', type: 'title', x: 0.5, y: 0.2, w: 9, h: 0.6 }, text: '' } }], slideNumber: { x: 9, y: 5.2 } })
		const first = pptx.addSlide({ masterName: 'TITLE', title: 'Fills the placeholder' })
			.addImage({ data: PNG, x: 0.5, y: 1, w: 2, h: 1, shape: 'roundRect', rectRadius: 0.2, altText: 'Rounded' })
			.addImage({ data: PNG, x: 3, y: 1, w: 2, h: 1, shape: 'hexagon', decorative: true })
			.addShape('rect', { x: 6, y: 1, w: 3, h: 0.1, fill: { color: 'accent1-25%', transparency: 20 }, decorative: true })
			.addText('Columns '.repeat(80), { x: 0.5, y: 2.2, w: 6, h: 1.5, columns: 3, columnSpacing: 12, fontSize: 10, valign: 'top' })
			.addTable([['', 'A', 'B'], ['One', 1, 2]], { x: 0.5, y: 4, w: 5, headerRow: true, headerColumn: true, altText: 'Numbers' })
			.addConnector({ from: { x: 7, y: 2 }, to: { x: 9, y: 3 }, decorative: true })
		const actions = ['next', 'previous', 'first', 'last', 'end']
		actions.forEach((action, idx) => first.addShape('actionButtonForwardNext', { x: 6 + idx * 0.6, y: 4, w: 0.5, h: 0.5, fill: { color: 'accent1' }, altText: action, hyperlink: { action, tooltip: action } }))
		for (const transition of [{ type: 'morph', duration: 2 }, { type: 'morph', morphBy: 'word' }, { type: 'morph', morphBy: 'character' }, { type: 'push', direction: 'up', duration: 1.5, advanceAfter: 3 }]) {
			const slide = pptx.addSlide({ masterName: 'TITLE', title: `Transition ${pptx.slides.length}` }).addShape('ellipse', { x: pptx.slides.length, y: 2, w: 1, h: 1, fill: { color: 'accent2' }, objectName: '!!ball', altText: 'Ball' })
			slide.transition = transition
		}
		const trends = ['exponential', 'linear', 'logarithmic', 'movingAverage', 'polynomial', 'power']
		for (const type of ['area', 'bar', 'line', 'scatter', 'bubble']) {
			const slide = pptx.addSlide({ title: `Labels and trendlines: ${type}` })
			trends.forEach((trend, idx) => {
				const data = [{ name: 'X', labels, values: [1, 2, 3, 4] }, { name: 'Y', labels, values: [12, 19, 24, 41], sizes: [1, 2, 1, 2], dataLabels: [null, 'Launch', '', 'Record'], trendline: { type: trend, name: 'Trend', order: 3, forward: trend === 'movingAverage' ? undefined : 0.5, showEquation: trend !== 'movingAverage', showRSquared: trend !== 'movingAverage' } }]
				slide.addChart(type, ['scatter', 'bubble'].includes(type) ? data : data.slice(1), { x: 0.1 + (idx % 3) * 3.3, y: 0.1 + Math.floor(idx / 3) * 2.75, w: 3.2, h: 2.6, showValue: idx < 3, dataLabelColor: 'E5484D', dataLabelFontBold: true, dataLabelPosition: 't', showTitle: true, title: trend, titleFontSize: 10, altText: trend })
			})
		}
		const slide = pptx.addSlide({ title: 'Other charts' })
		slide.addChart('line', series, { x: 0.1, y: 0.1, w: 4.8, h: 2.6, barGrouping: 'stacked', catAxisPosition: 'onTick', altText: 'Stacked lines' })
		slide.addChart('pie', [{ labels, values: [1, 2, 3, 4], dataLabels: ['One', null, 'Three'] }], { x: 5, y: 0.1, w: 4.8, h: 2.6, showPercent: true, altText: 'Pie' })
		slide.addChart('radar', series.map((item) => ({ ...item, dataLabels: ['Top'] })), { x: 0.1, y: 2.8, w: 4.8, h: 2.6, showValue: true, altText: 'Radar' })
		slide.addChart('doughnut', [{ labels, values: [1, 2, 3, 4], dataLabels: ['One', null, 'Three'] }], { x: 5, y: 2.8, w: 4.8, h: 2.6, altText: 'Doughnut' })
	},

	additions (pptx) {
		pptx.lang = 'en-GB'
		pptx.linkSchemes.push('file')
		pptx.loadMedia = async (path) => (path === 'memory/pixel.png' ? Uint8Array.from(atob(PNG.split(',')[1]), (char) => char.charCodeAt(0)) : Promise.reject(new Error(`Unknown file: ${path}`)))
		pptx.defineSlideMaster({ title: 'TITLED', background: 'F4F6FB', objects: [{ placeholder: { options: { name: 'title', type: 'title', x: 0.5, y: 0.2, w: 9, h: 0.6, fontSize: 24 }, text: '' } }, { text: { text: [{ text: 'Bold', options: { bold: true } }, { text: ' and regular' }], options: { x: 0.5, y: 5.2, w: 4, h: 0.3, fontSize: 10 } } }] })

		const dates = [new Date(2026, 0, 31), new Date(2026, 1, 28), new Date(2026, 2, 31), new Date(2026, 5, 30)]
		const charts = pptx.addSlide({ masterName: 'TITLED', title: 'Dates, gridlines and rings' })
		charts.addChart('line', [{ name: 'Visits', labels: dates, values: [12, 19, 24, 41] }], { x: 0.3, y: 1, w: 4.6, h: 2, catLabelFormatCode: 'mmm yy', catAxisBaseTimeUnit: 'months', valMinorGridLine: { color: 'EEEEEE', size: 0.5 }, catMinorGridLine: { style: 'dot' }, valAxisMajorUnit: 10, valAxisMinorUnit: 5, altText: 'Visits by month' })
		charts.addChart('bar', [{ name: 'Visits', labels: ['2026-01-31', '2026-02-28', '2026-03-31'], values: [12, -19, 24] }], { x: 5.1, y: 1, w: 4.6, h: 2, catLabelFormatCode: 'd mmm', invertedColors: ['E5484D'], showValue: true, altText: 'Visits by day' })
		charts.addChart('doughnut', [{ name: 'This year', labels, values: [1, 2, 3, 4] }, { name: 'Last year', labels, values: [4, 3, 2, 1] }], { x: 0.3, y: 3.1, w: 3, h: 2, holeSize: 40, legendPos: 'r', dataLabelBkgrdColors: true, showPercent: true, altText: 'Two rings' })
		charts.addChart('column', [{ name: 'Share', labels, values: [0.2, 0.3, 0.1, 0.4] }, { name: 'Rest', labels, values: [0.8, 0.7, 0.9, 0.6] }], { x: 3.4, y: 3.1, w: 3, h: 2, barGrouping: 'percentStacked', title: 'Shown without `showTitle`', titleFontSize: 10, altText: 'Percentages' })
		charts.addChart([
			{ type: 'bar', data: [{ name: 'Revenue', labels, values: [42, 55, 61, 82] }], options: { valAxisTitle: 'Revenue' } },
			{ type: 'line', data: [{ name: 'Growth', labels, values: [0.1, 0.31, 0.11, 0.34], pointColors: [null, 'E5484D'] }], options: { secondaryValAxis: true, valAxisTitle: 'Growth', valAxisLabelFormatCode: '0%', valAxisMaxVal: 1, chartColors: ['12A594'], chartColorsOpacity: 60 } },
		], { x: 6.5, y: 3.1, w: 3.2, h: 2, valAxisMaxVal: 100, valAxisLabelFontSize: 8, altText: 'Two axes' })

		const drawing = pptx.addSlide({ masterName: 'TITLED', title: 'Pictures, links and names' })
		drawing.background = { data: SVG, sizing: 'stretch', transparency: 80 }
		drawing.addImage({ path: 'memory/pixel.png', x: 0.5, y: 1, w: 1, h: 1, altText: 'Loaded by `loadMedia`' })
		// The same photo, with each of the ways in which a camera can say how to hold it
		for (let orientation = 1; orientation <= 8; orientation++) drawing.addImage({ data: `data:image/jpeg;base64,${btoa(String.fromCharCode(...photo(orientation)))}`, x: 1.6 + orientation * 0.95, y: 1, w: orientation > 4 ? 0.5 : 0.75, h: orientation > 4 ? 0.75 : 0.5, altText: `Orientation ${orientation}` })
		drawing.addShape('Rounded Rectangle', { x: 0.5, y: 2.3, w: 2, h: 0.8, fill: { color: 'accent1' }, altText: 'A name as people write it' }).addShape('rect', { x: 2.7, y: 2.3, w: 2, h: 0.8, rectRadius: 0.2, fill: { color: 'accent2' }, altText: 'Rounded by its radius' }).addShape('line', { x: 7, y: 2.3, w: -2, h: 0.8, line: { color: 'accent3', width: 2, endArrowType: 'triangle' }, altText: 'From right to left' })
		drawing.addText([{ text: 'A file next to this one', options: { hyperlink: { url: 'notes/readme.txt' }, breakLine: true } }, { text: 'www.example.com', options: { hyperlink: { url: 'www.example.com' } } }], { x: 0.5, y: 3.3, w: 4, h: 0.8, fontSize: 14, fit: 'shrink', lang: 'nl-NL' })
		drawing.addTable([['يمين', 'يسار'], ['1', '2']], { x: 5, y: 3.3, rtlMode: true, headerRow: true, altText: 'From right to left' })

		pptx.addSlide({ masterName: 'TITLED', title: 'Continues below its title' }).addTable([['Id', 'Name'], ...Array.from({ length: 40 }, (_, idx) => [idx + 1, `Row ${idx + 1}`])], { x: 0.5, y: 1, w: 9, autoPage: true, autoPageRepeatHeader: true, altText: 'Rows' })
	},

	empty () {},
}

/** A photo of the letter F (24 by 16 pixels), which shows how it is turned and mirrored */
const PHOTO = '/9j/wAARCAAQABgDASIAAhEBAxEB/8QAHwAAAQUBAQEBAQEAAAAAAAAAAAECAwQFBgcICQoL/8QAtRAAAgEDAwIEAwUFBAQAAAF9AQIDAAQRBRIhMUEGE1FhByJxFDKBkaEII0KxwRVS0fAkM2JyggkKFhcYGRolJicoKSo0NTY3ODk6Q0RFRkdISUpTVFVWV1hZWmNkZWZnaGlqc3R1dnd4eXqDhIWGh4iJipKTlJWWl5iZmqKjpKWmp6ipqrKztLW2t7i5usLDxMXGx8jJytLT1NXW19jZ2uHi4+Tl5ufo6erx8vP09fb3+Pn6/8QAHwEAAwEBAQEBAQEBAQAAAAAAAAECAwQFBgcICQoL/8QAtREAAgECBAQDBAcFBAQAAQJ3AAECAxEEBSExBhJBUQdhcRMiMoEIFEKRobHBCSMzUvAVYnLRChYkNOEl8RcYGRomJygpKjU2Nzg5OkNERUZHSElKU1RVVldYWVpjZGVmZ2hpanN0dXZ3eHl6goOEhYaHiImKkpOUlZaXmJmaoqOkpaanqKmqsrO0tba3uLm6wsPExcbHyMnK0tPU1dbX2Nna4uPk5ebn6Onq8vP09fb3+Pn6/9sAQwAEBAQEBAQGBAQGCQYGBgkMCQkJCQwPDAwMDAwPEg8PDw8PDxISEhISEhISFRUVFRUVGRkZGRkcHBwcHBwcHBwc/9sAQwEEBQUHBwcMBwcMHRQQFB0dHR0dHR0dHR0dHR0dHR0dHR0dHR0dHR0dHR0dHR0dHR0dHR0dHR0dHR0dHR0dHR0d/90ABAAC/9oADAMBAAIRAxEAPwDs/jN498f6P8TtK8IeFfEln4etL7TVuHm1BYFt1kD3GWeWWKRl3LGqqOhbAxzmp/BX/C89b1u1nX4g+Htc0yzuYG1CKweCZ/IL5ZMx2g2s6KwXLLyOCMZGp8Q/hRe+OvjRoOr6tpf27wrDppt72TzxFiRftLouFkSb77xnKjHPJxmvYPB3w58G+APtn/CI6f8AYPt/l+f+9ml3+Vu2f613xje3TGc89q9NtJEXVjtqK8y8Z+M9U8O6pFZWUUDo8CykyqxOSzDsy8fKO1cl/wALS8Qf8+9p/wB8Sf8AxyvmcRxBg6FWVKo3deR7+H4fxlelGrTSs/M//9k='

/** @returns the photo as a JPEG which says how a viewer should turn it (1-8) */
function photo (orientation) {
	const bytes = [...atob(PHOTO)].map((char) => char.charCodeAt(0))
	const exif = [0x45, 0x78, 0x69, 0x66, 0, 0, 0x4d, 0x4d, 0, 42, 0, 0, 0, 8, 0, 1, 0x01, 0x12, 0, 3, 0, 0, 0, 1, 0, orientation, 0, 0, 0, 0, 0, 0]
	// The note goes right after the two bytes with which every JPEG starts
	return [...bytes.slice(0, 2), 0xff, 0xe1, 0, exif.length + 2, ...exif, ...bytes.slice(2)]
}

/** Decks which try every combination, including the ones which are ignored with a warning */
const COMBINATIONS = ['charts', 'extras']

for (const [name, build] of Object.entries(decks)) {
	const warnings = []
	const pptx = new PPTForge()
	// Each deck has its own list, as on a server which creates several at the same time
	pptx.onWarning = (message) => warnings.push(message)
	build(pptx)
	const fileName = await pptx.writeFile({ fileName: fileURLToPath(new URL(`${name}.pptx`, import.meta.url)) })
	// Anywhere else, a warning means that a deck uses something in a way which does not work
	if (warnings.length > 0 && !COMBINATIONS.includes(name)) throw new Error(`${name}: ${warnings.join('\n')}`)
	console.log(fileName, warnings.length > 0 ? `(${warnings.length} warnings, as expected)` : '')
}
