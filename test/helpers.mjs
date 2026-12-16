import assert from 'node:assert/strict'
import path from 'node:path'
import { XMLParser, XMLValidator } from 'fast-xml-parser'
import JSZip from 'jszip'
import PPTForge from '../dist/pptforge.mjs'

export { PPTForge }

/** 1x1 pixel PNG */
export const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='
export const SVG_TEXT = '<svg xmlns="http://www.w3.org/2000/svg" width="20" height="10"><rect width="20" height="10"/></svg>'
export const SVG = `data:image/svg+xml;base64,${btoa(SVG_TEXT)}`

/**
 * Collect the warnings of a test, instead of writing them to the console
 * @returns {string[]} the warnings, which are added as they are given
 */
export function collectWarnings (t) {
	const warnings = []
	PPTForge.onWarning = (message) => warnings.push(message)
	t.after(() => { PPTForge.onWarning = null })
	return warnings
}

const parser = new XMLParser({ ignoreAttributes: false, attributeNamePrefix: '' })
const asArray = (value) => (value === undefined ? [] : [value].flat())

/**
 * Export a presentation and check the integrity of the resulting package
 * @returns {Promise<{ names: string[], read: (name: string) => string, slide: (num?: number) => string }>}
 */
export async function exportDeck (pptx) {
	const zip = await JSZip.loadAsync(await pptx.write({ outputType: 'nodebuffer' }))
	const names = Object.values(zip.files).filter((file) => !file.dir).map((file) => file.name)
	const xml = new Map()
	for (const name of names.filter((name) => /\.(xml|rels)$/.test(name))) xml.set(name, await zip.file(name).async('string'))
	const read = (name) => {
		assert.ok(xml.has(name), `missing part: ${name}`)
		return xml.get(name)
	}

	checkPackage(names, xml)

	// RULE: the extension of images matches their content
	const signatures = { png: /^\x89PNG/, jpeg: /^\xff\xd8/, gif: /^GIF8/, svg: /<svg/ }
	for (const name of names.filter((name) => /media\/image/.test(name))) {
		const signature = signatures[name.split('.').pop()]
		if (signature) assert.match(await zip.file(name).async('binarystring'), signature, name)
	}

	return { names, read, slide: (num = 1) => read(`ppt/slides/slide${num}.xml`), bytes: (name) => zip.file(name).async('nodebuffer') }
}

/**
 * Order of child elements, as defined by ISO/IEC 29500.
 * Only contains elements that are easy to get wrong
 */
const SERIES = ['idx', 'order', 'tx', 'spPr', 'invertIfNegative', 'marker', 'explosion', 'dPt', 'dLbls', 'trendline', 'errBars', 'cat', 'xVal', 'val', 'yVal', 'smooth', 'shape', 'bubbleSize', 'bubble3D', 'extLst']
const AXIS = ['axId', 'scaling', 'delete', 'axPos', 'majorGridlines', 'minorGridlines', 'title', 'numFmt', 'majorTickMark', 'minorTickMark', 'tickLblPos', 'spPr', 'txPr', 'crossAx', 'crosses', 'crossesAt']
const ORDER = {
	'p:sld': ['cSld', 'clrMapOvr', 'transition', 'timing'],
	'p:cNvPr': ['hlinkClick', 'hlinkHover', 'extLst'],
	'p:sldMaster': ['cSld', 'clrMap', 'sldLayoutIdLst', 'transition', 'timing', 'hf', 'txStyles'],
	'p:presentation': ['sldMasterIdLst', 'notesMasterIdLst', 'sldIdLst', 'sldSz', 'notesSz', 'defaultTextStyle', 'extLst'],
	'p:spPr': ['xfrm', 'custGeom', 'prstGeom', 'noFill', 'solidFill', 'gradFill', 'blipFill', 'pattFill', 'ln', 'effectLst'],
	'a:ln': ['noFill', 'solidFill', 'gradFill', 'prstDash', 'round', 'bevel', 'miter', 'headEnd', 'tailEnd'],
	'a:rPr': ['ln', 'noFill', 'solidFill', 'gradFill', 'pattFill', 'effectLst', 'highlight', 'uLnTx', 'uLn', 'uFillTx', 'uFill', 'latin', 'ea', 'cs', 'sym', 'hlinkClick'],
	'a:pPr': ['lnSpc', 'spcBef', 'spcAft', 'buClrTx', 'buClr', 'buSzTx', 'buSzPct', 'buFontTx', 'buFont', 'buNone', 'buAutoNum', 'buChar', 'tabLst', 'defRPr'],
	'a:tcPr': ['lnL', 'lnR', 'lnT', 'lnB', 'noFill', 'solidFill', 'gradFill', 'pattFill'],
	'c:chart': ['title', 'autoTitleDeleted', 'view3D', 'floor', 'sideWall', 'backWall', 'plotArea', 'legend', 'plotVisOnly', 'dispBlanksAs'],
	'c:ser': SERIES,
	'c:dLbls': ['dLbl', 'delete', 'numFmt', 'spPr', 'txPr', 'dLblPos', 'showLegendKey', 'showVal', 'showCatName', 'showSerName', 'showPercent', 'showBubbleSize', 'separator', 'showLeaderLines', 'leaderLines', 'extLst'],
	'c:dLbl': ['idx', 'delete', 'layout', 'tx', 'numFmt', 'spPr', 'txPr', 'dLblPos', 'showLegendKey', 'showVal', 'showCatName', 'showSerName', 'showPercent', 'showBubbleSize', 'separator', 'extLst'],
	'c:trendline': ['name', 'spPr', 'trendlineType', 'order', 'period', 'forward', 'backward', 'intercept', 'dispRSqr', 'dispEq', 'trendlineLbl'],
	'c:barChart': ['barDir', 'grouping', 'varyColors', 'ser', 'dLbls', 'gapWidth', 'overlap', 'serLines', 'axId'],
	'c:lineChart': ['grouping', 'varyColors', 'ser', 'dLbls', 'dropLines', 'hiLowLines', 'upDownBars', 'marker', 'smooth', 'axId'],
	'c:catAx': [...AXIS, 'auto', 'lblAlgn', 'lblOffset', 'tickLblSkip', 'tickMarkSkip', 'noMultiLvlLbl'],
	'c:valAx': [...AXIS, 'crossBetween', 'majorUnit', 'minorUnit', 'dispUnits'],
}
const orderedParser = new XMLParser({ preserveOrder: true, ignoreAttributes: true, trimValues: false })

function checkOrder (nodes, part) {
	for (const node of nodes) {
		const name = Object.keys(node)[0]
		if (!Array.isArray(node[name])) continue
		checkOrder(node[name], part)
		if (!ORDER[name]) continue
		const children = node[name].map((child) => Object.keys(child)[0]).filter((child) => child !== '#text' && !child.startsWith('mc:')).map((child) => child.split(':')[1])
		const positions = children.map((child) => {
			assert.ok(ORDER[name].includes(child), `${part}: unexpected <${child}> in <${name}>`)
			return ORDER[name].indexOf(child)
		})
		assert.deepEqual(positions, [...positions].sort((a, b) => a - b), `${part}: children of <${name}> are out of order: ${children.join(', ')}`)
	}
}

/** PowerPoint asks to repair (or refuses to open) files breaking any of these rules */
function checkPackage (names, xml) {
	// RULE: XML is well-formed
	xml.forEach((content, name) => assert.equal(XMLValidator.validate(content), true, `malformed XML in ${name}`))

	// RULE: elements are in the order of the schema
	xml.forEach((content, name) => checkOrder(orderedParser.parse(content), name))

	// RULE: every part has a content type, and only existing parts are declared
	const types = parser.parse(xml.get('[Content_Types].xml')).Types
	const extensions = asArray(types.Default).map((item) => item.Extension)
	const overrides = asArray(types.Override).map((item) => item.PartName.slice(1))
	assert.equal(new Set(extensions).size, extensions.length, 'duplicate content type extensions')
	overrides.forEach((name) => assert.ok(names.includes(name), `content type declared for missing part: ${name}`))
	names.filter((name) => name !== '[Content_Types].xml').forEach((name) => {
		assert.ok(overrides.includes(name) || extensions.includes(name.split('.').pop()), `no content type for ${name}`)
	})

	// RULE: relationship ids are unique, their targets exist, and every id used by a part is defined
	xml.forEach((content, name) => {
		if (!name.endsWith('.rels')) return
		const rels = asArray(parser.parse(content).Relationships.Relationship)
		const ids = rels.map((rel) => rel.Id)
		assert.equal(new Set(ids).size, ids.length, `duplicate relationship ids in ${name}`)

		const partDir = path.posix.join(path.posix.dirname(name), '..')
		rels.filter((rel) => rel.TargetMode !== 'External').forEach((rel) => {
			const target = rel.Target.startsWith('/') ? rel.Target.slice(1) : path.posix.join(partDir, rel.Target)
			assert.ok(names.includes(target), `${name} links to missing part: ${target}`)
		})

		const part = xml.get(path.posix.join(partDir, path.posix.basename(name, '.rels')))
		for (const [, id] of (part || '').matchAll(/ r:(?:id|embed|link)="([^"]+)"/g)) assert.ok(ids.includes(id), `${name} does not define ${id}`)
	})

	// RULE: every master has a theme of its own
	const themes = names.filter((name) => /^ppt\/(slide|notes)Masters\/_rels\//.test(name)).map((name) => xml.get(name).match(/theme\/theme\d+\.xml/)[0])
	assert.equal(new Set(themes).size, themes.length, 'masters share a theme')

	// RULE: labels of a whole chart cannot have a style in Office, so they have to be part of a series (see `dLbls` in MS-OI29500)
	xml.forEach((content, name) => {
		if (/^ppt\/charts\/chart\d+\.xml$/.test(name)) assert.doesNotMatch(content, /<\/c:ser><c:dLbls>/, `labels outside of a series in ${name}`)
	})

	// RULE: connectors are attached to objects which exist
	xml.forEach((content, name) => {
		const ids = new Set([...content.matchAll(/<p:cNvPr id="([^"]+)"/g)].map((match) => match[1]))
		for (const [, id] of content.matchAll(/<a:(?:st|end)Cxn id="([^"]+)"/g)) assert.ok(ids.has(id), `connector attached to missing object ${id} in ${name}`)
	})

	// RULE: shape ids are unique per slide
	xml.forEach((content, name) => {
		if (!/^ppt\/slide(s|Layouts)\/[^/]+\.xml$/.test(name)) return
		const ids = [...content.matchAll(/<p:cNvPr id="([^"]+)"/g)].map((match) => match[1])
		assert.equal(new Set(ids).size, ids.length, `duplicate shape ids in ${name}: ${ids}`)
	})
}

/** Read the workbook behind a chart */
export async function readWorkbook (deck, num = 1) {
	const book = await JSZip.loadAsync(await deck.bytes(`ppt/embeddings/Microsoft_Excel_Worksheet${num}.xlsx`))
	return await book.file('xl/worksheets/sheet1.xml').async('string')
}

export const count = (text, regex) => [...text.matchAll(new RegExp(regex, 'g'))].length
export const matches = (text, regex) => [...text.matchAll(regex)].map((match) => match[1])
