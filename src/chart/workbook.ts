/**
 * Creates the Excel workbook embedded in every chart, which PowerPoint opens for "Edit Data".
 * Chart XML refers to the cells of this workbook, so both use the same columns
 */

import JSZip from 'jszip'
import { el, NS, textEl, XML_HEADER } from '../utils/xml'
import { isXY, type NormalizedSeries, type SerializedChart } from './options'

type Cell = string | number | null

/** @example 1 = 'A', 27 = 'AA' */
export function columnName (column: number): string {
	let name = ''
	for (let rest = column; rest > 0; rest = Math.floor((rest - 1) / 26)) name = String.fromCharCode(65 + ((rest - 1) % 26)) + name
	return name
}

/** Columns used by a series (1 is the first). The ones before hold the categories or X values */
export function seriesColumns (chart: SerializedChart, series: NormalizedSeries): { values: number, sizes: number } {
	if (chart.type === 'bubble' || chart.type === 'bubble3D') return { values: 2 + series.index * 2, sizes: 3 + series.index * 2 }
	const values = (isXY(chart.type) ? 1 : chart.categories.length) + series.index + 1
	return { values, sizes: values }
}

/** @example cellRange(2, 5) // Sheet1!$B$2:$B$6 */
export function cellRange (column: number, count: number, lastColumn = column): string {
	return `Sheet1!$${columnName(column)}$2:$${columnName(lastColumn)}$${Math.max(count, 1) + 1}`
}

export const headerCell = (column: number): string => `Sheet1!$${columnName(column)}$1`

/** Arrange the data in columns, each starting with its header */
function getColumns (chart: SerializedChart): Cell[][] {
	const series = chart.parts.flatMap(part => part.series)

	if (isXY(chart.type)) {
		const hasSizes = chart.type !== 'scatter'
		return [[chart.xName, ...chart.xValues], ...series.flatMap(item => [[item.name, ...item.values], ...(hasSizes ? [[`Size ${item.index + 1}`, ...item.sizes]] : [])])]
	}
	// The outermost level comes first
	return [...chart.categories.map(level => ['', ...level]).reverse(), ...series.map(item => [item.name, ...item.values])]
}

/** @param dateColumn - position of the column holding dates (if any), which are numbers shown as a date */
function sheetXml (columns: Cell[][], dateColumn = -1): string {
	const rowCount = Math.max(...columns.map(column => column.length))
	const rows = Array.from({ length: rowCount }, (_, row) => {
		const cells = columns.map((column, idx) => {
			const cell = column[row] ?? ''
			const ref = `${columnName(idx + 1)}${row + 1}`
			if (cell === '') return ''
			if (typeof cell === 'number') return el('c', { r: ref, s: idx === dateColumn ? DATE_STYLE : undefined }, `<v>${cell}</v>`)
			// Excel removes spaces around text, unless told otherwise
			const text = String(cell)
			return el('c', { r: ref, t: 'inlineStr' }, el('is', null, textEl('t', text, { 'xml:space': text.trim() === text ? undefined : 'preserve' })))
		})
		return el('row', { r: row + 1 }, cells)
	})
	return el('worksheet', { xmlns: NS.x },
		el('dimension', { ref: `A1:${columnName(columns.length)}${rowCount}` }),
		'<sheetFormatPr defaultRowHeight="15"/>',
		el('cols', null, el('col', { min: 1, max: columns.length, width: 14, customWidth: 1 })),
		'<sheetData>', rows, '</sheetData>')
}

/** Position of the style for dates in `cellXfs` */
const DATE_STYLE = 1
const OFFICE_RELS = NS.r
const SHEET_TYPES = 'application/vnd.openxmlformats-officedocument.spreadsheetml'

const STATIC_PARTS: Record<string, string> = {
	'[Content_Types].xml':
		`<Types xmlns="${NS.contentTypes}">` +
		'<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
		'<Default Extension="xml" ContentType="application/xml"/>' +
		`<Override PartName="/xl/workbook.xml" ContentType="${SHEET_TYPES}.sheet.main+xml"/>` +
		`<Override PartName="/xl/worksheets/sheet1.xml" ContentType="${SHEET_TYPES}.worksheet+xml"/>` +
		`<Override PartName="/xl/styles.xml" ContentType="${SHEET_TYPES}.styles+xml"/>` +
		'</Types>',
	'_rels/.rels': `<Relationships xmlns="${NS.relationships}"><Relationship Id="rId1" Type="${OFFICE_RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
	'xl/workbook.xml': `<workbook xmlns="${NS.x}" xmlns:r="${NS.r}"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
	'xl/_rels/workbook.xml.rels':
		`<Relationships xmlns="${NS.relationships}">` +
		`<Relationship Id="rId1" Type="${OFFICE_RELS}/worksheet" Target="worksheets/sheet1.xml"/>` +
		`<Relationship Id="rId2" Type="${OFFICE_RELS}/styles" Target="styles.xml"/>` +
		'</Relationships>',
	'xl/styles.xml':
		`<styleSheet xmlns="${NS.x}">` +
		'<fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts>' +
		'<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
		'<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
		'<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
		// 14 is the date format of the language of the reader
		'<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>' +
		'<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
		'</styleSheet>',
}

export async function createWorkbook (chart: SerializedChart): Promise<Uint8Array> {
	const zip = new JSZip()
	for (const name in STATIC_PARTS) zip.file(name, XML_HEADER + STATIC_PARTS[name], { createFolders: false })
	zip.file('xl/worksheets/sheet1.xml', XML_HEADER + sheetXml(getColumns(chart), chart.isDateAxis ? 0 : -1), { createFolders: false })
	return await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
}
