/** Reads HTML tables, including how they look */

import type { BorderProps, TableCellProps, TableRow } from '../types'

export interface HtmlTable {
	rows: TableRow[]
	/** Number of rows in `<thead>` */
	headerRows: number
	/** Width of each column (pixels) */
	columns: Array<{ width: number, minWidth?: number, fixedWidth?: number }>
}

let canvas: CanvasRenderingContext2D | null | undefined
const colors = new Map<string, number[]>()

/** Let the browser tell what a color is, as CSS has many ways to write one (`oklch()`, `color-mix()` and so on) */
function parseColor (color: string): number[] {
	const simple = /^rgba?\(([\d.]+), ([\d.]+), ([\d.]+)(?:, ([\d.]+))?\)$/.exec(color)
	if (simple) return simple.slice(1).filter(part => part !== undefined).map(Number)

	let parts = colors.get(color)
	if (parts) return parts
	canvas ??= document.createElement('canvas').getContext?.('2d', { willReadFrequently: true })
	if (canvas) {
		canvas.clearRect(0, 0, 1, 1)
		canvas.fillStyle = '#000'
		canvas.fillStyle = color
		canvas.fillRect(0, 0, 1, 1)
		const [red, green, blue, alpha] = canvas.getImageData(0, 0, 1, 1).data
		// NOTE: The colors of a pixel are multiplied by its alpha, which loses precision for very transparent ones
		parts = [red, green, blue, alpha / 255]
	} else {
		parts = (color.match(/[\d.]+/g) ?? []).map(Number)
	}
	if (colors.size < 1000) colors.set(color, parts)
	return parts
}

/** Convert CSS colors such as `rgb(1, 2, 3)` to hex. Alpha becomes a transparency */
function readColor (color: string): { color: string, transparency: number } {
	const [red = 0, green = 0, blue = 0, alpha = 1] = parseColor(color).map(value => (Number.isFinite(value) ? value : 0))
	return {
		color: [red, green, blue].map(value => Math.min(255, Math.max(0, Math.round(value))).toString(16).padStart(2, '0')).join('').toUpperCase(),
		transparency: Math.round((1 - alpha) * 100),
	}
}

/**
 * Backgrounds are transparent by default, in which case the one of the row or table shows.
 * One which is partly transparent is a layer on top of the ones below it, such as the light gray of every other row
 */
function readBackground (cell: Element, table: Element): TableCellProps['fill'] {
	// Color and alpha of the layers so far, from the top
	let [red, green, blue, alpha] = [0, 0, 0, 0]
	for (let element: Element | null = cell; element && alpha < 0.995; element = element === table ? null : element.parentElement) {
		const [layerRed = 0, layerGreen = 0, layerBlue = 0, layerAlpha = 1] = parseColor(getComputedStyle(element).backgroundColor).map(value => (Number.isFinite(value) ? value : 0))
		// What shows of this layer is what the layers on top of it let through
		const share = Math.min(1, Math.max(0, layerAlpha)) * (1 - alpha)
		if (share <= 0) continue
		const [above, total] = [alpha, alpha + share]
		const blend = (top: number, below: number): number => (top * above + below * share) / total
		red = blend(red, layerRed)
		green = blend(green, layerGreen)
		blue = blend(blue, layerBlue)
		alpha = total
	}
	const transparency = Math.round((1 - alpha) * 100)
	if (transparency >= 100) return undefined
	const color = [red, green, blue].map(value => Math.min(255, Math.max(0, Math.round(value))).toString(16).padStart(2, '0')).join('').toUpperCase()
	return transparency > 0 ? { color, transparency } : { color }
}

function readCellOptions (cell: HTMLTableCellElement, table: Element): TableCellProps {
	const style = getComputedStyle(cell)
	// NOTE: A pixel becomes a point everywhere, so the proportions of the table remain the same
	const toPoints = (value: string): number => Math.round((parseFloat(value) || 0) * 100) / 100

	const align = ({ center: 'center', right: 'right', end: style.direction === 'rtl' ? 'left' : 'right', justify: 'justify' } as const)[style.textAlign] ?? 'left'
	const valign = ({ top: 'top', bottom: 'bottom' } as const)[style.verticalAlign] ?? 'middle'
	const sides = ['top', 'right', 'bottom', 'left'] as const
	const border = sides.map((side): BorderProps => {
		const lineStyle = style.getPropertyValue(`border-${side}-style`)
		const pt = toPoints(style.getPropertyValue(`border-${side}-width`))
		if (pt === 0 || lineStyle === 'none' || lineStyle === 'hidden') return { type: 'none' }
		return { type: ['dashed', 'dotted'].includes(lineStyle) ? 'dash' : 'solid', pt, color: readColor(style.getPropertyValue(`border-${side}-color`)).color }
	}) as [BorderProps, BorderProps, BorderProps, BorderProps]

	return {
		align,
		valign,
		border,
		bold: style.fontWeight === 'bold' || Number(style.fontWeight) >= 500,
		italic: style.fontStyle === 'italic',
		color: readColor(style.color).color,
		colspan: cell.colSpan,
		rowspan: cell.rowSpan,
		fill: readBackground(cell, table),
		fontFace: style.fontFamily.split(',')[0].replace(/["']/g, '').trim() || undefined,
		fontSize: toPoints(style.fontSize) || undefined,
		margin: toMargin(sides.map(side => toPoints(style.getPropertyValue(`padding-${side}`)))),
	}
}

/** Margins below 1 are taken as inches, so convert those */
function toMargin (points: number[]): [number, number, number, number] {
	return (points.some(value => value >= 1) ? points : points.map(value => value / 72)) as [number, number, number, number]
}

export function readHtmlTable (table: string | HTMLTableElement): HtmlTable {
	const element = typeof table === 'string' ? document.getElementById(table.replace(/^#/, '')) : table
	if (!(element instanceof HTMLTableElement)) throw new Error(`tableToSlides(): there is no table with id "${String(table)}"`)

	// The header comes first and the footer last, whatever their position in the document is
	const headerRows = element.tHead ? [...element.tHead.rows] : []
	const footerRows = element.tFoot ? [...element.tFoot.rows] : []
	const bodyRows = [...element.rows].filter(row => !headerRows.includes(row) && !footerRows.includes(row))
	const htmlRows = [...headerRows, ...bodyRows, ...footerRows].filter(row => row.cells.length > 0)
	if (htmlRows.length === 0) throw new Error('tableToSlides(): the table has no cells')

	// Columns are measured in the row which shows most of them: the first one which is complete and has the most cells
	const getSpan = (row: HTMLTableRowElement): number => [...row.cells].reduce((sum, cell) => sum + cell.colSpan, 0)
	const columnCount = Math.max(...htmlRows.map(getSpan))
	const measured = htmlRows.reduce((best, row) => (getSpan(row) === columnCount && (getSpan(best) < columnCount || row.cells.length > best.cells.length) ? row : best))
	const columns = [...measured.cells].flatMap(cell => {
		const [minWidth, fixedWidth] = [Number(cell.dataset.pptxMinWidth) || undefined, Number(cell.dataset.pptxWidth) || undefined]
		return Array.from({ length: cell.colSpan }, () => ({ width: cell.offsetWidth / cell.colSpan, minWidth, fixedWidth }))
	})
	// Without a `<thead>`, a first row of nothing but `<th>` is the header
	const isHeading = headerRows.length === 0 && htmlRows.length > 1 && [...htmlRows[0].cells].every(cell => cell.tagName === 'TH')

	return {
		rows: htmlRows.map(row => [...row.cells].map(cell => ({ text: cell.innerText ?? cell.textContent ?? '', options: readCellOptions(cell, element) }))),
		// NOTE: Rows without cells are left out, so they do not count
		headerRows: isHeading ? 1 : headerRows.filter(row => row.cells.length > 0).length,
		columns,
	}
}

/** Give columns their share of the width (inches) */
export function toColumnWidths (columns: HtmlTable['columns'], width: number): number[] {
	// Columns with a width of their own leave the rest to the others
	const others = columns.filter(column => column.fixedWidth === undefined)
	const rest = Math.max(0, width - columns.reduce((sum, column) => sum + (column.fixedWidth ?? 0), 0))
	// NOTE: Tables which are not visible have no width at all
	const total = others.reduce((sum, column) => sum + column.width, 0)
	return columns.map(column => column.fixedWidth ?? Math.max(column.minWidth ?? 0, rest * (total > 0 ? column.width / total : 1 / others.length)))
}
