import { DEF_SLIDE_MARGIN_IN } from '../constants'
import type { BorderProps, CellData, PresLayout, SlideLayout, TableProps } from '../types'
import { describe, muted, warn } from '../utils/misc'
import { coordToEmu, EMU, toSides, type Sides } from '../utils/units'

/** Cell which starts in a certain row and column */
export interface GridCell {
	cell: CellData
	col: number
	colspan: number
	rowspan: number
}

export interface TableGrid {
	/** Cells by the row they start in */
	rows: GridCell[][]
	columnCount: number
}

/** A table with more columns than this is a mistake, and would take minutes to create */
const MAX_COLUMNS = 1000
/** Inches */
const MAX_COLUMN_WIDTH = 1000
/** Every position of a table gets a cell in the file, also the ones which its rows leave out */
const MAX_CELLS = 100000

/** Number of columns or rows a cell covers */
function toSpan (value: unknown, option: string): number {
	if (value === undefined || value === null) return 1
	const span = Math.floor(Number(value))
	if (span >= 1) return span
	warn(`Invalid \`${option}\`: ${describe(value)}. It should be a number of 1 or more, so it is ignored`)
	return 1
}

/**
 * Determine the column of every cell, as rows do not include the cells covered by a `rowspan` of earlier rows
 *
 * EX: (A0:rowspan=3, B1:rowspan=2, C1:colspan=2)
 *
 *	/------|------|------|------\
 *	|  A0  |  B0  |  C0  |  D0  |
 *	|      |  B1  |  C1         |
 *	|      |      |  C2  |  D2  |
 *	\------|------|------|------/
 */
export function createGrid (rows: CellData[][]): TableGrid {
	/** Number of rows each column is still covered for */
	const covered: number[] = []
	let columnCount = 1

	const gridRows = rows.map((row, rowIdx) => {
		let col = 0
		const cells = row.map(cell => {
			while (covered[col] > 0) col++
			let colspan = toSpan(cell.options.colspan, 'colspan')
			if (!(col + colspan <= MAX_COLUMNS)) throw new Error(`A table cannot have more than ${MAX_COLUMNS} columns. Check row ${rowIdx + 1}, where a cell has \`colspan\` ${describe(cell.options.colspan ?? 1)}`)
			const rowspan = Math.min(toSpan(cell.options.rowspan, 'rowspan'), rows.length - rowIdx)
			// A cell cannot cover a column which is taken by a cell above it
			for (let idx = 1; idx < colspan; idx++) {
				if (!(covered[col + idx] > 0)) continue
				warn(`Row ${rowIdx + 1} has a cell with \`colspan\` ${colspan} which overlaps a cell above it with a \`rowspan\`. It is limited to ${idx}`)
				colspan = idx
			}
			const gridCell = { cell, col, colspan, rowspan }
			for (let idx = 0; idx < colspan; idx++) covered[col + idx] = rowspan
			col += colspan
			return gridCell
		})
		columnCount = Math.max(columnCount, covered.length)
		for (let idx = 0; idx < covered.length; idx++) if (covered[idx] > 0) covered[idx]--
		return cells
	})
	if (rows.length * columnCount > MAX_CELLS) throw new Error(`A table cannot have more than ${MAX_CELLS} cells, and this one has ${rows.length} rows of ${columnCount} columns`)
	return { rows: gridRows, columnCount }
}

/**
 * Get the width of each column
 * @param width - width of the table, in the same unit as `scale` results in
 * @param scale - converts inches
 */
export function getColumnWidths (colW: TableProps['colW'], columnCount: number, width: number, scale = 1): number[] {
	return getOwnColumnWidths(colW, columnCount)?.map(value => value * scale) ?? Array.from({ length: columnCount }, () => width / columnCount)
}

/** @returns the widths which `colW` gives the columns (inches), or `undefined` when they share the width of the table instead */
export function getOwnColumnWidths (colW: TableProps['colW'], columnCount: number): number[] | undefined {
	if (colW === undefined || colW === null) return undefined

	const widths = Array.isArray(colW) ? colW.map(Number) : [Number(colW)]
	// One width is the width of every column, which cannot be nothing
	if (widths.some(value => !(value >= 0 && value <= MAX_COLUMN_WIDTH)) || (widths.length === 1 && widths[0] === 0)) {
		warn(`Invalid \`colW\`: ${describe(colW)}. Use the width of every column in inches, such as [2, 1.5, 1.5], or one width for all of them. Using equal widths`)
		return undefined
	}
	if (widths.length === 1) return Array.from({ length: columnCount }, () => widths[0])
	if (widths.length !== columnCount) {
		warn(`\`colW\` has ${widths.length} widths, but the table has ${columnCount} columns. Using equal widths`)
		return undefined
	}
	return widths
}

/**
 * Number of columns, without the warnings which `createGrid()` has about the cells
 * @param known - number of columns of the table which these rows are a part of
 */
export const countColumns = (rows: CellData[][], known = 0): number => Math.max(known, muted(() => createGrid(rows).columnCount))

/** Get the 4 sides (top, right, bottom, left) of a border */
export function getBorders (border: TableProps['border']): Array<BorderProps | null> {
	if (!border) return [null, null, null, null]
	return Array.isArray(border) ? [0, 1, 2, 3].map(side => border[side] || null) : [border, border, border, border]
}

/**
 * Width of a table (inches). Without one, it ends at the right margin of the slide
 * @param x - position of the table, when it does not come from its options
 * @param columnCount - makes this the width which the table has in the file: widths of columns (`colW`) come before the width of the table
 */
export function getTableWidth (options: TableProps, presLayout: PresLayout, slideLayout: SlideLayout | undefined, x = options.x, columnCount?: number): number {
	const columnWidths = columnCount ? muted(() => getOwnColumnWidths(options.colW, columnCount)) : undefined
	if (columnWidths) return columnWidths.reduce((sum, value) => sum + value, 0)
	if (options.w) return Math.abs(coordToEmu(options.w, 'X', presLayout)) / EMU
	const [, right, , left] = getTableMargins(options, slideLayout)
	return Math.max(1, (presLayout.width - coordToEmu(x, 'X', presLayout, left)) / EMU - right)
}

/** Space to keep free around a table (inches) */
export function getTableMargins (options: TableProps, slideLayout: SlideLayout | undefined): Sides {
	return toSides(options.slideMargin ?? slideLayout?._margin, DEF_SLIDE_MARGIN_IN)
}
