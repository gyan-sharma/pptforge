import { DEF_CELL_BORDER, DEF_CELL_MARGIN_IN, DEF_FONT_SIZE } from '../constants'
import { createGrid, getBorders, getColumnWidths, type GridCell } from '../table/grid'
import type { TableCellProps, TableObject } from '../types'
import { fillXml, solidFillXml } from '../utils/color'
import { inherit, oneOf, toNumber } from '../utils/misc'
import { inchToEmu, pointsToEmu, toSides, type Sides } from '../utils/units'
import { el, val } from '../utils/xml'
import type { XmlContext } from './context'
import { anchorXml, emptyParagraphXml, paragraphsXml } from './text'

/** "No Style, No Grid": some apps draw a grid when there is no style at all */
const TABLE_STYLE = '<a:tableStyleId>{2D5ABB26-0587-4C30-8999-92F81FD0307C}</a:tableStyleId>'

/** Margins of at least 1 are points, smaller ones are inches */
export function cellMarginToEmu (margin: TableCellProps['margin']): Sides {
	const sides = toSides(margin, DEF_CELL_MARGIN_IN)
	const toEmu = sides.some(side => side >= 1) ? pointsToEmu : inchToEmu
	// NOTE: Text cannot start before its cell does
	return sides.map(side => Math.max(0, toEmu(side))) as Sides
}

/**
 * Create `a:tbl`
 * @param width - width of the table, unless there are column widths (EMU)
 * @param height - height to share by the rows, unless there are row heights. 0 makes rows as small as their text allows
 */
export function tableXml (ctx: XmlContext, { rows, options, columnCount: known = 0 }: TableObject, width: number, height: number): { xml: string, width: number, height: number } {
	const grid = createGrid(rows)
	// Every part of a table which continues on other slides has the columns of the whole table
	const columnCount = Math.max(grid.columnCount, known)
	const columnWidths = getColumnWidths(options.colW, columnCount, width, inchToEmu(1)).map(Math.round)
	const rowHeights = rows.map((_, idx) => {
		const rowH = toNumber(Array.isArray(options.rowH) ? options.rowH[idx] : options.rowH, 'rowH', [0, 100])
		return rowH ? inchToEmu(rowH) : Math.round(height / rows.length)
	})

	// Text has the color of the slide, unless the table or the cell has one
	const defaults = inherit<TableCellProps>({ fontSize: DEF_FONT_SIZE, color: ctx.slide.color }, options)
	const emptyText = el('a:txBody', null, '<a:bodyPr/><a:lstStyle/>', emptyParagraphXml(ctx))

	// Every position needs a cell, including the ones covered by another cell. Rows which are too short get cells which look like the others
	const cells = rows.map(() => new Array<string>(columnCount).fill(el('a:tc', null, emptyText, cellPropsXml(defaults))))
	grid.rows.forEach((row, rowIdx) => row.forEach(gridCell => {
		const { cell, col, colspan, rowspan } = gridCell
		const opts = inherit(defaults, cell.options)
		const props = cellPropsXml(opts)
		for (let down = 0; down < rowspan; down++) {
			for (let right = 0; right < colspan; right++) {
				const attrs = spanAttrs(gridCell, down, right)
				const isCovered = down > 0 || right > 0
				cells[rowIdx + down][col + right] = el('a:tc', attrs, isCovered ? emptyText : el('a:txBody', null, '<a:bodyPr/><a:lstStyle/>', paragraphsXml(ctx, cell.runs, opts)), props)
			}
		}
	}))

	return {
		xml: el('a:tbl', null,
			el('a:tblPr', { rtl: options.rtlMode ? true : undefined, firstRow: options.headerRow ? true : undefined, firstCol: options.headerColumn ? true : undefined }, TABLE_STYLE),
			el('a:tblGrid', null, columnWidths.map(w => el('a:gridCol', { w }))),
			cells.map((row, idx) => el('a:tr', { h: rowHeights[idx] }, row))),
		width: columnWidths.reduce((sum, value) => sum + value, 0),
		height: rowHeights.reduce((sum, value) => sum + value, 0),
	}
}

function spanAttrs ({ colspan, rowspan }: GridCell, down: number, right: number): Record<string, number | undefined> {
	return {
		rowSpan: down === 0 && rowspan > 1 ? rowspan : undefined,
		gridSpan: right === 0 && colspan > 1 ? colspan : undefined,
		hMerge: right > 0 ? 1 : undefined,
		vMerge: down > 0 ? 1 : undefined,
	}
}

function cellPropsXml (opts: TableCellProps): string {
	const [marT, marR, marB, marL] = cellMarginToEmu(opts.margin)
	const [top, right, bottom, left] = getBorders(opts.border)
	const hasBorder = !!opts.border
	const textDirection = oneOf(opts.textDirection, ['horz', 'vert', 'vert270', 'wordArtVert'], 'horz', 'textDirection')
	// IMPORTANT: The order of borders matters
	const borders = hasBorder && [['lnL', left], ['lnR', right], ['lnT', top], ['lnB', bottom]] as const

	return el('a:tcPr', {
		marL,
		marR,
		marT,
		marB,
		vert: textDirection === 'horz' ? undefined : textDirection,
		anchor: anchorXml(opts.valign),
	},
	borders && borders.map(([name, border]) => {
		const { color = DEF_CELL_BORDER.color } = border ?? {}
		const type = border ? oneOf(border.type, ['none', 'dash', 'solid'], DEF_CELL_BORDER.type, 'border.type') : 'none'
		const pt = toNumber(border?.pt, 'border.pt', [0, 1584], DEF_CELL_BORDER.pt)
		if (type === 'none' || pt <= 0) return el(`a:${name}`, { w: 0 }, '<a:noFill/>')
		return el(`a:${name}`, { w: pointsToEmu(pt), cap: 'flat', cmpd: 'sng', algn: 'ctr' }, solidFillXml(color), val('a:prstDash', type === 'dash' ? 'sysDash' : 'solid'))
	}),
	fillXml(opts.fill))
}
