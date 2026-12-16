/**
 * Splits tables which are too long for a slide.
 * Text can only be measured by PowerPoint itself, so this relies on estimates (which `autoPageCharWeight` and `autoPageLineWeight` can adjust)
 */

import { DEF_FONT_SIZE } from '../constants'
import type { CellData, PresLayout, SlideLayout, TableCellProps, TableProps, TextPropsOptions, TextRun } from '../types'
import { clamp, inherit, warn } from '../utils/misc'
import { coordToEmu, EMU } from '../utils/units'
import { cellMarginToEmu } from '../xml/table'
import { MAX_FONT_SIZE, type ContinuedBullet } from '../xml/text'
import { createGrid, getColumnWidths, getOwnColumnWidths, getTableMargins, getTableWidth, type GridCell } from './grid'

/** Average number of characters which fit in a width equal to the font size */
const CHARS_PER_EM = 2.3
/** Height of a line, as percentage of the font size (inches per point) */
const LINE_HEIGHT = 1.67
const POINTS_PER_INCH = 72
/** Characters of most East Asian scripts are twice as wide */
const WIDE_CHARS = /[ᄀ-ᅟ⺀-꓏가-힣豈-﫿︰-﹯＀-｠￠-￦]/

export interface TablePage {
	rows: CellData[][]
	options: TableProps
	/** Number of columns of the whole table, when this is a part of it */
	columnCount?: number
}

type Bullet = TextRun['options']['bullet']

/**
 * Part of a run which is on a single line
 * - `startsParagraph` is false for text which goes on where the line before it ended
 * - `lead` is the run which its paragraph starts with, and gets its look from
 */
interface Piece { run: TextRun, text: string, endsLine: boolean, startsParagraph: boolean, lead: TextRun }
interface Line { pieces: Piece[], height: number }

interface MeasuredCell extends GridCell {
	options: TableCellProps
	lines: Line[]
	/** Top and bottom margin (inches) */
	margins: number
	height: number
}

/** Space between the title of a slide and a table which continues below it (inches) */
const TITLE_GAP = 0.15

/**
 * Where a table starts on the slides which continue it (inches): at the top margin, or below the title when the slide master has one.
 * These slides repeat the title of the first one, and the table should not be on top of it
 */
function getNextY (startY: number, marginTop: number, presLayout: PresLayout, slideLayout: SlideLayout | undefined): number {
	const title = [...slideLayout?._placeholders.values() ?? []].find(({ placeholderInfo }) => placeholderInfo?.type === 'title')
	if (!title) return marginTop
	const bottom = (coordToEmu(title.options.y, 'Y', presLayout) + Math.abs(coordToEmu(title.options.h, 'Y', presLayout))) / EMU
	// A table which is next to the title, or above it, has nothing to avoid
	if (!(bottom > marginTop) || startY < bottom) return marginTop
	return Math.min(startY, bottom + TITLE_GAP)
}

export function paginateTable (rows: CellData[][], options: TableProps, presLayout: PresLayout, slideLayout: SlideLayout | undefined): TablePage[] {
	const slideHeight = presLayout.height / EMU
	const margins = getTableMargins(options, slideLayout)
	const startY = coordToEmu(options.y, 'Y', presLayout, margins[0]) / EMU
	const nextY = clamp(options.autoPageSlideStartY, 0, slideHeight, getNextY(startY, margins[0], presLayout, slideLayout))
	const maxHeight = options.h ? Math.abs(coordToEmu(options.h, 'Y', presLayout)) / EMU : Infinity
	const getCapacity = (pageIdx: number): number => Math.min(maxHeight, slideHeight - margins[2] - (pageIdx === 0 ? startY : nextY))

	const grid = createGrid(rows)
	const width = getTableWidth(options, presLayout, slideLayout)
	const ownWidths = getOwnColumnWidths(options.colW, grid.columnCount)
	const columnWidths = ownWidths ?? getColumnWidths(undefined, grid.columnCount, width)
	const measured = grid.rows.map(row => row.map(cell => measureCell(cell, options, columnWidths)))
	const minHeights = rows.map((_, idx) => clamp(Array.isArray(options.rowH) ? options.rowH[idx] : options.rowH, 0, 100, 0))
	const heights = getRowHeights(measured, minHeights)

	let headerCount = options.autoPageRepeatHeader ? Math.round(clamp(options.autoPageHeaderRows, 0, rows.length, 1)) : 0
	// A header ends where its cells do: half a cell cannot be repeated
	for (let idx = 0; idx < headerCount; idx++) for (const { rowspan } of grid.rows[idx]) headerCount = Math.max(headerCount, idx + rowspan)
	// When everything is a header, there is nothing to continue
	if (headerCount >= rows.length) headerCount = 0
	let headerHeight = heights.slice(0, headerCount).reduce((sum, height) => sum + height, 0)
	// A header which takes most of a slide leaves no room for the rows it is the header of
	if (headerCount > 0 && headerHeight > getCapacity(1) / 2) {
		const [header, room] = [headerHeight, getCapacity(1)].map(inches => Math.round(inches * 100) / 100)
		warn(`The header of the table is about ${header} inches high, and slides have ${room} inches for the table, so it is not repeated. Use a smaller \`fontSize\`, less text in the header, or fewer \`autoPageHeaderRows\``)
		headerCount = 0
		headerHeight = 0
	}

	const pages: Array<{ rows: CellData[][], minHeights: number[] }> = [{ rows: [], minHeights: [] }]
	let available = getCapacity(0)
	let isEmpty = true
	const addRow = (row: CellData[], height: number, minHeight: number): void => {
		const page = pages[pages.length - 1]
		page.rows.push(row)
		page.minHeights.push(minHeight)
		available -= height
		isEmpty = false
	}
	const addPage = (): void => {
		pages.push({ rows: rows.slice(0, headerCount), minHeights: minHeights.slice(0, headerCount) })
		available = getCapacity(pages.length - 1) - headerHeight
		isEmpty = true
	}
	const nextPageSize = getCapacity(1) - headerHeight

	for (let idx = 0; idx < rows.length;) {
		// Rows connected by a `rowspan` stay together when possible
		const end = getBlockEnd(grid.rows, idx)
		const blockHeight = heights.slice(idx, end).reduce((sum, height) => sum + height, 0)
		const isHeader = idx < headerCount
		// NOTE: The start of a page has to accept something, otherwise there is no end to this
		if (blockHeight > available && !isEmpty && !isHeader && (blockHeight <= nextPageSize || available <= 0)) addPage()

		if (blockHeight <= available || isHeader) {
			for (let row = idx; row < end; row++) addRow(rows[row], heights[row], minHeights[row])
		} else if (end - idx === 1 && measured[idx].length > 0) {
			splitRow(measured[idx], minHeights[idx])
		} else {
			for (let row = idx; row < end; row++) {
				const isSplit = heights[row] > available && !isEmpty
				if (isSplit) addPage()
				addRow(isSplit ? continueSpans(measured, idx, row) : rows[row], heights[row], minHeights[row])
			}
		}
		idx = end
	}

	/** Spread the lines of a row over as many pages as needed */
	function splitRow (cells: MeasuredCell[], minHeight: number): void {
		const positions = cells.map(() => 0)
		const isDone = (): boolean => cells.every((cell, idx) => positions[idx] >= cell.lines.length)
		while (!isDone()) {
			const parts = cells.map((cell, idx) => {
				const start = positions[idx]
				let height = cell.margins
				let count = 0
				while (start + count < cell.lines.length && height + cell.lines[start + count].height <= available) height += cell.lines[start + count++].height
				return { start, count, height }
			})
			if (parts.every(part => part.count === 0)) {
				if (!isEmpty) {
					addPage()
					continue
				}
				// A table which starts low on its slide has more room on the next ones, so only one line stays here (a table needs a row).
				// Otherwise not even a single line fits on a slide of its own, and more slides would not help
				const most = available < nextPageSize ? 1 : Infinity
				parts.forEach((part, idx) => {
					const { lines, margins } = cells[idx]
					part.count = Math.min(most, lines.length - part.start)
					part.height = lines.slice(part.start, part.start + part.count).reduce((sum, line) => sum + line.height, margins)
				})
			}
			parts.forEach((part, idx) => (positions[idx] += part.count))
			// The last part makes the row as high as it has to be
			const rest = isDone() ? minHeight : 0
			addRow(cells.map((cell, idx) => {
				const { start, count } = parts[idx]
				return { ...cell.cell, runs: toRuns(cell.lines.slice(start, start + count), cell.options.bullet, countNumbered(cell.lines.slice(0, start), cell.options.bullet)) }
			}), Math.max(rest, ...parts.map(part => part.height)), rest)
			if (!isDone()) addPage()
		}
	}

	return pages.map((page, idx) => ({
		rows: page.rows,
		columnCount: grid.columnCount,
		options: {
			...options,
			// Rows only share the height when there is a single page, as the last one is not full
			...(pages.length > 1 ? { h: undefined } : {}),
			...(idx > 0 ? { y: nextY, headerRow: options.headerRow && headerCount > 0 } : {}),
			w: options.w ?? width,
			// Widths which cannot be used were reported once, which is enough
			colW: ownWidths,
			rowH: Array.isArray(options.rowH) ? page.minHeights : options.rowH,
		},
	}))
}

/**
 * Estimate how high a table is (inches), going by its text and the minimum height of its rows
 * @param width - width which the columns share when they have none of their own, when it is not what the options say (inches)
 * @param columnCount - number of columns of the whole table, when this is a part of it
 */
export function estimateTableHeight (rows: CellData[][], options: TableProps, presLayout: PresLayout, slideLayout: SlideLayout | undefined, width?: number, columnCount = 0): number {
	const grid = createGrid(rows)
	const columnWidths = getColumnWidths(options.colW, Math.max(grid.columnCount, columnCount), width ?? getTableWidth(options, presLayout, slideLayout))
	const measured = grid.rows.map(row => row.map(cell => measureCell(cell, options, columnWidths)))
	const minHeights = rows.map((_, idx) => clamp(Array.isArray(options.rowH) ? options.rowH[idx] : options.rowH, 0, 100, 0))
	const height = getRowHeights(measured, minHeights).reduce((sum, value) => sum + value, 0)
	return Math.max(height, options.h ? Math.abs(coordToEmu(options.h, 'Y', presLayout)) / EMU : 0)
}

/**
 * Estimate how high a text is (inches)
 * @param options - options of the text as a whole
 * @param width - space the lines have (inches)
 * @param scale - size of the characters, compared to their font size
 */
export function estimateTextHeight (runs: TextRun[], options: TextPropsOptions, width: number, defaultSize: number, scale = 1): number {
	return estimateTextSize(runs, options, width, defaultSize, scale).h
}

/** Text boxes have wider characters on average than the numbers and short words of tables */
const TEXT_BOX_CHAR_WEIGHT = -0.2
/** Space which a bullet and the indent of its text take up (inches) */
const BULLET_INDENT = 0.375

/**
 * Estimate the space which the text of a text box needs (inches): the width of its longest line, and the height of all lines
 * @param width - space the lines have (inches)
 * @param scale - size of the characters, compared to their font size
 */
export function estimateTextSize (runs: TextRun[], options: TextPropsOptions, width: number, defaultSize: number, scale = 1): { w: number, h: number } {
	const hasBullet = runs.some(run => run.options.bullet ?? options.bullet)
	const indent = hasBullet ? BULLET_INDENT : 0
	const defaultFontSize = toFontSize(options.fontSize, defaultSize)
	// NOTE: A bullet of the box as a whole is for every paragraph, while a bullet of a run starts one
	const items = runs.map(run => ({ text: run.text, options: inherit<TextPropsOptions>({ fontSize: options.fontSize }, run.options) }))
	const lines = toLines(items, defaultFontSize, Math.max(0.1, (width - indent) / scale), { autoPageCharWeight: TEXT_BOX_CHAR_WEIGHT })
	const widest = Math.max(0, ...lines.map(line => line.pieces.reduce((sum, piece, idx) => {
		const text = idx === line.pieces.length - 1 ? piece.text.trimEnd() : piece.text
		return sum + (measureText(text) * toFontSize(piece.run.options.fontSize, defaultFontSize)) / (CHARS_PER_EM + TEXT_BOX_CHAR_WEIGHT) / POINTS_PER_INCH
	}, 0)))
	const paragraphs = 1 + runs.filter((run, idx) => idx < runs.length - 1 && (run.options.breakLine || runs[idx + 1].options.bullet)).length

	const exact = clamp(options.lineSpacing, 0, 1584, 0) / POINTS_PER_INCH
	const multiple = clamp(options.lineSpacingMultiple, 0, 132, 1) || 1
	const text = lines.reduce((sum, line) => sum + (exact || line.height * multiple), 0)
	const between = (clamp(options.paraSpaceBefore, 0, 1584, 0) + clamp(options.paraSpaceAfter, 0, 1584, 0)) / POINTS_PER_INCH
	return { w: Math.min(width, widest * scale + indent), h: (text + paragraphs * between) * scale }
}

function measureCell (gridCell: GridCell, tableOptions: TableProps, columnWidths: number[]): MeasuredCell {
	const options = inherit<TableCellProps>(inherit<TableCellProps>({ fontSize: DEF_FONT_SIZE }, tableOptions), gridCell.cell.options)
	const [top, right, bottom, left] = cellMarginToEmu(options.margin).map(emu => emu / EMU)
	const width = columnWidths.slice(gridCell.col, gridCell.col + gridCell.colspan).reduce((sum, value) => sum + value, 0)
	// The default margins are part of the estimated number of characters
	const lines = toLines(gridCell.cell.runs, toFontSize(options.fontSize, DEF_FONT_SIZE), Math.max(0.1, width - Math.max(0, left + right - 0.2)), tableOptions)
	return { ...gridCell, options, lines, margins: top + bottom, height: top + bottom + lines.reduce((sum, line) => sum + line.height, 0) }
}

/** Font size (points) as it ends up in the file */
const toFontSize = (value: unknown, fallback: number): number => clamp(value, 1, MAX_FONT_SIZE, fallback)

/** Break text into the lines it has in a column of this width (inches) */
function toLines (runs: TextRun[], defaultSize: number, width: number, options: TableProps): Line[] {
	const charsPerEm = CHARS_PER_EM + clamp(options.autoPageCharWeight, -1, 1, 0)
	const lineHeight = (LINE_HEIGHT + clamp(options.autoPageLineWeight, -1, 1, 0)) / 100
	const maxWidth = width * POINTS_PER_INCH

	const lines: Line[] = []
	let pieces: Piece[] = []
	let used = 0
	const endLine = (): void => {
		const size = Math.max(...pieces.map(piece => toFontSize(piece.run.options.fontSize, defaultSize)))
		lines.push({ pieces, height: size * lineHeight })
		pieces = []
		used = 0
	}

	let startsParagraph = true
	let lead: TextRun | undefined
	for (const run of runs.length > 0 ? runs : [{ text: '', options: {} }]) {
		if (pieces.length > 0 && (run.options.bullet || run.options.softBreakBefore)) endLine()
		if (run.options.bullet) startsParagraph = true
		if (startsParagraph || !lead) lead = run
		const charWidth = toFontSize(run.options.fontSize, defaultSize) / charsPerEm
		for (const word of splitWords(run.text, Math.max(1, Math.floor(maxWidth / charWidth)))) {
			const wordWidth = measureText(word) * charWidth
			if (pieces.length > 0 && used + measureText(word.trimEnd()) * charWidth > maxWidth) endLine()
			const last = pieces[pieces.length - 1]
			if (last?.run === run) last.text += word
			else pieces.push({ run, text: word, endsLine: false, startsParagraph, lead })
			startsParagraph = false
			used += wordWidth
		}
		if (run.options.breakLine) {
			pieces[pieces.length - 1].endsLine = true
			endLine()
			startsParagraph = true
		}
	}
	if (pieces.length > 0) endLine()
	return lines
}

function measureText (text: string): number {
	let width = 0
	for (const char of text) width += WIDE_CHARS.test(char) ? 2 : 1
	return width
}

/** Split text after its spaces. Words which are too long for a line are broken as well */
function splitWords (text: string, maxLength: number): string[] {
	const words = text.match(/\S+\s*|\s+/g) ?? ['']
	return words.flatMap(word => {
		if (measureText(word.trimEnd()) <= maxLength) return [word]
		// NOTE: A word can be as long as a book, so every character is looked at once
		const parts: string[] = []
		let [part, width] = ['', 0]
		for (const char of word) {
			const charWidth = measureText(char)
			if (part && width + charWidth > maxLength) {
				parts.push(part)
				part = ''
				width = 0
			}
			part += char
			width += charWidth
		}
		return [...parts, part]
	})
}

const isNumbered = (bullet: Bullet): boolean => typeof bullet === 'object' && bullet?.type === 'number'

/**
 * Count the items of the numbered list which these lines end with
 * @param inherited - bullet of the text as a whole, for paragraphs without their own
 */
function countNumbered (lines: Line[], inherited: Bullet): number {
	let count = 0
	for (const { pieces } of lines) {
		for (const { run, startsParagraph } of pieces) {
			if (startsParagraph) count = isNumbered(run.options.bullet ?? inherited) ? count + 1 : 0
		}
	}
	return count
}

/** What a paragraph gets from the text it starts with */
const PARAGRAPH_OPTIONS = ['align', 'indentLevel', 'lineSpacing', 'lineSpacingMultiple', 'paraSpaceAfter', 'paraSpaceBefore', 'rtlMode', 'tabStops'] as const

/**
 * Reverse of `toLines()`, for some of the lines
 * @param inherited - bullet of the text as a whole, for paragraphs without their own
 * @param numbersBefore - number of items which the numbered list has before these lines, when they go on with it
 */
function toRuns (lines: Line[], inherited?: Bullet, numbersBefore = 0): TextRun[] {
	const result: Array<Piece> = []
	for (const { pieces } of lines) {
		for (const piece of pieces) {
			const last = result[result.length - 1]
			if (last?.run === piece.run && !last.endsLine) Object.assign(last, { text: last.text + piece.text, endsLine: piece.endsLine })
			else result.push({ ...piece })
		}
	}
	let isSameList = true
	return result.map(({ run, text, endsLine, startsParagraph, lead }, idx) => {
		const options: TextRun['options'] = { ...run.options, breakLine: endsLine }
		const bullet = lead.options.bullet ?? inherited
		const own: ContinuedBullet = typeof bullet === 'object' && bullet !== null ? bullet : {}
		if (idx === 0 && !startsParagraph) {
			// The rest of a paragraph which began on the slide before looks the same
			if (run !== lead) for (const key of PARAGRAPH_OPTIONS) Object.assign(options, { [key]: options[key] ?? lead.options[key] })
			// And the rest of a list item is not a new item
			const continued: ContinuedBullet = { ...own, continued: true }
			if (bullet) options.bullet = continued
		} else if (startsParagraph) {
			isSameList &&= isNumbered(bullet)
			// A numbered list goes on with the number which follows
			if (isSameList && numbersBefore > 0) options.bullet = { ...own, numberStartAt: Math.round(clamp(own.numberStartAt, 1, 32767, 1)) + numbersBefore }
		}
		return { text, options }
	})
}

function getRowHeights (rows: MeasuredCell[][], minHeights: number[]): number[] {
	const heights = rows.map((row, idx) => Math.max(minHeights[idx], ...row.filter(cell => cell.rowspan === 1).map(cell => cell.height)))
	// PowerPoint makes the last row higher when a cell needs more space than its rows have
	rows.forEach((row, idx) => row.forEach(({ rowspan, height }) => {
		const total = heights.slice(idx, idx + rowspan).reduce((sum, value) => sum + value, 0)
		if (rowspan > 1 && height > total) heights[idx + rowspan - 1] += height - total
	}))
	return heights
}

/** @returns index of the first row after `start` which no cell extends to */
function getBlockEnd (rows: GridCell[][], start: number): number {
	let end = start + 1
	for (let idx = start; idx < end; idx++) for (const { rowspan } of rows[idx]) end = Math.max(end, idx + rowspan)
	return end
}

/** Get the cells of a row, including what is left of the cells which started on the previous page */
function continueSpans (rows: MeasuredCell[][], blockStart: number, rowIdx: number): CellData[] {
	const cells = rows[rowIdx].map(({ cell, col }) => ({ cell, col }))
	for (let idx = blockStart; idx < rowIdx; idx++) {
		for (const { cell, col, rowspan } of rows[idx]) {
			const rest = idx + rowspan - rowIdx
			if (rest > 0) cells.push({ col, cell: { runs: [], options: { ...cell.options, rowspan: rest } } })
		}
	}
	return cells.sort((a, b) => a.col - b.col).map(({ cell }) => cell)
}
