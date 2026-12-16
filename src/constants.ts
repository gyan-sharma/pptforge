import type { BorderProps } from './types'
import type { Sides } from './utils/units'

export const DEF_CELL_BORDER = { type: 'solid', color: '666666', pt: 1 } as const satisfies BorderProps
/** "Normal" margins in PowerPoint ("Narrow" is 0.05 for all sides) */
export const DEF_CELL_MARGIN_IN: Sides = [0.05, 0.1, 0.05, 0.1]
export const DEF_FONT_COLOR = '000000'
export const DEF_FONT_SIZE = 12
export const DEF_LANG = 'en-US'
export const DEF_LAYOUT = 'LAYOUT_16x9'
export const DEF_MASTER_NAME = 'DEFAULT'
export const DEF_SHAPE_LINE_COLOR = '333333'
export const DEF_SLIDE_MARGIN_IN: Sides = [0.5, 0.5, 0.5, 0.5]

export const CHART_COLORS = ['C0504D', '4F81BD', '9BBB59', '8064A2', '4BACC6', 'F79646', '628FC6', 'C86360']
export const PIE_COLORS = ['5DA5DA', 'FAA43A', '60BD68', 'F17CB0', 'B2912F', 'B276B2', 'DECF3F', 'F15854', 'A7A7A7']

// Values available as `PPTForge.<Name>` and `pptx.<Name>`
export { ShapeType } from './shapes'
export const AlignH = { left: 'left', center: 'center', right: 'right', justify: 'justify' } as const
export const AlignV = { top: 'top', middle: 'middle', bottom: 'bottom' } as const
export const ChartType = {
	area: 'area',
	bar: 'bar',
	bar3d: 'bar3D',
	bubble: 'bubble',
	bubble3d: 'bubble3D',
	doughnut: 'doughnut',
	line: 'line',
	pie: 'pie',
	radar: 'radar',
	scatter: 'scatter',
} as const
export const OutputType = {
	arraybuffer: 'arraybuffer',
	base64: 'base64',
	binarystring: 'binarystring',
	blob: 'blob',
	nodebuffer: 'nodebuffer',
	uint8array: 'uint8array',
} as const
export const PlaceholderType = { title: 'title', body: 'body', image: 'pic', chart: 'chart', table: 'tbl', media: 'media' } as const
export const SchemeColor = {
	text1: 'tx1',
	text2: 'tx2',
	background1: 'bg1',
	background2: 'bg2',
	accent1: 'accent1',
	accent2: 'accent2',
	accent3: 'accent3',
	accent4: 'accent4',
	accent5: 'accent5',
	accent6: 'accent6',
} as const
