/**
 * Types used by the source code. Public ones are defined once, in `types/index.d.ts`
 */

import type PPTForge from '../types/index'
import type Slide from './slide'
import type { SerializedChart } from './chart/options'

export type { SerializedChart }

export type AccessibilityIssue = PPTForge.AccessibilityIssue
export type LayoutIssue = PPTForge.LayoutIssue
export type AddSlideProps = PPTForge.AddSlideProps
export type AutoPageProps = PPTForge.AutoPageProps
export type BackgroundProps = PPTForge.BackgroundProps
export type BorderProps = PPTForge.BorderProps
export type BulletProps = PPTForge.BulletProps
export type ChartCatAxisProps = PPTForge.ChartCatAxisProps
export type ChartGridLine = PPTForge.ChartGridLine
export type ChartLineCap = PPTForge.ChartLineCap
export type ChartName = PPTForge.ChartName
export type ChartOptions = PPTForge.ChartOptions
export type ChartSeries = PPTForge.ChartSeries
export type Color = PPTForge.Color
export type ComboChart = PPTForge.ComboChart
export type ConnectorPoint = PPTForge.ConnectorPoint
export type ConnectorProps = PPTForge.ConnectorProps
export type ConnectorSide = PPTForge.ConnectorSide
export type Coord = PPTForge.Coord
export type DataOrPathProps = PPTForge.DataOrPathProps
export type GradientProps = PPTForge.GradientProps
export type GroupProps = PPTForge.GroupProps
export type HyperlinkProps = PPTForge.HyperlinkProps
export type ImageProps = PPTForge.ImageProps
export type LayoutProps = PPTForge.LayoutProps
export type Margin = PPTForge.Margin
export type MediaProps = PPTForge.MediaProps
export type ObjectNameProps = PPTForge.ObjectNameProps
export type OutputByType = PPTForge.OutputByType
export type OutputTypeName = PPTForge.OutputTypeName
export type PlaceholderTypeName = PPTForge.PlaceholderTypeName
export type PositionProps = PPTForge.PositionProps
export type SectionProps = PPTForge.SectionProps
export type ShadowProps = PPTForge.ShadowProps
export type ShapeFillProps = PPTForge.ShapeFillProps
export type ShapeLineProps = PPTForge.ShapeLineProps
export type ShapePoint = PPTForge.ShapePoint
export type ShapeName = PPTForge.ShapeName
export type ShapeProps = PPTForge.ShapeProps
export type SlideMasterObject = PPTForge.SlideMasterObject
export type SlideMasterProps = PPTForge.SlideMasterProps
export type SlideNumberProps = PPTForge.SlideNumberProps
export type TableCell = PPTForge.TableCell
export type TableCellProps = PPTForge.TableCellProps
export type TableProps = PPTForge.TableProps
export type TableRow = PPTForge.TableRow
export type TableToSlidesProps = PPTForge.TableToSlidesProps
export type TextGlowProps = PPTForge.TextGlowProps
export type TextProps = PPTForge.TextProps
export type TextPropsOptions = PPTForge.TextPropsOptions
export type ThemeProps = PPTForge.ThemeProps
export type TransitionProps = PPTForge.TransitionProps
export type TrendlineProps = PPTForge.TrendlineProps
export type WriteBaseProps = PPTForge.WriteBaseProps
export type WriteFileProps = PPTForge.WriteFileProps
export type WriteProps<T extends OutputTypeName = OutputTypeName> = PPTForge.WriteProps<T>

/** Slide size in EMU (users work with inches) */
export interface PresLayout {
	name: string
	width: number
	height: number
}

// Relationships ====================================================================================

/** A file of the package. Files with the same source are only stored once */
export interface MediaSource {
	/** URL, local file or base64 data */
	source: string
	extn: string
	contentType: string
}
/** Everything a slide links to. Its position in the list determines its id (`rId1` is the first) */
export type Relation =
	| { type: 'hyperlink', url: string }
	| { type: 'slide', slide: number }
	| { type: 'chart', chart: SerializedChart }
	| { type: 'image' | 'audio' | 'video' | 'media', media: MediaSource }
	| { type: 'onlineVideo', url: string }
	/** Original of an SVG image, of which another relationship has the fallback */
	| { type: 'svg', fallbackRelId: number }

// Objects ==========================================================================================

export interface TextRun {
	text: string
	options: TextPropsOptions
}
export interface CellData {
	runs: TextRun[]
	options: TableCellProps
}

export interface PlaceholderInfo {
	name: string
	type: PlaceholderTypeName
	idx: number
	hasPrompt: boolean
}
interface BaseObject {
	/** Name of the placeholder this object fills */
	placeholder?: string
	objectName: string
	altText?: string
	decorative?: boolean
}
export interface TextObject extends BaseObject {
	type: 'text'
	shape: ShapeName
	/** `null` for shapes without text */
	runs: TextRun[] | null
	options: TextPropsOptions & ShapeProps
	/** Only for the placeholders of a slide master */
	placeholderInfo?: PlaceholderInfo
}
export interface ImageObject extends BaseObject {
	type: 'image'
	relId: number
	options: ImageProps
}
export interface MediaObject extends BaseObject {
	type: 'media'
	mediaType: NonNullable<MediaProps['type']>
	linkRelId: number
	/** Online videos have no embedded file */
	mediaRelId?: number
	coverRelId: number
	options: PositionProps
}
export interface ChartObject extends BaseObject {
	type: 'chart'
	relId: number
	options: PositionProps
}
export interface TableObject extends BaseObject {
	type: 'table'
	rows: CellData[][]
	options: TableProps
	/** Whether this is the rest of a table which started on an earlier slide */
	isContinued?: boolean
	/** Number of columns of the whole table, for a part of it which may only have shorter rows */
	columnCount?: number
}
export interface ConnectorObject extends BaseObject {
	type: 'connector'
	options: ConnectorProps
}
export interface GroupObject extends BaseObject {
	type: 'group'
	children: SlideObject[]
	rotate?: number
}
export type SlideObject = TextObject | ImageObject | MediaObject | ChartObject | TableObject | ConnectorObject | GroupObject

/** What slides and slide masters have in common */
export interface SlideBase {
	_name: string
	_rels: Relation[]
	_objects: SlideObject[]
	_presLayout: PresLayout
	/** Image of the background. It becomes a relationship when the slide is exported, so replacing a background leaves nothing behind */
	_backgroundMedia?: MediaSource
	_slideLayout?: SlideLayout
	/** What messages call it. EX: `Slide 2` */
	_getLabel: () => string
	background?: BackgroundProps
	color?: Color
	slideNumber?: SlideNumberProps
	title?: string
}
export interface SlideLayout extends SlideBase {
	_margin?: Margin
	_placeholders: Map<string, TextObject>
}

/** Group of slides */
export interface Section {
	title: string
	/** Holds the slides which were added without a section, as PowerPoint requires one for all slides */
	isDefault: boolean
	slides: Slide[]
}

/** Document properties */
export interface Metadata {
	title: string
	subject: string
	author: string
	company: string
	keywords: string
	category: string
	description: string
	revision: string
}
