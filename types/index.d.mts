// Type definitions for PPTForge (the library itself is checked against these as well)

export as namespace PPTForge

export default PPTForge

declare class PPTForge {
	/**
	 * Receives every warning about input which was ignored or corrected, instead of the console (`null` restores the console).
	 * Messages say where the problem is, such as `Slide 2, "Chart 1": …`.
	 * This is for all presentations which have no `onWarning` of their own: where several are made at the same time, as on a server, give each its own
	 * @example const warnings = []; PPTForge.onWarning = message => warnings.push(message)
	 * @example PPTForge.onWarning = message => { throw new Error(message) } // strict: stop at the first one
	 */
	static onWarning: ((message: string) => void) | null
	/**
	 * Receives the warnings about this presentation only, instead of `PPTForge.onWarning` or the console (`null` restores those).
	 * Use it where presentations are made for several people at the same time, so the warnings of one do not end up with another
	 * @default null
	 * @example const warnings = []; pptx.onWarning = message => warnings.push(message)
	 */
	onWarning: ((message: string) => void) | null

	/** Library version */
	readonly version: string

	// Values for options, available on instances (`pptx.ChartType.bar`) and the class (`PPTForge.ChartType.bar`)
	readonly AlignH: typeof PPTForge.AlignH
	readonly AlignV: typeof PPTForge.AlignV
	readonly ChartType: typeof PPTForge.ChartType
	readonly OutputType: typeof PPTForge.OutputType
	readonly PlaceholderType: typeof PPTForge.PlaceholderType
	readonly SchemeColor: typeof PPTForge.SchemeColor
	readonly ShapeType: typeof PPTForge.ShapeType

	/**
	 * Name of the slide size
	 * - `LAYOUT_16x9` (10 x 5.625 inches)
	 * - `LAYOUT_16x10` (10 x 6.25 inches)
	 * - `LAYOUT_4x3` (10 x 7.5 inches)
	 * - `LAYOUT_WIDE` (13.33 x 7.5 inches)
	 * - the name of a size created by `defineLayout()`
	 * @default 'LAYOUT_16x9'
	 */
	layout: string
	/** Name and size (inches) of the current layout */
	readonly presLayout: Readonly<PPTForge.LayoutProps>
	/**
	 * Number of the first slide
	 * @default 1
	 */
	firstSlideNumber: number
	/** Slides added so far */
	readonly slides: readonly PPTForge.Slide[]
	/** Fonts and colors of the presentation */
	theme: PPTForge.ThemeProps
	/**
	 * Whether the presentation is laid out right-to-left
	 * @default false
	 */
	rtlMode: boolean
	/**
	 * Language of the text (BCP 47), which PowerPoint uses for spell checking, and screen readers for pronunciation.
	 * Text and charts can have their own `lang`
	 * @default 'en-US'
	 * @example 'de-DE'
	 */
	lang: string
	/**
	 * Treat shapes and connectors without text, and without `altText`, as decoration (`decorative: true`), so that they need no description one by one.
	 * Pictures, charts and media still need `altText`. Use it for diagrams and illustrations made of many shapes, and give `altText` to the group or shape which carries meaning
	 * @default false
	 */
	decorativeShapes: boolean
	/**
	 * Kinds of links which are allowed (links to files next to the presentation, like `docs/report.pdf`, are `file`).
	 * Other links are left out with a warning, as PowerPoint opens whatever a link refers to
	 * @default ['http', 'https', 'mailto', 'tel']
	 * @example pptx.linkSchemes.push('file')
	 */
	linkSchemes: string[]
	/**
	 * Loads the images and media which a `path` refers to, instead of reading files from disk or fetching URLs.
	 * Use it to limit which locations can be read when paths come from people or AI models, or to add a cache or credentials.
	 * What it returns has to be an image, audio or video, as for files
	 * @example pptx.loadMedia = async path => new Uint8Array(await (await fetch(new URL(path, 'https://assets.example.com/'))).arrayBuffer())
	 */
	loadMedia: ((path: string) => PPTForge.MediaContent | Promise<PPTForge.MediaContent>) | null

	// Document properties (PowerPoint: File > Info)
	title: string
	subject: string
	author: string
	company: string
	/** Tags, separated by commas */
	keywords: string
	category: string
	/** Shown as "Comments" in PowerPoint */
	description: string
	/**
	 * Revision number (whole number)
	 * @default '1'
	 */
	revision: string

	/**
	 * Add a slide
	 * @param props - options, or just the name of a slide master
	 * @example pptx.addSlide({ masterName: 'CONTENT', sectionTitle: 'Results' })
	 */
	addSlide(props?: PPTForge.AddSlideProps | string): PPTForge.Slide
	/**
	 * Add a section, which groups slides in PowerPoint
	 * @param props - options, or just the title
	 * @example pptx.addSection({ title: 'Results' })
	 */
	addSection(props: PPTForge.SectionProps | string): void
	/**
	 * Look for accessibility problems, following the rules of the Accessibility Checker in PowerPoint
	 * @example console.table(pptx.checkAccessibility())
	 */
	checkAccessibility(): PPTForge.AccessibilityIssue[]
	/**
	 * Look for objects which are probably not where they were meant to be: outside of the slide, too small for their text,
	 * or partly on top of each other. Sizes of text are estimates, so this only reports what is clearly off
	 * @example for (const issue of pptx.checkLayout()) console.log(`Slide ${issue.slide}: ${issue.message}`)
	 */
	checkLayout(): PPTForge.LayoutIssue[]
	/**
	 * Define a custom slide size (inches), to be used with `pptx.layout`
	 * @example pptx.defineLayout({ name: 'A4', width: 11.69, height: 8.27 })
	 */
	defineLayout(layout: PPTForge.LayoutProps): void
	/** Define a slide master: a look and placeholders shared by many slides */
	defineSlideMaster(props: PPTForge.SlideMasterProps): void
	/**
	 * Convert an HTML table to one or more slides, including its styles (browsers only)
	 * @param table - id of the table, or the table itself
	 */
	tableToSlides(table: string | PPTForge.HtmlTable, props?: PPTForge.TableToSlidesProps): void

	/**
	 * Save the presentation to disk (Node.js), or download it (browsers)
	 * @param props - options, or just the name of the file
	 * @returns the file name
	 * @example await pptx.writeFile({ fileName: 'report.pptx' })
	 */
	writeFile(props?: PPTForge.WriteFileProps | string): Promise<string>
	/**
	 * Create the presentation in memory
	 * @param props - options, or just the type of output
	 * @example const buffer = await pptx.write({ outputType: 'nodebuffer' })
	 */
	write<T extends PPTForge.OutputTypeName = 'blob'>(props?: PPTForge.WriteProps<T> | T): Promise<PPTForge.OutputByType[T]>
	/**
	 * Create the presentation as a web stream, so it does not need to be held in memory twice
	 * @example return new Response(await pptx.stream())
	 * @example Readable.fromWeb(await pptx.stream()).pipe(res)
	 */
	stream(props?: PPTForge.WriteBaseProps): Promise<ReadableStream<Uint8Array>>
}

declare namespace PPTForge {
	// values for options =============================================================================

	/** `HTMLTableElement`, or `never` in projects without the `dom` library */
	export type HtmlTable = typeof globalThis extends { HTMLTableElement: { prototype: infer Table } } ? Table : never

	export const AlignH: { readonly left: 'left', readonly center: 'center', readonly right: 'right', readonly justify: 'justify' }
	export const AlignV: { readonly top: 'top', readonly middle: 'middle', readonly bottom: 'bottom' }
	export const ChartType: {
		readonly area: 'area'
		readonly bar: 'bar'
		readonly bar3d: 'bar3D'
		readonly bubble: 'bubble'
		readonly bubble3d: 'bubble3D'
		readonly doughnut: 'doughnut'
		readonly line: 'line'
		readonly pie: 'pie'
		readonly radar: 'radar'
		readonly scatter: 'scatter'
	}
	export const OutputType: { readonly [Name in OutputTypeName]: Name }
	export const PlaceholderType: {
		readonly title: 'title'
		readonly body: 'body'
		readonly image: 'pic'
		readonly chart: 'chart'
		readonly table: 'tbl'
		readonly media: 'media'
	}
	export const SchemeColor: {
		readonly text1: 'tx1'
		readonly text2: 'tx2'
		readonly background1: 'bg1'
		readonly background2: 'bg2'
		readonly accent1: 'accent1'
		readonly accent2: 'accent2'
		readonly accent3: 'accent3'
		readonly accent4: 'accent4'
		readonly accent5: 'accent5'
		readonly accent6: 'accent6'
	}
	export const ShapeType: { readonly [Name in ShapeName]: Name }

	export type ConnectorType = 'straight' | 'elbow' | 'curved'
	export type ConnectorSide = 'top' | 'right' | 'bottom' | 'left'
	export type ChartName = 'area' | 'bar' | 'bar3D' | 'bubble' | 'bubble3D' | 'doughnut' | 'line' | 'pie' | 'radar' | 'scatter'
	export type OutputTypeName = 'arraybuffer' | 'base64' | 'binarystring' | 'blob' | 'nodebuffer' | 'uint8array'
	export type PlaceholderTypeName = 'title' | 'body' | 'pic' | 'chart' | 'tbl' | 'media'
	export type ShapeName =
		| 'accentBorderCallout1' | 'accentBorderCallout2' | 'accentBorderCallout3' | 'accentCallout1' | 'accentCallout2' | 'accentCallout3'
		| 'actionButtonBackPrevious' | 'actionButtonBeginning' | 'actionButtonBlank' | 'actionButtonDocument' | 'actionButtonEnd'
		| 'actionButtonForwardNext' | 'actionButtonHelp' | 'actionButtonHome' | 'actionButtonInformation' | 'actionButtonMovie' | 'actionButtonReturn'
		| 'actionButtonSound' | 'arc' | 'bentArrow' | 'bentConnector2' | 'bentConnector3' | 'bentConnector4' | 'bentConnector5' | 'bentUpArrow' | 'bevel'
		| 'blockArc' | 'borderCallout1' | 'borderCallout2' | 'borderCallout3' | 'bracePair' | 'bracketPair' | 'callout1' | 'callout2' | 'callout3' | 'can'
		| 'chartPlus' | 'chartStar' | 'chartX' | 'chevron' | 'chord' | 'circularArrow' | 'cloud' | 'cloudCallout' | 'corner' | 'cornerTabs' | 'cube'
		| 'curvedConnector2' | 'curvedConnector3' | 'curvedConnector4' | 'curvedConnector5' | 'curvedDownArrow' | 'curvedLeftArrow' | 'curvedRightArrow'
		| 'curvedUpArrow' | 'custGeom' | 'decagon' | 'diagStripe' | 'diamond' | 'dodecagon' | 'donut' | 'doubleWave' | 'downArrow' | 'downArrowCallout'
		| 'ellipse' | 'ellipseRibbon' | 'ellipseRibbon2' | 'flowChartAlternateProcess' | 'flowChartCollate' | 'flowChartConnector' | 'flowChartDecision'
		| 'flowChartDelay' | 'flowChartDisplay' | 'flowChartDocument' | 'flowChartExtract' | 'flowChartInputOutput' | 'flowChartInternalStorage'
		| 'flowChartMagneticDisk' | 'flowChartMagneticDrum' | 'flowChartMagneticTape' | 'flowChartManualInput' | 'flowChartManualOperation'
		| 'flowChartMerge' | 'flowChartMultidocument' | 'flowChartOfflineStorage' | 'flowChartOffpageConnector' | 'flowChartOnlineStorage' | 'flowChartOr'
		| 'flowChartPredefinedProcess' | 'flowChartPreparation' | 'flowChartProcess' | 'flowChartPunchedCard' | 'flowChartPunchedTape' | 'flowChartSort'
		| 'flowChartSummingJunction' | 'flowChartTerminator' | 'foldedCorner' | 'frame' | 'funnel' | 'gear6' | 'gear9' | 'halfFrame' | 'heart' | 'heptagon'
		| 'hexagon' | 'homePlate' | 'horizontalScroll' | 'irregularSeal1' | 'irregularSeal2' | 'leftArrow' | 'leftArrowCallout' | 'leftBrace'
		| 'leftBracket' | 'leftCircularArrow' | 'leftRightArrow' | 'leftRightArrowCallout' | 'leftRightCircularArrow' | 'leftRightRibbon'
		| 'leftRightUpArrow' | 'leftUpArrow' | 'lightningBolt' | 'line' | 'lineInv' | 'mathDivide' | 'mathEqual' | 'mathMinus' | 'mathMultiply'
		| 'mathNotEqual' | 'mathPlus' | 'moon' | 'nonIsoscelesTrapezoid' | 'noSmoking' | 'notchedRightArrow' | 'octagon' | 'parallelogram' | 'pentagon'
		| 'pie' | 'pieWedge' | 'plaque' | 'plaqueTabs' | 'plus' | 'quadArrow' | 'quadArrowCallout' | 'rect' | 'ribbon' | 'ribbon2' | 'rightArrow'
		| 'rightArrowCallout' | 'rightBrace' | 'rightBracket' | 'round1Rect' | 'round2DiagRect' | 'round2SameRect' | 'roundRect' | 'rtTriangle'
		| 'smileyFace' | 'snip1Rect' | 'snip2DiagRect' | 'snip2SameRect' | 'snipRoundRect' | 'squareTabs' | 'star10' | 'star12' | 'star16' | 'star24'
		| 'star32' | 'star4' | 'star5' | 'star6' | 'star7' | 'star8' | 'straightConnector1' | 'stripedRightArrow' | 'sun' | 'swooshArrow' | 'teardrop'
		| 'trapezoid' | 'triangle' | 'upArrow' | 'upArrowCallout' | 'upDownArrow' | 'upDownArrowCallout' | 'uturnArrow' | 'verticalScroll' | 'wave'
		| 'wedgeEllipseCallout' | 'wedgeRectCallout' | 'wedgeRoundRectCallout'

	// basics =========================================================================================

	/**
	 * Position or size: inches, or a percentage of the slide
	 * @example 1.5
	 * @example '50%'
	 */
	export type Coord = number | `${number}%`
	/**
	 * Six hexadecimal digits, without `#`
	 * @example 'FF3399'
	 */
	export type HexColor = string & {}
	export type ThemeColor = 'tx1' | 'tx2' | 'bg1' | 'bg2' | 'accent1' | 'accent2' | 'accent3' | 'accent4' | 'accent5' | 'accent6' | 'hlink' | 'folHlink'
	/**
	 * Lighter or darker version of a theme color, same as the ones in the color picker of PowerPoint
	 * @example 'accent1+40%' // 40% lighter
	 * @example 'accent1-25%' // 25% darker
	 */
	export type ThemeColorShade = `${ThemeColor}${'+' | '-'}${number}%`
	/** Hex color (`'FF3399'`), theme color (`pptx.SchemeColor.accent1`) or shade of a theme color (`'accent1+40%'`) */
	export type Color = HexColor | ThemeColor | ThemeColorShade
	/** All sides, or top, right, bottom and left */
	export type Margin = number | [top: number, right: number, bottom: number, left: number]
	export type HAlign = 'left' | 'center' | 'right' | 'justify'
	export type VAlign = 'top' | 'middle' | 'bottom'
	export type DashType = 'solid' | 'dash' | 'dashDot' | 'dot' | 'lgDash' | 'lgDashDot' | 'lgDashDotDot' | 'sysDash' | 'sysDashDot' | 'sysDashDotDot' | 'sysDot'
	export type ArrowType = 'none' | 'arrow' | 'diamond' | 'oval' | 'stealth' | 'triangle'

	export interface PositionProps {
		/** Distance from the left side of the slide (inches or percentage) */
		x?: Coord
		/** Distance from the top of the slide (inches or percentage) */
		y?: Coord
		/** Width (inches or percentage) */
		w?: Coord
		/** Height (inches or percentage) */
		h?: Coord
	}
	/** What `pptx.loadMedia` returns: the content of a file, or a data URL */
	export type MediaContent = ArrayBuffer | Uint8Array | Blob | string
	/** One of these is required */
	export interface DataOrPathProps {
		/**
		 * URL, or local file (Node.js). Files are read when the presentation is exported, see `pptx.loadMedia`.
		 * Only files which are recognized as an image, audio or video are used: for another kind, give the content as `data`
		 * @example 'https://example.com/photo.png'
		 * @example 'images/photo.png'
		 */
		path?: string
		/**
		 * Content as data URL
		 * @example 'data:image/png;base64,iVBORw0KGgo[...]'
		 */
		data?: string
	}
	export interface ObjectNameProps {
		/**
		 * Name of the object (PowerPoint: Home > Arrange > Selection Pane)
		 * @default type and number of the object
		 */
		objectName?: string
		/**
		 * Description for people using a screen reader (PowerPoint: right-click > View Alt Text)
		 * @example 'Bar chart: revenue grew from $42k in Q1 to $82k in Q4'
		 */
		altText?: string
		/**
		 * Whether the object is mere decoration, which screen readers skip (PowerPoint: View Alt Text > Mark as decorative)
		 * @default false
		 */
		decorative?: boolean
	}
	export interface FlipRotateProps {
		/** Mirror horizontally */
		flipH?: boolean
		/** Mirror vertically */
		flipV?: boolean
		/** Degrees, clockwise */
		rotate?: number
	}
	export interface GradientStop {
		/** Color of this stop */
		color: Color
		/**
		 * Position of this color (percent)
		 * @default evenly distributed
		 */
		position?: number
		/** Percent, from 0 (opaque) to 100 (invisible) */
		transparency?: number
	}
	export interface GradientProps {
		/** @default 'linear' */
		type?: 'linear' | 'radial' | 'rectangular'
		/**
		 * Direction of a linear gradient (degrees): 0 is left to right, 90 is top to bottom
		 * @default 0
		 */
		angle?: number
		/**
		 * Two or more colors (100 at most)
		 * @example ['FF3399', '3366FF']
		 * @example [{ color: 'FF3399', position: 0 }, { color: '3366FF', position: 70, transparency: 50 }]
		 */
		stops: Array<Color | GradientStop>
	}
	export interface PatternProps {
		/** @example 'wdUpDiag' */
		type:
		| 'cross' | 'dashDnDiag' | 'dashHorz' | 'dashUpDiag' | 'dashVert' | 'diagBrick' | 'diagCross' | 'divot' | 'dkDnDiag' | 'dkHorz' | 'dkUpDiag' | 'dkVert'
		| 'dnDiag' | 'dotDmnd' | 'dotGrid' | 'horz' | 'horzBrick' | 'lgCheck' | 'lgConfetti' | 'lgGrid' | 'ltDnDiag' | 'ltHorz' | 'ltUpDiag' | 'ltVert'
		| 'narHorz' | 'narVert' | 'openDmnd' | 'pct5' | 'pct10' | 'pct20' | 'pct25' | 'pct30' | 'pct40' | 'pct50' | 'pct60' | 'pct70' | 'pct75' | 'pct80' | 'pct90'
		| 'plaid' | 'shingle' | 'smCheck' | 'smConfetti' | 'smGrid' | 'solidDmnd' | 'sphere' | 'trellis' | 'upDiag' | 'vert' | 'wave' | 'wdDnDiag' | 'wdUpDiag'
		| 'weave' | 'zigZag'
		/** Color of the lines or dots */
		color?: Color
		/** @default 'FFFFFF' */
		background?: Color
	}
	/**
	 * A color, gradient or pattern
	 * @example { color: 'FF3399', transparency: 50 }
	 * @example { gradient: { angle: 90, stops: ['FF3399', '3366FF'] } }
	 * @example { pattern: { type: 'wdUpDiag', color: 'FF3399' } }
	 */
	export interface ShapeFillProps {
		/** Solid color. A `pattern` without a color of its own uses it for its lines or dots */
		color?: Color
		/** Gradient, which is used instead of `color` */
		gradient?: GradientProps
		/** Pattern, which is used instead of a solid color (unless there is a `gradient`) */
		pattern?: PatternProps
		/** Percent, from 0 (opaque) to 100 (invisible) */
		transparency?: number
		/** Use `none` for no fill */
		type?: 'none' | 'solid'
	}
	export interface ShapeLineProps extends ShapeFillProps {
		/**
		 * Points
		 * @default 1
		 */
		width?: number
		/** @default 'solid' */
		dashType?: DashType
		/** Arrowhead at the start of the line */
		beginArrowType?: ArrowType
		/** Arrowhead at the end of the line */
		endArrowType?: ArrowType
	}
	export interface BorderProps {
		/** @default 'solid' */
		type?: 'none' | 'dash' | 'solid'
		/** @default '666666', or '363636' for the areas of a chart, and 'F9F9F9' for `dataBorder` */
		color?: Color
		/**
		 * Points
		 * @default 1, or 0.75 for `dataBorder`
		 */
		pt?: number
	}
	/** One of `url`, `slide` and `action` is required */
	export interface HyperlinkProps {
		/**
		 * Web page, e-mail address or phone number. Other kinds of links need to be allowed by `pptx.linkSchemes`
		 * @example 'https://example.com'
		 * @example 'mailto:hello@example.com'
		 */
		url?: string
		/** Number of the slide to go to (1 is the first) */
		slide?: number
		/** What to do in a slide show */
		action?: 'next' | 'previous' | 'first' | 'last' | 'end'
		/** Text shown when the pointer is over the link */
		tooltip?: string
	}
	export interface ShadowProps {
		/** @default 'outer' */
		type?: 'outer' | 'inner' | 'none'
		/**
		 * Color of the shadow
		 * @default '000000'
		 */
		color?: Color
		/**
		 * From 0 (invisible) to 1 (opaque)
		 * @default 0.75, or 0.35 for charts
		 */
		opacity?: number
		/**
		 * Points (0-100)
		 * @default 8, or 3 for charts
		 */
		blur?: number
		/**
		 * Distance (points, 0-200)
		 * @default 4, or 1.8 for charts
		 */
		offset?: number
		/**
		 * Direction (degrees): 0 is right, 90 is down
		 * @default 270, or 90 for charts
		 */
		angle?: number
		/**
		 * Whether an outer shadow turns along when the object is rotated
		 * @default false, or true for charts
		 */
		rotateWithShape?: boolean
	}

	// text ===========================================================================================

	export interface BulletProps {
		/** @default 'bullet' */
		type?: 'bullet' | 'number'
		/**
		 * Character of the bullet, as hexadecimal Unicode value
		 * @example '25BA' // ►
		 */
		characterCode?: string
		/** Color of the bullet, when different from the text */
		color?: Color
		/**
		 * Space between bullet and text (points)
		 * @default 27
		 */
		indent?: number
		/** @default 'arabicPeriod' */
		numberType?:
		| 'alphaLcParenBoth' | 'alphaLcParenR' | 'alphaLcPeriod' | 'alphaUcParenBoth' | 'alphaUcParenR' | 'alphaUcPeriod'
		| 'arabicParenBoth' | 'arabicParenR' | 'arabicPeriod' | 'arabicPlain'
		| 'romanLcParenBoth' | 'romanLcParenR' | 'romanLcPeriod' | 'romanUcParenBoth' | 'romanUcParenR' | 'romanUcPeriod'
		/** @default 1 */
		numberStartAt?: number
	}
	export interface UnderlineProps {
		/** @default 'sng' */
		style?:
		| 'dash' | 'dashHeavy' | 'dashLong' | 'dashLongHeavy' | 'dbl' | 'dotDash' | 'dotDashHeavy' | 'dotDotDash' | 'dotDotDashHeavy' | 'dotted' | 'dottedHeavy'
		| 'heavy' | 'none' | 'sng' | 'wavy' | 'wavyDbl' | 'wavyHeavy'
		/** Color of the underline, when different from the text */
		color?: Color
	}
	export interface TextGlowProps {
		/** @default 'FFFFFF' */
		color?: Color
		/**
		 * From 0 (invisible) to 1 (opaque)
		 * @default 0.75
		 */
		opacity?: number
		/**
		 * Points
		 * @default 8
		 */
		size?: number
	}
	/** Options shared by text, tables and placeholders */
	export interface TextBaseProps {
		/** Horizontal alignment of the text */
		align?: HAlign
		/**
		 * Vertical alignment of the text
		 * @default 'middle' for text boxes, shapes and slide numbers
		 */
		valign?: VAlign
		/** Bold text */
		bold?: boolean
		/** Italic text */
		italic?: boolean
		/** Underline the text: `true` for a single line, or an object for another style or color */
		underline?: boolean | UnderlineProps
		/** Strike through the text: `true` or `sngStrike` for a single line, `dblStrike` for a double one */
		strike?: boolean | 'dblStrike' | 'sngStrike'
		/** Color of the text */
		color?: Color
		/** Percent, from 0 (opaque) to 100 (invisible) */
		transparency?: number
		/** Background color of the text itself */
		highlight?: Color
		/** @example 'Arial' */
		fontFace?: string
		/**
		 * Weight of the font, from 100 to 900. PowerPoint has only regular and bold, so a weight such as semibold is the name of a font face:
		 * `fontFace: 'Figtree'` with `fontWeight: 600` uses the face `Figtree SemiBold`. The font has to be installed with that name. 400 is regular and 700 is bold.
		 * Needs `fontFace`, and replaces `bold`
		 * @example 600
		 */
		fontWeight?: 100 | 200 | 300 | 400 | 500 | 600 | 700 | 800 | 900
		/** Points */
		fontSize?: number
		/** Start a new line after this text */
		breakLine?: boolean
		/** Start a new line before this text, in the same paragraph (shift+enter in PowerPoint) */
		softBreakBefore?: boolean
		/** Make this a list item */
		bullet?: boolean | BulletProps
		/** Nesting level (0-8) */
		indentLevel?: number
		/**
		 * Language used for proofing, and by screen readers
		 * @default `pptx.lang`
		 * @example 'fr-FR'
		 */
		lang?: string
		/** Tab stops (inches). The first 100 are used */
		tabStops?: Array<{ position: number, alignment?: 'l' | 'r' | 'ctr' | 'dec' }>
	}
	export interface TextPropsOptions extends PositionProps, TextBaseProps, ObjectNameProps, FlipRotateProps {
		/** Raise (positive) or lower (negative) the text (percent of the font size) */
		baseline?: number
		/** Lower the text as subscript, same as `baseline: -40` */
		subscript?: boolean
		/** Raise the text as superscript, same as `baseline: 30` */
		superscript?: boolean
		/** Points between characters */
		charSpacing?: number
		/**
		 * Number of columns (1-16)
		 * @default 1
		 */
		columns?: number
		/** Space between columns (points) */
		columnSpacing?: number
		/** Background of the text box or shape */
		fill?: Color | ShapeFillProps
		/**
		 * What to do when text is longer than its box
		 * - `shrink`: use a smaller font. The size is estimated, and PowerPoint works out the exact one once the text is edited
		 * - `resize`: make the box taller, which PowerPoint does once the text is edited
		 * @default 'none'
		 */
		fit?: 'none' | 'shrink' | 'resize'
		/** Glow around the characters */
		glow?: TextGlowProps
		/** Applies to the text, or to the whole object when it has a `shape` */
		hyperlink?: HyperlinkProps
		/** Whether the object is a text box, as opposed to a shape containing text */
		isTextBox?: boolean
		/** Outline of the text box or shape */
		line?: ShapeLineProps
		/** Exact height of lines (points) */
		lineSpacing?: number
		/**
		 * Height of lines, as multiple of the normal height
		 * @example 1.5
		 */
		lineSpacingMultiple?: number
		/**
		 * Space between the edge of the box and its text (points)
		 * @default [3.6, 7.2, 3.6, 7.2]
		 */
		margin?: Margin
		/** Outline of the characters (points) */
		outline?: { color?: Color, size?: number }
		/** Points */
		paraSpaceAfter?: number
		/** Points */
		paraSpaceBefore?: number
		/** Name of a placeholder of the slide master */
		placeholder?: string
		/** Radius of the corners (inches), for `rect` and the shapes with rounded corners such as `roundRect` and `round2SameRect` */
		rectRadius?: number
		/** Whether the paragraphs are laid out right-to-left */
		rtlMode?: boolean
		/** Shadow of the text box or shape */
		shadow?: ShadowProps
		/**
		 * Put the text in a shape
		 * @default 'rect'
		 */
		shape?: ShapeName
		/**
		 * Fill of the characters, for gradient or pattern text (use `color` for a single color)
		 * @example { gradient: { stops: ['FF3399', '3366FF'] } }
		 */
		textFill?: ShapeFillProps
		/** @default 'horz' */
		vert?: 'eaVert' | 'horz' | 'mongolianVert' | 'vert' | 'vert270' | 'wordArtVert' | 'wordArtVertRtl'
		/**
		 * Whether to wrap lines
		 * @default true
		 */
		wrap?: boolean
	}
	export interface TextProps {
		/** The text. A line-break in it starts a new line */
		text?: string | number
		/** Style of this piece of text. What is left out follows the options of the text as a whole */
		options?: TextPropsOptions
	}

	// shapes =========================================================================================

	export interface ShapeProps extends PositionProps, ObjectNameProps, FlipRotateProps {
		/**
		 * Start and end angle of a `pie`, `arc`, `blockArc` or `chord` (degrees, clockwise from the right)
		 * @example [270, 0]
		 */
		angleRange?: [start: number, end: number]
		/**
		 * Thickness of a `blockArc`, from 0 (a line) to 1 (down to the center)
		 * @default 0.5
		 */
		arcThicknessRatio?: number
		/**
		 * Fill of the shape
		 * @default no fill
		 * @example 'FF3399'
		 * @example { color: 'FF3399', transparency: 50 }
		 */
		fill?: Color | ShapeFillProps
		/** Link to follow when the shape is clicked */
		hyperlink?: HyperlinkProps
		/**
		 * Outline of the shape, or the look of the line when the shape is a `line`. Its color is '333333' unless it has one
		 * @example { color: '2F6FED', width: 2, dashType: 'dash' }
		 */
		line?: ShapeLineProps
		/**
		 * Outline of a `custGeom` shape. Positions are relative to the shape: inches, or a percentage of its size
		 * @example [{ x: 0, y: 0 }, { x: 2, y: 1 }, { x: 0, y: 2 }, { close: true }]
		 * @example [{ x: '50%', y: 0 }, { x: '100%', y: '100%' }, { x: 0, y: '100%' }, { close: true }]
		 */
		points?: ShapePoint[]
		/**
		 * Outline of a `custGeom` shape as the path data of an SVG image (the `d` of a `<path>`), instead of `points`.
		 * All commands of SVG are supported. With a `viewBox`, the drawing is stretched over the shape. Without one, positions are inches from the top left corner of the shape
		 * @example 'M 12 2 L 22 21 H 2 Z'
		 */
		svgPath?: string
		/**
		 * Size of the drawing which `svgPath` is from: its width and height, or the four numbers of the `viewBox` of an SVG image
		 * @example [24, 24]
		 * @example [0, 0, 24, 24]
		 */
		viewBox?: [width: number, height: number] | [x: number, y: number, width: number, height: number]
		/** Radius of the corners (inches), for `rect` and the shapes with rounded corners such as `roundRect` and `round2SameRect` */
		rectRadius?: number
		/** Shadow of the shape */
		shadow?: ShadowProps
	}
	export type ShapePoint =
		| { x: Coord, y: Coord, moveTo?: boolean }
		| { x: Coord, y: Coord, curve: { type: 'arc', hR: Coord, wR: Coord, stAng: number, swAng: number } }
		| { x: Coord, y: Coord, curve: { type: 'cubic', x1: Coord, y1: Coord, x2: Coord, y2: Coord } }
		| { x: Coord, y: Coord, curve: { type: 'quadratic', x1: Coord, y1: Coord } }
		| { close: true }
	/** Position on the slide */
	export interface ConnectorPoint {
		/** Distance from the left side of the slide (inches or percentage) */
		x: Coord
		/** Distance from the top of the slide (inches or percentage) */
		y: Coord
	}
	/** Line between two objects, which stays attached when they are moved in PowerPoint */
	export interface ConnectorProps extends ObjectNameProps {
		/** `objectName` of an object on the same slide, or a position */
		from: string | ConnectorPoint
		/** `objectName` of an object on the same slide, or a position */
		to: string | ConnectorPoint
		/** @default 'straight' */
		type?: ConnectorType
		/**
		 * Side of the object where the line starts
		 * @default side which faces the other end
		 */
		fromSide?: ConnectorSide
		/**
		 * Side of the object where the line ends
		 * @default side which faces the other end
		 */
		toSide?: ConnectorSide
		/** @example { color: '2F6FED', width: 2, endArrowType: 'triangle' } */
		line?: ShapeLineProps
	}
	/** Several objects which are moved and resized as one */
	export interface GroupProps extends ObjectNameProps {
		/**
		 * Degrees, clockwise around the center of the group
		 * @default 0
		 */
		rotate?: number
	}

	// images and media ===============================================================================

	/**
	 * The size of an image is optional: PNG, JPEG, GIF, WebP, BMP and SVG files are measured.
	 * With only `w` or `h`, the other one follows from the proportions of the image
	 */
	export interface ImageProps extends PositionProps, DataOrPathProps, ObjectNameProps, FlipRotateProps {
		/** Link to follow when the image is clicked */
		hyperlink?: HyperlinkProps
		/** Outline of the image. Its color is '333333' unless it has one */
		line?: ShapeLineProps
		/** Name of a placeholder of the slide master. The image fills it, cropped to fit, unless there is a `sizing` */
		placeholder?: string
		/** Radius of the corners when `shape` is `roundRect` (inches) */
		rectRadius?: number
		/** Crop the image to a circle or ellipse, same as `shape: 'ellipse'` */
		rounding?: boolean
		/** Shadow of the image */
		shadow?: ShadowProps
		/**
		 * How the image fits its box
		 * - `contain`: show the whole image, centered in the box
		 * - `cover`: fill the whole box, and crop what does not fit
		 * - `crop`: show a part (`x`, `y`, `w` and `h`, in inches) of an image which is `w` by `h` inches as a whole
		 */
		sizing?: { type: 'contain' | 'cover' | 'crop' } & PositionProps
		/**
		 * Crop the image to a shape
		 * @example 'roundRect'
		 */
		shape?: Exclude<ShapeName, 'custGeom'>
		/** Percent, from 0 (opaque) to 100 (invisible) */
		transparency?: number
	}
	export type MediaType = 'audio' | 'online' | 'video'
	export interface MediaProps extends PositionProps, DataOrPathProps, ObjectNameProps {
		/**
		 * Use `online` to embed a video from YouTube and similar sites
		 * @default follows from the file (`video` for .mp4, `audio` for .mp3, etc.), or `online` when there is a `link`
		 */
		type?: MediaType
		/**
		 * Preview image: a data URL, or the path of an image
		 * @default play button on a gray background
		 * @example 'images/poster.jpg'
		 */
		cover?: string
		/**
		 * Extension of the file, when `path` or `data` does not tell
		 * @example 'mp4'
		 */
		extn?: string
		/**
		 * Embed link of an online video
		 * @example 'https://www.youtube.com/embed/VIDEO_ID'
		 */
		link?: string
	}

	// tables =========================================================================================

	/** One border for all sides, or top, right, bottom and left */
	export type TableBorder = BorderProps | [BorderProps | null, BorderProps | null, BorderProps | null, BorderProps | null]
	export interface TableCellProps extends TextBaseProps {
		/** Border of the cell */
		border?: TableBorder
		/** Number of columns this cell covers */
		colspan?: number
		/** Number of rows this cell covers */
		rowspan?: number
		/** Background of the cell */
		fill?: Color | ShapeFillProps
		/** Makes the text of the cell a link */
		hyperlink?: HyperlinkProps
		/**
		 * Space between the edge of the cell and its text: inches when every side is below 1, points otherwise
		 * @default [0.05, 0.1, 0.05, 0.1]
		 */
		margin?: Margin
		/** @default 'horz' */
		textDirection?: 'horz' | 'vert' | 'vert270' | 'wordArtVert'
	}
	export interface TableCell {
		/** Text of the cell, or pieces of text with their own style */
		text?: string | number | TextProps[]
		/** Options of this cell. What is left out follows the options of the table */
		options?: TableCellProps
	}
	export type TableRow = Array<TableCell | string | number>
	/** Continue tables which are too long for a slide on new slides. Rows are kept in one piece, unless they do not fit on a slide at all */
	export interface AutoPageProps {
		/** @default false */
		autoPage?: boolean
		/**
		 * Correct the estimated width of characters (-1 to 1). Higher values fit more characters on a line
		 * @default 0
		 */
		autoPageCharWeight?: number
		/**
		 * Correct the estimated height of lines (-1 to 1). Higher values make lines taller, so fewer fit on a slide
		 * @default 0
		 */
		autoPageLineWeight?: number
		/**
		 * Repeat the header rows on every slide. A header which is higher than half of the room which a slide has for the table is not repeated
		 * @default false
		 */
		autoPageRepeatHeader?: boolean
		/**
		 * Number of header rows
		 * @default 1
		 */
		autoPageHeaderRows?: number
		/**
		 * Vertical position of the table on new slides (inches)
		 * @default top margin of the slide
		 */
		autoPageSlideStartY?: number
		/**
		 * Space to keep free around the table (inches)
		 * @default margin of the slide master, or 0.5
		 */
		slideMargin?: Margin
	}
	/** Text options, `border`, `fill` and `margin` apply to every cell, unless the cell has its own */
	export interface TableProps extends PositionProps, TextBaseProps, ObjectNameProps, AutoPageProps {
		/**
		 * Border of every cell
		 * @default no borders
		 */
		border?: TableBorder
		/**
		 * Width of all columns, or of each one (inches)
		 * @default columns share the width of the table
		 */
		colW?: number | number[]
		/** Background of every cell */
		fill?: Color | ShapeFillProps
		/**
		 * Whether the first column has headings, which screen readers announce together with a cell
		 * @default false
		 */
		headerColumn?: boolean
		/**
		 * Whether the first row has headings, which screen readers announce together with a cell
		 * @default true for `autoPageRepeatHeader` and HTML tables with a `<thead>`
		 */
		headerRow?: boolean
		/**
		 * Space between the edge of every cell and its text: inches when every side is below 1, points otherwise
		 * @default [0.05, 0.1, 0.05, 0.1]
		 */
		margin?: Margin
		/** Name of a placeholder of the slide master */
		placeholder?: string
		/**
		 * Minimum height of all rows, or of each one (inches)
		 * @default rows share the height of the table, if any
		 */
		rowH?: number | number[]
		/**
		 * Whether the first column is on the right, for right-to-left languages
		 * @default false
		 */
		rtlMode?: boolean
		/**
		 * Direction of the text in every cell
		 * @default 'horz'
		 */
		textDirection?: TableCellProps['textDirection']
	}
	export interface TableToSlidesProps extends TableProps {
		/** Image to add to every slide */
		addImage?: ImageProps
		/** Shape to add to every slide */
		addShape?: { shapeName: ShapeName, options?: ShapeProps }
		/** Table to add to every slide */
		addTable?: { rows: TableRow[], options?: TableProps }
		/** Text to add to every slide */
		addText?: { text: string | TextProps[], options?: TextPropsOptions }
		/** Slide master of the new slides */
		masterSlideName?: string
	}

	// charts =========================================================================================

	/** Numbers of a chart, as an array or a typed array such as `Float64Array` */
	export type ChartValues = ReadonlyArray<number | null> | Float32Array | Float64Array | Int8Array | Int16Array | Int32Array | Uint8Array | Uint8ClampedArray | Uint16Array | Uint32Array
	export interface ChartSeries {
		/** Name in the legend */
		name?: string
		/**
		 * Categories. Use an array per level for nested ones, starting with the innermost level.
		 * Dates (`Date` objects, or text like '2026-01-31' together with a `catLabelFormatCode`) are spread along the axis by their value
		 * @example ['Jan', 'Feb', 'Mar']
		 * @example [['Jan', 'Feb', 'Jan', 'Feb'], ['2025', '', '2026', '']]
		 * @example [new Date(2026, 0, 31), new Date(2026, 1, 28)]
		 */
		labels?: Array<string | number | Date> | Array<Array<string | number>>
		/** Required. Use `null` for a gap. A chart can have 255 series, and a million values in all */
		values?: ChartValues
		/**
		 * Bubble sizes
		 * @default all bubbles have the same size
		 */
		sizes?: ChartValues
		/** Color of this series, instead of the one from `chartColors` */
		color?: Color
		/**
		 * Colors of the individual values. Use `null` for the color of the series
		 * @example [null, null, 'E5484D']
		 */
		pointColors?: Array<Color | null>
		/**
		 * Texts to use as data labels, instead of the values. Use `null` for the normal label, and an empty text for none
		 * @example [null, null, 'Launch']
		 */
		dataLabels?: Array<string | null>
		/** Trendline of an area, bar, line, scatter or bubble series (not available for stacked charts) */
		trendline?: TrendlineProps['type'] | TrendlineProps
	}
	export interface TrendlineProps {
		/** @default 'linear' */
		type?: 'exponential' | 'linear' | 'logarithmic' | 'movingAverage' | 'polynomial' | 'power'
		/** Name in the legend */
		name?: string
		/** @default color of the series */
		color?: Color
		/**
		 * Points
		 * @default 1.5
		 */
		width?: number
		/** @default 'sysDot' */
		dashType?: DashType
		/**
		 * Order of a polynomial (2-6)
		 * @default 2
		 */
		order?: number
		/**
		 * Number of values used for a moving average
		 * @default 2
		 */
		period?: number
		/** Number of categories to continue the line for */
		forward?: number
		/** Number of categories to start the line earlier */
		backward?: number
		/** Show the equation of the trendline in the chart */
		showEquation?: boolean
		/** Show the R-squared value of the trendline in the chart */
		showRSquared?: boolean
	}
	/** One of the charts of a combo chart */
	export interface ComboChart {
		/** Type of this part. Areas, bars and lines can be combined */
		type: 'area' | 'bar' | 'line'
		/** Series of this part (at least one) */
		data: ChartSeries[]
		/**
		 * Options of this part only. With `secondaryValAxis`, the axis options given here are the ones of the secondary axis
		 * @example { secondaryValAxis: true, valAxisTitle: 'Growth', valAxisLabelFormatCode: '0%' }
		 */
		options?: ChartOptions
	}
	export type ChartLineCap = 'flat' | 'round' | 'square'
	export type ChartTickMark = 'none' | 'inside' | 'outside' | 'cross'
	export type ChartAxisLabelPos = 'none' | 'low' | 'high' | 'nextTo'
	export type ChartTimeUnit = 'days' | 'months' | 'years'
	export interface ChartGridLine {
		/**
		 * Color of the lines
		 * @default '888888'
		 */
		color?: Color
		/** Points */
		size?: number
		/**
		 * Dashes of the lines. Use `none` for no lines
		 * @default 'solid'
		 */
		style?: 'solid' | 'dash' | 'dot' | 'none'
		/**
		 * Shape of the ends of the lines
		 * @default 'flat'
		 */
		cap?: ChartLineCap
	}
	export interface ChartAreaProps {
		/**
		 * Border of the area. Its color is '363636' unless it has one
		 * @default no border
		 */
		border?: BorderProps
		/**
		 * Fill of the area
		 * @default no fill
		 */
		fill?: ShapeFillProps
	}
	export interface ChartCatAxisProps {
		/** @default true when there is a `catAxisTitle` */
		showCatAxisTitle?: boolean
		/** Title of the category axis */
		catAxisTitle?: string
		/** Color of the title of the category axis */
		catAxisTitleColor?: Color
		/** Font of the title of the category axis */
		catAxisTitleFontFace?: string
		/**
		 * Font size of the title of the category axis (points)
		 * @default 12
		 */
		catAxisTitleFontSize?: number
		/** Rotation of the title of the category axis (degrees): 0 is horizontal */
		catAxisTitleRotate?: number
		/**
		 * Hide the category axis
		 * @default false, or true for the secondary category axis of a combo chart unless `catAxes` has options for it
		 */
		catAxisHidden?: boolean
		/** Color of the labels of the category axis */
		catAxisLabelColor?: Color
		/** Bold labels on the category axis */
		catAxisLabelFontBold?: boolean
		/** Font of the labels of the category axis */
		catAxisLabelFontFace?: string
		/** Italic labels on the category axis */
		catAxisLabelFontItalic?: boolean
		/**
		 * Font size of the labels of the category axis (points)
		 * @default 12
		 */
		catAxisLabelFontSize?: number
		/** Show one label per this number of categories. For text categories: a date axis and the X axis of scatter and bubble charts use `catAxisMajorUnit` */
		catAxisLabelFrequency?: number
		/**
		 * Where the labels of the category axis are: next to the axis (`nextTo`), at the lowest (`low`) or highest (`high`) value of the value axis, or hidden (`none`)
		 * @default 'low', or 'nextTo' with `barDir: 'bar'`
		 */
		catAxisLabelPos?: ChartAxisLabelPos
		/** Degrees */
		catAxisLabelRotate?: number
		/**
		 * Color of the line of the category axis
		 * @default '888888'
		 */
		catAxisLineColor?: Color
		/** @default true */
		catAxisLineShow?: boolean
		/** Points */
		catAxisLineSize?: number
		/**
		 * Dashes of the line of the category axis
		 * @default 'solid'
		 */
		catAxisLineStyle?: 'solid' | 'dash' | 'dot'
		/**
		 * Where the tick marks of the category axis are: `outside` or `inside` the plot area, on both sides (`cross`), or `none`
		 * @default 'outside', or 'none' for scatter charts
		 */
		catAxisMajorTickMark?: ChartTickMark
		/**
		 * Where the minor tick marks of the category axis are, which come between the others
		 * @default 'none'
		 */
		catAxisMinorTickMark?: ChartTickMark
		/** Show nested `labels` as levels */
		catAxisMultiLevelLabels?: boolean
		/** Use `maxMin` to reverse the order */
		catAxisOrientation?: 'minMax' | 'maxMin'
		/**
		 * Whether categories are between the tick marks, or on them (which makes lines start at the edge)
		 * @default 'between', or 'onTick' for areas
		 */
		catAxisPosition?: 'between' | 'onTick'
		/** Where the value axis crosses this one */
		catAxisCrossesAt?: number | 'autoZero' | 'min' | 'max'
		/** @default none, except for scatter charts */
		catGridLine?: ChartGridLine
		/** Lines between the ones of `catGridLine` */
		catMinorGridLine?: ChartGridLine
		/**
		 * Number format for dates or numbers as categories (which makes this a date axis), or for the X axis of scatter and bubble charts
		 * @default 'yyyy-mm-dd' for dates
		 * @example 'mmm yyyy'
		 */
		catLabelFormatCode?: string
		// Date axis, or the X axis of scatter and bubble charts
		/** Smallest unit of time on a date axis */
		catAxisBaseTimeUnit?: ChartTimeUnit
		/** Unit of `catAxisMajorUnit` on a date axis */
		catAxisMajorTimeUnit?: ChartTimeUnit
		/** Unit of `catAxisMinorUnit` on a date axis */
		catAxisMinorTimeUnit?: ChartTimeUnit
		/** Distance between the labels of the axis */
		catAxisMajorUnit?: number
		/** Distance between minor tick marks and the lines of `catMinorGridLine` */
		catAxisMinorUnit?: number
		/** Largest value of the axis. For dates, this is the number of days since 1899-12-30 */
		catAxisMaxVal?: number
		/** Smallest value of the axis, which should be less than `catAxisMaxVal`. For dates, this is the number of days since 1899-12-30 */
		catAxisMinVal?: number
	}
	export interface ChartValAxisProps {
		/** @default true when there is a `valAxisTitle` */
		showValAxisTitle?: boolean
		/** Title of the value axis */
		valAxisTitle?: string
		/** Color of the title of the value axis */
		valAxisTitleColor?: Color
		/** Font of the title of the value axis */
		valAxisTitleFontFace?: string
		/**
		 * Font size of the title of the value axis (points)
		 * @default 12
		 */
		valAxisTitleFontSize?: number
		/** Rotation of the title of the value axis (degrees): 0 is horizontal */
		valAxisTitleRotate?: number
		/** Hide the value axis */
		valAxisHidden?: boolean
		/** Color of the labels of the value axis */
		valAxisLabelColor?: Color
		/** Bold labels on the value axis */
		valAxisLabelFontBold?: boolean
		/** Font of the labels of the value axis */
		valAxisLabelFontFace?: string
		/** Italic labels on the value axis */
		valAxisLabelFontItalic?: boolean
		/**
		 * Font size of the labels of the value axis (points)
		 * @default 12
		 */
		valAxisLabelFontSize?: number
		/**
		 * @default 'General', or '0%' for `barGrouping: 'percentStacked'`
		 * @example '$#,##0'
		 */
		valAxisLabelFormatCode?: string
		/**
		 * Where the labels of the value axis are: next to the axis (`nextTo`), at the start (`low`) or end (`high`) of the category axis, or hidden (`none`)
		 * @default 'nextTo', or 'low' with `barDir: 'bar'`
		 */
		valAxisLabelPos?: ChartAxisLabelPos
		/** Degrees */
		valAxisLabelRotate?: number
		/**
		 * Color of the line of the value axis
		 * @default '888888'
		 */
		valAxisLineColor?: Color
		/** @default true */
		valAxisLineShow?: boolean
		/** Points */
		valAxisLineSize?: number
		/**
		 * Dashes of the line of the value axis
		 * @default 'solid'
		 */
		valAxisLineStyle?: 'solid' | 'dash' | 'dot'
		/** Base of a logarithmic scale (2-1000) */
		valAxisLogScaleBase?: number
		/**
		 * Where the tick marks of the value axis are: `outside` or `inside` the plot area, on both sides (`cross`), or `none`
		 * @default 'outside', or 'none' for scatter charts
		 */
		valAxisMajorTickMark?: ChartTickMark
		/**
		 * Where the minor tick marks of the value axis are, which come between the others
		 * @default 'none'
		 */
		valAxisMinorTickMark?: ChartTickMark
		/** Distance between the labels of the axis */
		valAxisMajorUnit?: number
		/** Distance between minor tick marks and the lines of `valMinorGridLine` */
		valAxisMinorUnit?: number
		/** Largest value of the value axis */
		valAxisMaxVal?: number
		/** Smallest value of the value axis, which should be less than `valAxisMaxVal` */
		valAxisMinVal?: number
		/** Use `maxMin` to reverse the order */
		valAxisOrientation?: 'minMax' | 'maxMin'
		/** Where the category axis crosses this one */
		valAxisCrossesAt?: number | 'autoZero' | 'min' | 'max'
		/** Show the labels of the value axis in this unit: `millions` shows 5,000,000 as 5 */
		valAxisDisplayUnit?: 'billions' | 'hundredMillions' | 'hundreds' | 'hundredThousands' | 'millions' | 'tenMillions' | 'tenThousands' | 'thousands' | 'trillions'
		/** Show the name of the `valAxisDisplayUnit` next to the value axis */
		valAxisDisplayUnitLabel?: boolean
		/** Use `{ style: 'none' }` for no lines */
		valGridLine?: ChartGridLine
		/** Lines between the ones of `valGridLine` */
		valMinorGridLine?: ChartGridLine
	}
	/** Depth axis of 3D bar charts */
	export interface ChartSerAxisProps {
		/** @default true when there is a `serAxisTitle` */
		showSerAxisTitle?: boolean
		/** Title of the depth axis */
		serAxisTitle?: string
		/** Color of the title of the depth axis */
		serAxisTitleColor?: Color
		/** Font of the title of the depth axis */
		serAxisTitleFontFace?: string
		/**
		 * Font size of the title of the depth axis (points)
		 * @default 12
		 */
		serAxisTitleFontSize?: number
		/** Rotation of the title of the depth axis (degrees): 0 is horizontal */
		serAxisTitleRotate?: number
		/** Hide the depth axis */
		serAxisHidden?: boolean
		/** Color of the labels of the depth axis */
		serAxisLabelColor?: Color
		/** Bold labels on the depth axis */
		serAxisLabelFontBold?: boolean
		/** Font of the labels of the depth axis */
		serAxisLabelFontFace?: string
		/** Italic labels on the depth axis */
		serAxisLabelFontItalic?: boolean
		/**
		 * Font size of the labels of the depth axis (points)
		 * @default 12
		 */
		serAxisLabelFontSize?: number
		/** Show one label per this number of series */
		serAxisLabelFrequency?: number
		/**
		 * Where the labels of the depth axis are: next to the axis (`nextTo`), at the lowest (`low`) or highest (`high`) value of the value axis, or hidden (`none`)
		 * @default 'low', or 'nextTo' with `barDir: 'bar'`
		 */
		serAxisLabelPos?: ChartAxisLabelPos
		/**
		 * Color of the line of the depth axis
		 * @default '888888'
		 */
		serAxisLineColor?: Color
		/** @default true */
		serAxisLineShow?: boolean
		/** Use `maxMin` to reverse the order of the series */
		serAxisOrientation?: 'minMax' | 'maxMin'
		/**
		 * Grid lines of the depth axis
		 * @default none
		 */
		serGridLine?: ChartGridLine
		/**
		 * Number format of the labels of the depth axis
		 * @default 'General'
		 */
		serLabelFormatCode?: string
	}
	export interface ChartOptions extends PositionProps, ObjectNameProps, ChartCatAxisProps, ChartValAxisProps, ChartSerAxisProps {
		/** Colors of the series. Charts with a single bar series, pies and doughnuts use one per value */
		chartColors?: Color[]
		/**
		 * Opacity of the colors (percent)
		 * @default 100
		 */
		chartColorsOpacity?: number
		/**
		 * Colors of negative values in charts with a single bar series
		 * @example ['E5484D']
		 */
		invertedColors?: Color[]
		/** Fill and border around everything, including title and legend */
		chartArea?: ChartAreaProps & {
			/**
			 * Round the corners of the chart area, when it has a fill or border
			 * @default true
			 */
			roundedCorners?: boolean
		}
		/** Fill and border of the area within the axes */
		plotArea?: ChartAreaProps
		/** Position of the plot area: fractions (0-1) of the chart, or automatic when left out */
		layout?: { x?: number, y?: number, w?: number, h?: number }
		/** Border of bars, areas, bubbles and slices */
		dataBorder?: BorderProps
		/**
		 * How `null` values are shown: as a gap, by connecting the values around them (`span`), or as zero
		 * @default 'gap'
		 */
		displayBlanksAs?: 'gap' | 'span' | 'zero'
		/** @default `pptx.lang` */
		lang?: string
		/** Name of a placeholder of the slide master */
		placeholder?: string
		/** Shadow of the bars, lines, areas, bubbles and slices */
		shadow?: ShadowProps

		// Title
		/** @default true when there is a `title` */
		showTitle?: boolean
		/** Title of the chart. A line-break in it starts a new line */
		title?: string
		/** Alignment of the text of the title */
		titleAlign?: 'left' | 'center' | 'right'
		/** Bold title */
		titleBold?: boolean
		/** Color of the title */
		titleColor?: Color
		/** Font of the title */
		titleFontFace?: string
		/**
		 * Font size of the title (points)
		 * @default 18
		 */
		titleFontSize?: number
		/** Distance from the top left corner of the chart (inches) */
		titlePos?: { x: number, y: number }
		/** Degrees */
		titleRotate?: number

		// Legend
		/** @default true when there is a `legendPos` */
		showLegend?: boolean
		/** Color of the text of the legend */
		legendColor?: Color
		/** Font of the legend */
		legendFontFace?: string
		/**
		 * Font size of the legend (points)
		 * @default 12
		 */
		legendFontSize?: number
		/** @default 'r' */
		legendPos?: 'b' | 'l' | 'r' | 't' | 'tr'

		// Data labels
		/** Show the values as data labels */
		showValue?: boolean
		/** Category name (pie and doughnut), or the `labels` of each point (scatter) */
		showLabel?: boolean
		/** Show the name of the series in the data labels */
		showSerName?: boolean
		/** Pie and doughnut */
		showPercent?: boolean
		/** Pie and doughnut */
		showLeaderLines?: boolean
		/** Give labels the color of their series as background */
		dataLabelBkgrdColors?: boolean
		/** Color of the text of the data labels */
		dataLabelColor?: Color
		/** Bold data labels */
		dataLabelFontBold?: boolean
		/** Font of the data labels */
		dataLabelFontFace?: string
		/** Italic data labels */
		dataLabelFontItalic?: boolean
		/**
		 * Font size of the data labels (points)
		 * @default 12
		 */
		dataLabelFontSize?: number
		/**
		 * @default '#,##0' for whole numbers, 'General' otherwise
		 * @example '0.0%'
		 * @example '$#,##0'
		 */
		dataLabelFormatCode?: string
		/** Content of scatter labels: the `labels`, the `labels` followed by X and Y, or only X and Y */
		dataLabelFormatScatter?: 'custom' | 'customXY' | 'XY'
		/**
		 * Positions not supported by the chart type are ignored
		 * - bar: `ctr`, `inBase`, `inEnd`, and `outEnd` unless stacked
		 * - line, scatter, bubble: `b`, `ctr`, `l`, `r`, `t`
		 * - pie: `bestFit`, `ctr`, `inEnd`, `outEnd`
		 */
		dataLabelPosition?: 'b' | 'bestFit' | 'ctr' | 'inBase' | 'inEnd' | 'l' | 'outEnd' | 'r' | 't'

		// Data table
		/** Show the values in a table below the chart (area, bar and line charts) */
		showDataTable?: boolean
		/**
		 * Font size of the data table (points)
		 * @default 12
		 */
		dataTableFontSize?: number
		/**
		 * Number format of the values in the data table
		 * @default 'General'
		 * @example '#,##0'
		 */
		dataTableFormatCode?: string
		/**
		 * Show lines between the rows of the data table
		 * @default true
		 */
		showDataTableHorzBorder?: boolean
		/**
		 * Show the color of each series next to its name in the data table
		 * @default true
		 */
		showDataTableKeys?: boolean
		/**
		 * Show a line around the data table
		 * @default true
		 */
		showDataTableOutline?: boolean
		/**
		 * Show lines between the columns of the data table
		 * @default true
		 */
		showDataTableVertBorder?: boolean

		// Bars (and areas and lines, for grouping)
		/** Vertical (`col`) or horizontal (`bar`) bars */
		barDir?: 'col' | 'bar'
		/**
		 * How the series are combined
		 * - `clustered`: next to each other (bars)
		 * - `standard`: not combined (areas, lines and 3D bars)
		 * - `stacked`: on top of each other
		 * - `percentStacked`: on top of each other, as parts of the total
		 * @default 'clustered' for bars, 'standard' for areas, lines and 3D bars
		 */
		barGrouping?: 'clustered' | 'stacked' | 'percentStacked' | 'standard'
		/** Space between categories (0-500) */
		barGapWidthPct?: number
		/** Overlap of bars in a category (-100 to 100) */
		barOverlapPct?: number
		/** Depth between 3D bars (0-500) */
		barGapDepthPct?: number
		/**
		 * Shape of 3D bars
		 * @default 'box'
		 */
		bar3DShape?: 'box' | 'cone' | 'coneToMax' | 'cylinder' | 'pyramid' | 'pyramidToMax'

		// Lines (line, radar and scatter)
		/**
		 * Points. Use 0 to only show symbols
		 * @default 2, or 0 for scatter charts with symbols and without `lineSmooth` or `lineDash` (which gives separate points)
		 */
		lineSize?: number
		/**
		 * Shape of the ends of the lines
		 * @default 'flat'
		 */
		lineCap?: ChartLineCap
		/**
		 * Use a list to give every series its own
		 * @example ['solid', 'dash']
		 */
		lineDash?: DashType | DashType[]
		/** Draw smooth curves through the values instead of straight lines (line and scatter charts) */
		lineSmooth?: boolean
		/** @default 'circle' */
		lineDataSymbol?: 'circle' | 'dash' | 'diamond' | 'dot' | 'none' | 'plus' | 'square' | 'star' | 'triangle' | 'x'
		/** Points (2-72) */
		lineDataSymbolSize?: number
		/**
		 * Color of the outline of the symbols
		 * @default color of the series
		 */
		lineDataSymbolLineColor?: Color
		/**
		 * Width of the outline of the symbols (points)
		 * @default 0.75
		 */
		lineDataSymbolLineSize?: number
		/**
		 * Lines, lines with a symbol at every value, or filled areas
		 * @default 'standard'
		 */
		radarStyle?: 'standard' | 'marker' | 'filled'

		// Pie and doughnut
		/** Degrees (0-360) */
		firstSliceAng?: number
		/**
		 * Size of the hole of a doughnut (percent, 1-90)
		 * @default 50
		 */
		holeSize?: number

		// 3D view (bar3D)
		/** Field of view (0-240) */
		v3DPerspective?: number
		/**
		 * Draw the axes at right angles, instead of in perspective
		 * @default false
		 */
		v3DRAngAx?: boolean
		/** Degrees (-90 to 90) */
		v3DRotX?: number
		/** Degrees (0-360) */
		v3DRotY?: number

		// Combo charts
		/** Options of the primary and the secondary category axis */
		catAxes?: ChartCatAxisProps[]
		/**
		 * Options of the primary and the secondary value axis
		 * @example [{ valAxisTitle: 'Revenue' }, { valAxisTitle: 'Growth', valAxisLabelFormatCode: '0%' }]
		 */
		valAxes?: ChartValAxisProps[]
		/** Use the secondary category axis for this part of the chart */
		secondaryCatAxis?: boolean
		/** Use the secondary value axis for this part of the chart */
		secondaryValAxis?: boolean
	}

	// presentation ===================================================================================

	export interface ThemeProps {
		/**
		 * Font of titles
		 * @default 'Calibri Light'
		 */
		headFontFace?: string
		/**
		 * Font of everything else
		 * @default 'Calibri'
		 */
		bodyFontFace?: string
		/** Name shown in PowerPoint */
		name?: string
		/**
		 * Hex values of the theme colors. Objects using `pptx.SchemeColor` follow these
		 * @example { accent1: '2F6FED', accent2: '12A594' }
		 */
		colors?: {
			/** Default text (`SchemeColor.text1`) */
			dark1?: HexColor
			/** Default background (`SchemeColor.background1`) */
			light1?: HexColor
			/** `SchemeColor.text2` */
			dark2?: HexColor
			/** `SchemeColor.background2` */
			light2?: HexColor
			/** `SchemeColor.accent1` */
			accent1?: HexColor
			/** `SchemeColor.accent2` */
			accent2?: HexColor
			/** `SchemeColor.accent3` */
			accent3?: HexColor
			/** `SchemeColor.accent4` */
			accent4?: HexColor
			/** `SchemeColor.accent5` */
			accent5?: HexColor
			/** `SchemeColor.accent6` */
			accent6?: HexColor
			/** Color of links (`'hlink'`) */
			hyperlink?: HexColor
			/** Color of links which have been followed (`'folHlink'`) */
			followedHyperlink?: HexColor
		}
	}
	export interface LayoutProps {
		/** Name to use as `pptx.layout` */
		name: string
		/** Inches */
		width: number
		/** Inches */
		height: number
	}
	export interface AddSlideProps {
		/** Title of a slide master */
		masterName?: string
		/** Title of a section */
		sectionTitle?: string
		/** Title of the slide, see `slide.title` */
		title?: string
	}
	export interface SectionProps {
		/** Name of the section, to use as `sectionTitle` when adding slides */
		title: string
		/** Position among the sections (0 is the first) */
		order?: number
	}
	export interface SlideNumberProps extends PositionProps, TextBaseProps {
		/** Points */
		margin?: Margin
	}
	/** A color, gradient, pattern or image */
	export interface BackgroundProps extends DataOrPathProps, ShapeFillProps {
		/**
		 * How an image fits a slide of other proportions: fill the slide and crop what does not fit, or stretch the image
		 * @default 'cover'
		 */
		sizing?: 'cover' | 'stretch'
	}
	export interface PlaceholderProps extends Omit<TextPropsOptions, 'placeholder'> {
		/** Name to use as `placeholder` when adding content */
		name: string
		/** What the placeholder is for, see `pptx.PlaceholderType`. The one of type `title` shows `slide.title` */
		type: PlaceholderTypeName
	}
	export type SlideMasterObject =
		| { chart: { type: ChartName, data: ChartSeries[], options?: ChartOptions } }
		| { image: ImageProps }
		| { line: ShapeProps }
		| { rect: ShapeProps }
		| { shape: { type: ShapeName, options?: ShapeProps } }
		| { text: { text?: string | number | TextProps[], options?: TextPropsOptions } }
		| {
			placeholder: {
				/** Name, type, position and text style of the placeholder */
				options: PlaceholderProps
				/** Prompt shown until the placeholder has content */
				text?: string
			}
		}
	export interface SlideMasterProps {
		/** Name to use as `masterName` when adding slides */
		title: string
		/** Background of the slides which use this master, unless they have their own */
		background?: BackgroundProps
		/** Space which auto-paged tables keep free (inches) */
		margin?: Margin
		/** What every slide of this master shows, and its placeholders */
		objects?: SlideMasterObject[]
		/** Position and style of the slide number on the slides of this master */
		slideNumber?: SlideNumberProps
	}
	export interface TransitionProps {
		/** Name of the effect */
		type:
		| 'blinds' | 'checker' | 'circle' | 'comb' | 'cover' | 'cut' | 'diamond' | 'dissolve' | 'fade' | 'morph' | 'newsflash' | 'plus' | 'pull' | 'push' | 'random'
		| 'randomBar' | 'split' | 'strips' | 'wedge' | 'wheel' | 'wipe' | 'zoom'
		/**
		 * Depends on the type
		 * - `push`, `wipe`: `left`, `right`, `up`, `down`
		 * - `cover`, `pull`: also the corners, such as `leftUp`
		 * - `strips`: only the corners
		 * - `blinds`, `checker`, `comb`, `randomBar`: `horizontal`, `vertical`
		 * - `split`, `zoom`: `in`, `out`
		 */
		direction?: 'left' | 'right' | 'up' | 'down' | 'leftUp' | 'rightUp' | 'leftDown' | 'rightDown' | 'horizontal' | 'vertical' | 'in' | 'out'
		/** @default 'medium' */
		speed?: 'slow' | 'medium' | 'fast'
		/** Duration of the effect (seconds). Older versions of PowerPoint use `speed` instead */
		duration?: number
		/**
		 * What `morph` moves from the previous slide to this one. Objects belong together when they have the same `objectName`, starting with `!!`
		 * @default 'object'
		 */
		morphBy?: 'object' | 'word' | 'character'
		/**
		 * Whether a click goes to the next slide
		 * @default true
		 */
		advanceOnClick?: boolean
		/** Go to the next slide after this number of seconds */
		advanceAfter?: number
	}

	/** Something people using a screen reader, or having low vision, could have trouble with */
	export interface AccessibilityIssue {
		/** Same levels as the Accessibility Checker of PowerPoint */
		severity: 'error' | 'warning' | 'tip'
		/**
		 * - `alt-text`: an object has no description, or the name of a file as description
		 * - `contrast`: text has too little contrast with its background (less than 4.5:1, or 3:1 for large text)
		 * - `master-content`: a slide master shows text or other content, which screen readers skip
		 * - `section-name`: a section has a name which says nothing or is used twice, or some slides are not in a section
		 * - `slide-title`: a slide has no title, or the same title as an earlier slide
		 * - `table-header`: a table has no `headerRow`
		 * - `table-structure`: a table has merged cells
		 */
		rule: 'alt-text' | 'contrast' | 'master-content' | 'section-name' | 'slide-title' | 'table-header' | 'table-structure'
		/** What is wrong, and how to fix it */
		message: string
		/** Number of the slide (1 is the first) */
		slide?: number
		/** `objectName` of the object */
		object?: string
		/** Title of the slide master the object is part of. These issues have no `slide`, as they apply to every slide of the master */
		master?: string
	}

	/** An object which is probably not where it was meant to be */
	export interface LayoutIssue {
		/** Problems are a `warning`, and things worth a look are a `tip` */
		severity: 'warning' | 'tip'
		/**
		 * - `off-slide`: part of the object is outside of the slide
		 * - `text-overflow`: the text is probably too long for its box
		 * - `overlap`: two objects are partly on top of each other
		 * - `small-text`: text with a `fontSize` below 10 points, which is hard to read when presented
		 * Also for a straight line which goes through content, and a line which ends outside of the slide (use `decorative` for one which should)
		 */
		rule: 'off-slide' | 'overlap' | 'small-text' | 'text-overflow'
		/** What is wrong, and how to fix it */
		message: string
		/** Number of the slide (1 is the first) */
		slide?: number
		/** `objectName` of the object */
		object?: string
		/** Title of the slide master the object is part of. These issues have no `slide`, as they apply to every slide of the master */
		master?: string
	}

	export interface WriteBaseProps {
		/**
		 * Whether to compress the file. Without compression, exporting is faster but files are several times larger
		 * @default true
		 */
		compression?: boolean
	}
	export interface WriteProps<T extends OutputTypeName = OutputTypeName> extends WriteBaseProps {
		/** @default 'blob' */
		outputType?: T
	}
	export interface WriteFileProps extends WriteBaseProps {
		/** @default 'Presentation.pptx' */
		fileName?: string
	}
	/** What `write()` returns for each `outputType` */
	export interface OutputByType {
		/** The bytes of the file as `ArrayBuffer` */
		arraybuffer: ArrayBuffer
		/** The file as base64 text */
		base64: string
		/** The file as text with one character per byte */
		binarystring: string
		/** The file as `Blob`, which is what `write()` returns without an `outputType` */
		blob: Blob
		/** The file as `Buffer` (Node.js) */
		nodebuffer: typeof globalThis extends { Buffer: { prototype: infer NodeBuffer } } ? NodeBuffer : Uint8Array
		/** The bytes of the file as `Uint8Array` */
		uint8array: Uint8Array
	}

	export interface Slide {

		/**
		 * @example { color: 'F4F6FB' }
		 * @example { gradient: { angle: 45, stops: ['14213D', '2F6FED'] } }
		 * @example { path: 'images/background.jpg' }
		 */
		background?: BackgroundProps
		/**
		 * Color of the text of this slide, for text and tables which have no color of their own
		 * @default the one of the slide master, or else the text color of the theme
		 */
		color?: Color
		/** Whether to skip this slide in a slide show */
		hidden?: boolean
		/** Position and style of the slide number */
		slideNumber?: SlideNumberProps
		/**
		 * Title of the slide. Screen readers, the outline view and links to slides use it.
		 * This fills the title placeholder of the slide master. Without one, the title is part of the slide but not visible
		 */
		title?: string
		/**
		 * Effect used when this slide appears
		 * @example { type: 'push', direction: 'left', speed: 'fast' }
		 */
		transition?: TransitionProps
		/** Slides created by the last table added with `autoPage` */
		readonly newAutoPagedSlides: readonly Slide[]

		/** Add a chart. Scatter and bubble charts use their first series as X values */
		addChart(type: ChartName, data: ChartSeries[], options?: ChartOptions): this
		/** Add a combo chart, such as bars and a line */
		addChart(charts: ComboChart[], options?: ChartOptions): this
		/**
		 * Connect two objects with a line
		 * @example slide.addConnector({ from: 'Plan', to: 'Build', type: 'elbow', line: { color: '2F6FED', endArrowType: 'triangle' } })
		 */
		addConnector(options: ConnectorProps): this
		/**
		 * Group objects, so they are moved and resized as one
		 * @param build - adds the objects. Tables and placeholders cannot be part of a group
		 * @example slide.addGroup(group => group.addShape('rect', { … }).addText('Label', { … }), { objectName: 'Card' })
		 */
		addGroup(build: (slide: this) => void, options?: GroupProps): this
		/** Add an image */
		addImage(options: ImageProps): this
		/**
		 * Add audio or video
		 * @example slide.addMedia({ path: 'media/demo.mp4', x: 1, y: 1, w: 6, h: 3.375 })
		 */
		addMedia(options: MediaProps): this
		/** Add speaker notes */
		addNotes(notes: string): this
		/** Add a shape */
		addShape(shapeName: ShapeName, options?: ShapeProps): this
		/** Add a table */
		addTable(rows: TableRow[], options?: TableProps): this
		/**
		 * Add text: a string, or pieces with their own style
		 * @example slide.addText('Hello', { x: 1, y: 1, w: 8, h: 1, fontSize: 32, bold: true })
		 * @example slide.addText([{ text: 'Bold', options: { bold: true } }, { text: ' and normal' }], { x: 1, y: 2, w: 8, h: 1 })
		 */
		addText(text: string | number | TextProps | TextProps[], options?: TextPropsOptions): this
	}
}
