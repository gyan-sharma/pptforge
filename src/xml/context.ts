import type { HyperlinkProps, MediaSource, Relation, SlideBase, SlideObject } from '../types'
import type { MediaStore } from '../media'
import { describe, oneOf, warn } from '../utils/misc'
import { el } from '../utils/xml'

/** Position and size (EMU) */
export interface Box { x: number, y: number, w: number, h: number }
export interface Point { x: number, y: number }
/** How the frame of an object is turned (degrees, clockwise) and mirrored within the box which people see */
export interface Frame { rotate: number, flipH: boolean, flipV: boolean }

/** @param degrees - clockwise, around 0, 0 */
export function rotatePoint ({ x, y }: Point, degrees: number): Point {
	const angle = (degrees * Math.PI) / 180
	return { x: x * Math.cos(angle) - y * Math.sin(angle), y: x * Math.sin(angle) + y * Math.cos(angle) }
}

/** Settings of the presentation which its slides need */
export interface ExportSettings {
	/** Language of text which has none of its own. EX: `en-US` */
	lang: string
	/** Kinds of links which are allowed. EX: `https` */
	linkSchemes: readonly string[]
}

/** Everything needed to create the XML of one slide (or slide layout) */
export interface XmlContext extends ExportSettings {
	slide: SlideBase
	/** Relationships of the slide, including the ones added while creating its XML */
	rels: Relation[]
	media: MediaStore
	nextShapeId: () => number
	/** Objects by name, so connectors can find them */
	placed: Map<string, { id: number, box: Box, obj: SlideObject, rotate: number, frame?: Frame }>
	/** Names used by more than one object */
	duplicates: Set<string>
	/** Relationship ids of the links of the slide, by where they go */
	links: Map<string, number>
}

const flatten = (objects: SlideObject[]): SlideObject[] => objects.flatMap(obj => (obj.type === 'group' ? flatten(obj.children) : [obj]))

export function createContext (slide: SlideBase, media: MediaStore, settings: ExportSettings): XmlContext {
	// PowerPoint wants the id of media to match its relationships, so other objects have to skip those
	const reserved = new Set(flatten(slide._objects).map(obj => (obj.type === 'media' ? mediaShapeId(obj.linkRelId) : 0)))
	let lastId = 1
	const nextShapeId = (): number => {
		do lastId++
		while (reserved.has(lastId))
		return lastId
	}
	return { ...settings, slide, rels: [...slide._rels], media, nextShapeId, placed: new Map(), duplicates: new Set(), links: new Map() }
}

/** Link an image to the slide, unless it already is. @returns relationship id */
export function addImageRelation (ctx: XmlContext, media: MediaSource): number {
	const existing = ctx.rels.findIndex(rel => rel.type === 'image' && rel.media.source === media.source)
	return existing >= 0 ? existing + 1 : ctx.rels.push({ type: 'image', media })
}

/** Link the original of an SVG image, of which another relationship has the fallback. @returns relationship id */
export function addSvgRelation (ctx: XmlContext, fallbackRelId: number): number {
	const existing = ctx.rels.findIndex(rel => rel.type === 'svg' && rel.fallbackRelId === fallbackRelId)
	return existing >= 0 ? existing + 1 : ctx.rels.push({ type: 'svg', fallbackRelId })
}

// Links ============================================================================================

const JUMPS = { next: 'nextslide', previous: 'previousslide', first: 'firstslide', last: 'lastslide', end: 'endshow' } as const

export const mediaShapeId = (linkRelId: number): number => linkRelId + 2

/**
 * Check where a link goes. Presentations are often made from content written by others,
 * so links which run a script or open a local file are only created when the presentation says so (`pptx.linkSchemes`)
 * @returns the address to use, or `undefined` when the link is not allowed
 */
export function toLinkTarget (ctx: Pick<XmlContext, 'linkSchemes'>, value: unknown): string | undefined {
	// Line-breaks, tabs and the like are not part of an address
	const url = [...String(value)].filter(char => char.charCodeAt(0) >= 0x20).join('').trim()
	const allowed = ctx.linkSchemes.map(scheme => String(scheme).toLowerCase().replace(/:$/, ''))
	// Apps skip spaces when they look for the scheme, so these cannot be used to hide one
	const visible = url.replace(/ /g, '')
	const found = /^([a-z][a-z0-9+.-]*):/i.exec(visible)?.[1]
	// Windows paths start with the letter of a drive, and anything without a scheme is a file next to the presentation
	const scheme = found === undefined || found.length === 1 ? 'file' : found.toLowerCase()

	// A web address without `https://` is what people write
	if (scheme === 'file' && /^www\.[^\s/\\]+\.[a-z]{2,}/i.test(url) && allowed.includes('https')) return `https://${url}`
	// NOTE: What is written is what was checked: the scheme without spaces in it
	if (allowed.includes(scheme)) return scheme === 'file' ? url : `${found ?? ''}${url.slice(url.indexOf(':'))}`

	const hint = scheme === 'file'
		? 'Use a full address such as \'https://example.com\', or add \'file\' to `pptx.linkSchemes` to allow links to files'
		: `Add '${scheme}' to \`pptx.linkSchemes\` to allow it`
	warn(`The link to ${describe(url)} was left out, as only these kinds of links are allowed: ${allowed.join(', ')}. ${hint}`)
	return undefined
}

/** Whether a link is going to be created for these options */
export function isLinkAllowed (ctx: XmlContext, hyperlink: HyperlinkProps | undefined): hyperlink is HyperlinkProps {
	if (!hyperlink) return false
	return !!hyperlink.slide || !hyperlink.url || toLinkTarget(ctx, hyperlink.url) !== undefined
}

/** Create a link, and the relationship it refers to. Links to the same target share one */
export function hyperlinkXml (ctx: XmlContext, hyperlink: HyperlinkProps | undefined, ...children: string[]): string {
	if (!hyperlink) return ''
	const { url, slide, action } = hyperlink
	const tooltip = hyperlink.tooltip === undefined || hyperlink.tooltip === null ? undefined : String(hyperlink.tooltip)
	if (action && !url && !slide) {
		const jump = JUMPS[oneOf(action, ['next', 'previous', 'first', 'last', 'end'], 'next', 'hyperlink.action')]
		return el('a:hlinkClick', { 'r:id': '', action: `ppaction://hlinkshowjump?jump=${jump}`, tooltip }, ...children)
	}

	const target = slide ? undefined : toLinkTarget(ctx, url)
	if (!slide && target === undefined) return ''
	const key = slide ? `slide ${Number(slide)}` : `url ${String(target)}`
	const relId = ctx.links.get(key) ?? ctx.rels.push(slide ? { type: 'slide', slide: Number(slide) } : { type: 'hyperlink', url: String(target) })
	ctx.links.set(key, relId)
	return el('a:hlinkClick', { 'r:id': `rId${relId}`, action: slide ? 'ppaction://hlinksldjump' : undefined, tooltip }, ...children)
}
