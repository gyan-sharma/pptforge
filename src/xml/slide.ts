/** Creates slides, and the slide layouts and master they are based on */

import { DEF_MASTER_NAME } from '../constants'
import { toTextRuns } from '../objects'
import type { SlideNumberProps, SlideObject, TransitionProps } from '../types'
import { fillXml } from '../utils/color'
import { closest, describe, hasOwn, oneOf, toNumber, warn } from '../utils/misc'
import { coordToEmu, EMU, percentToXml } from '../utils/units'
import { el, NS, textEl, XML_HEADER } from '../utils/xml'
import { addImageRelation, type XmlContext } from './context'
import { cropXml, emptyPlaceholderXml, getCoverCrop, hiddenTitleXml, objectsXml, svgBlipXml, transformXml } from './objects'
import { alignXml, bodyPropsXml, runPropsXml } from './text'
import { masterTextStylesXml } from './styles'

const ROOT_NAMESPACES = { 'xmlns:a': NS.a, 'xmlns:r': NS.r, 'xmlns:p': NS.p }
export const ROOT_GROUP = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
	'<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
export const COLOR_MAP = '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
export const INHERIT_COLOR_MAP = '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
/** Background of the theme. Without it, some apps show gray */
export const THEME_BACKGROUND = '<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>'

function backgroundXml (ctx: XmlContext): string {
	const { background, _backgroundMedia: media, _presLayout: layout } = ctx.slide
	if (media) {
		const relId = addImageRelation(ctx, media)
		const file = ctx.media.get(media)
		const transparency = toNumber(background?.transparency, 'background.transparency', [0, 100])
		if (file.orientation) warn('The background is a photo which is stored on its side, and that is how it is shown. Save it again with an image editor to turn it')

		// An image with other proportions than the slide loses its sides, instead of being stretched
		const isCover = oneOf(background?.sizing, ['cover', 'stretch'], 'cover', 'background.sizing') === 'cover'
		const crop = isCover && file.width && file.height ? getCoverCrop({ w: layout.width, h: layout.height }, { w: file.width, h: file.height }) : undefined
		return el('p:bg', null, el('p:bgPr', null,
			el('a:blipFill', { dpi: 0, rotWithShape: 1 },
				el('a:blip', { 'r:embed': `rId${relId}` }, !!transparency && el('a:alphaModFix', { amt: percentToXml(100 - transparency) }), file.svg && svgBlipXml(ctx, relId)),
				crop?.some(side => side > 0.0005) && cropXml(crop),
				'<a:stretch><a:fillRect/></a:stretch>'),
			'<a:effectLst/>'))
	}
	const fill = fillXml(background)
	return fill && el('p:bg', null, el('p:bgPr', null, fill, '<a:effectLst/>'))
}

/** A slide number consists of 3 objects: one for the slide, its slide layout and the slide master */
const SLIDE_NUMBER_IDX = { master: 4, layout: 12, slide: 12 }

function slideNumberXml (ctx: XmlContext, props: SlideNumberProps | undefined, kind: keyof typeof SLIDE_NUMBER_IDX, text: string): string {
	if (!props) return ''
	const layout = ctx.slide._presLayout
	const [slideWidth, slideHeight] = [layout.width / EMU, layout.height / EMU]
	const box = {
		x: coordToEmu(props.x, 'X', layout, slideWidth - 1.2),
		y: coordToEmu(props.y, 'Y', layout, slideHeight - 0.5),
		w: coordToEmu(props.w, 'X', layout, 0.9),
		h: coordToEmu(props.h, 'Y', layout, 0.35),
	}
	// Without a position, it is in the bottom right corner
	const align = alignXml(props.align) ?? (props.x === undefined ? 'r' : 'l')
	const style = { ...props, fontSize: props.fontSize ?? 12 }

	return el('p:sp', null,
		el('p:nvSpPr', null,
			el('p:cNvPr', { id: ctx.nextShapeId(), name: 'Slide Number' }),
			'<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>',
			el('p:nvPr', null, el('p:ph', { type: 'sldNum', sz: 'quarter', idx: SLIDE_NUMBER_IDX[kind] }))),
		el('p:spPr', null, transformXml('a:xfrm', box), '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'),
		el('p:txBody', null,
			bodyPropsXml({ margin: props.margin, valign: props.valign ?? 'middle' }, false),
			el('a:lstStyle', null, el('a:lvl1pPr', { algn: align === 'just' ? 'l' : align }, runPropsXml(ctx, 'a:defRPr', style))),
			el('a:p', null,
				el('a:fld', { id: '{F7021451-1387-4CA6-816F-3879F97B5CBC}', type: 'slidenum' }, el('a:rPr', { lang: ctx.lang }), textEl('a:t', text)),
				el('a:endParaRPr', { lang: ctx.lang }))))
}

function slideContentXml (ctx: XmlContext, name: string | undefined, background: string, slideNumber: string): string {
	const { _slideLayout: layout } = ctx.slide
	const title = ctx.slide.title === undefined || ctx.slide.title === null ? '' : String(ctx.slide.title)
	const placeholders = [...layout?._placeholders.entries() ?? []]
	const objects = [...ctx.slide._objects]

	// The title comes first, so it is also the first thing which is read out
	const titlePlaceholder = placeholders.find(([, placeholder]) => placeholder.placeholderInfo?.type === 'title')?.[0]
	const hasTitle = !title || objects.some(obj => obj.placeholder !== undefined && obj.placeholder === titlePlaceholder)
	if (!hasTitle && titlePlaceholder !== undefined) {
		const titleObject: SlideObject = { type: 'text', shape: 'rect', runs: toTextRuns(title), options: {}, placeholder: titlePlaceholder, objectName: titlePlaceholder }
		objects.unshift(titleObject)
	}
	const hiddenTitle = !hasTitle && titlePlaceholder === undefined && hiddenTitleXml(ctx, title)

	const filled = new Set(objects.map(obj => obj.placeholder))
	const empty = placeholders.filter(([key]) => !filled.has(key)).map(([, placeholder]) => emptyPlaceholderXml(ctx, placeholder))
	return el('p:cSld', { name }, background, el('p:spTree', null, ROOT_GROUP, hiddenTitle, objectsXml(ctx, objects).map(({ xml }) => xml), empty, slideNumber))
}

export interface SlideXmlProps {
	number: number
	hidden?: boolean
	transition?: TransitionProps
	slideNumber?: SlideNumberProps
}

export function createSlideXml (ctx: XmlContext, props: SlideXmlProps): string {
	const content = slideContentXml(ctx, undefined, backgroundXml(ctx), slideNumberXml(ctx, props.slideNumber, 'slide', String(props.number)))
	return XML_HEADER + el('p:sld', { ...ROOT_NAMESPACES, show: props.hidden ? 0 : undefined }, content, INHERIT_COLOR_MAP, transitionXml(props.transition))
}

export function createLayoutXml (ctx: XmlContext, slideNumber: SlideNumberProps | undefined): string {
	const layout = ctx.slide
	const background = backgroundXml(ctx) || (layout._name === DEF_MASTER_NAME ? THEME_BACKGROUND : '')
	return XML_HEADER + el('p:sldLayout', { ...ROOT_NAMESPACES, preserve: 1 },
		slideContentXml(ctx, layout._name, background, slideNumberXml(ctx, slideNumber, 'layout', '‹#›')), INHERIT_COLOR_MAP)
}

/** @param layoutRelIds - relationship ids of the slide layouts */
export function createMasterXml (ctx: XmlContext, slideNumber: SlideNumberProps | undefined, layoutRelIds: number[]): string {
	return XML_HEADER + el('p:sldMaster', ROOT_NAMESPACES,
		slideContentXml(ctx, undefined, THEME_BACKGROUND, slideNumberXml(ctx, slideNumber, 'master', '‹#›')),
		COLOR_MAP,
		// These ids have to be unique among the ones of slide layouts and masters
		el('p:sldLayoutIdLst', null, layoutRelIds.map((relId, idx) => el('p:sldLayoutId', { id: 2147483649 + idx, 'r:id': `rId${relId}` }))),
		el('p:hf', { sldNum: slideNumber ? undefined : 0, hdr: 0, ftr: 0, dt: 0 }),
		masterTextStylesXml())
}

// Transitions ======================================================================================

const SIDES = { left: 'l', right: 'r', up: 'u', down: 'd' }
const CORNERS = { leftUp: 'lu', rightUp: 'ru', leftDown: 'ld', rightDown: 'rd' }
const AXES = { horizontal: 'horz', vertical: 'vert' }
const IN_OUT = { in: 'in', out: 'out' }
/** Directions by type. The first one is the default */
const TRANSITIONS: Record<TransitionProps['type'], Record<string, string> | null> = {
	blinds: AXES,
	checker: AXES,
	circle: null,
	comb: AXES,
	cover: { ...SIDES, ...CORNERS },
	cut: null,
	diamond: null,
	dissolve: null,
	fade: null,
	morph: null,
	newsflash: null,
	plus: null,
	pull: { ...SIDES, ...CORNERS },
	push: SIDES,
	random: null,
	randomBar: AXES,
	split: IN_OUT,
	strips: CORNERS,
	wedge: null,
	wheel: null,
	wipe: SIDES,
	zoom: IN_OUT,
}

function transitionXml (transition: TransitionProps | undefined): string {
	if (!transition) return ''
	const options = typeof transition === 'string' ? { type: transition } as TransitionProps : transition
	const { type, direction, speed, advanceOnClick = true } = options
	// NOTE: The type becomes the name of an element, so it has to be one of these and nothing else
	if (typeof type !== 'string' || !hasOwn(TRANSITIONS, type)) {
		const hint = typeof type === 'string' ? closest(type, Object.keys(TRANSITIONS)) : undefined
		throw new Error(`Unknown transition: ${describe(type)}.${hint ? ` Did you mean "${hint}"?` : ''} (options: ${Object.keys(TRANSITIONS).join(', ')})`)
	}

	const directions = TRANSITIONS[type]
	const names = Object.keys(directions ?? {})
	const dir = directions && direction ? directions[oneOf(direction, names, names[0], 'transition.direction')] : undefined
	const advanceAfter = toNumber(options.advanceAfter, 'transition.advanceAfter', [0, 86400])
	const duration = toNumber(options.duration, 'transition.duration', [0, 60])
	const attrs = {
		spd: { slow: 'slow', medium: 'med', fast: 'fast' }[oneOf(speed, ['slow', 'medium', 'fast'], 'medium', 'transition.speed')],
		advClick: advanceOnClick ? undefined : 0,
		advTm: advanceAfter === undefined ? undefined : Math.round(advanceAfter * 1000),
	}
	const isMorph = type === 'morph'
	const milliseconds = duration === undefined ? undefined : Math.round(duration * 1000)
	// Older versions do not have this effect, so they fade instead
	const fallback = el('p:transition', attrs, isMorph ? '<p:fade/>' : el(`p:${type}`, { dir }))
	if (!isMorph && milliseconds === undefined) return fallback

	const morphOption = { object: 'byObject', word: 'byWord', character: 'byChar' }[oneOf(options.morphBy, ['object', 'word', 'character'], 'object', 'transition.morphBy')]
	const namespaces = { 'xmlns:mc': NS.mc, 'xmlns:p14': NS.p14, ...(isMorph ? { 'xmlns:p159': NS.p159 } : {}) }
	return el('mc:AlternateContent', namespaces,
		el('mc:Choice', { Requires: isMorph ? 'p159' : 'p14' },
			el('p:transition', { ...attrs, 'p14:dur': milliseconds }, isMorph ? el('p159:morph', { option: morphOption }) : el(`p:${type}`, { dir }))),
		el('mc:Fallback', null, fallback))
}
