/** Creates speaker notes, and the master they are based on */

import type { PresLayout } from '../types'
import { EMU } from '../utils/units'
import { el, NS, textEl, XML_HEADER } from '../utils/xml'
import { COLOR_MAP, INHERIT_COLOR_MAP, ROOT_GROUP, THEME_BACKGROUND } from './slide'
import { levelStylesXml } from './styles'

const ROOT_NAMESPACES = { 'xmlns:a': NS.a, 'xmlns:r': NS.r, 'xmlns:p': NS.p }
/** Size of a page (7.5 x 10 inches) */
export const NOTES_SIZE = { width: 6858000, height: 9144000 }
const FIELD_ID = '{CE5E9CC1-C706-0F49-92D6-E571CC5EEA8F}'

function placeholderXml (id: number, name: string, placeholder: Record<string, string | number>, shapeProps: string, textBody: string): string {
	const isSlideImage = placeholder.type === 'sldImg'
	return el('p:sp', null,
		el('p:nvSpPr', null,
			el('p:cNvPr', { id, name }),
			el('p:cNvSpPr', null, el('a:spLocks', isSlideImage ? { noGrp: 1, noRot: 1, noChangeAspect: 1 } : { noGrp: 1 })),
			el('p:nvPr', null, el('p:ph', placeholder))),
		el('p:spPr', null, shapeProps),
		textBody && el('p:txBody', null, textBody))
}

const boxXml = (x: number, y: number, w: number, h: number): string =>
	el('a:xfrm', null, el('a:off', { x, y }), el('a:ext', { cx: w, cy: h })) + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'

export function createNotesMasterXml (presLayout: PresLayout): string {
	// The preview has the proportions of a slide
	const maxImage = { w: 5486400, h: 3086100 }
	const scale = Math.min(maxImage.w / presLayout.width, maxImage.h / presLayout.height)
	const [imageW, imageH] = [Math.round(presLayout.width * scale), Math.round(presLayout.height * scale)]

	return XML_HEADER + el('p:notesMaster', ROOT_NAMESPACES,
		el('p:cSld', null, THEME_BACKGROUND, el('p:spTree', null, ROOT_GROUP,
			placeholderXml(2, 'Slide Image Placeholder 1', { type: 'sldImg', idx: 2 },
				boxXml(Math.round((NOTES_SIZE.width - imageW) / 2), 1.25 * EMU, imageW, imageH) + '<a:noFill/><a:ln w="12700"><a:solidFill><a:prstClr val="black"/></a:solidFill></a:ln>', ''),
			placeholderXml(3, 'Notes Placeholder 2', { type: 'body', sz: 'quarter', idx: 3 }, boxXml(685800, 4400550, 5486400, 3600450),
				'<a:bodyPr/><a:lstStyle/><a:p><a:pPr lvl="0"/><a:r><a:rPr lang="en-US"/><a:t>Click to edit Master text styles</a:t></a:r></a:p>'),
			placeholderXml(4, 'Slide Number Placeholder 3', { type: 'sldNum', sz: 'quarter', idx: 5 }, boxXml(3884613, 8685213, 2971800, 458787),
				'<a:bodyPr anchor="b"/><a:lstStyle><a:lvl1pPr algn="r"><a:defRPr sz="1200"/></a:lvl1pPr></a:lstStyle>' +
				`<a:p><a:fld id="${FIELD_ID}" type="slidenum"><a:rPr lang="en-US"/><a:t>‹#›</a:t></a:fld><a:endParaRPr lang="en-US"/></a:p>`))),
		COLOR_MAP,
		el('p:notesStyle', null, levelStylesXml({ font: 'minor', sizes: [12] })))
}

export function createNotesXml (notes: string, slideNumber: number, lang: string): string {
	const paragraphs = notes.split(/\r\n|\r|\n/).map(line => el('a:p', null, line && el('a:r', null, el('a:rPr', { lang }), textEl('a:t', line)), el('a:endParaRPr', { lang })))
	return XML_HEADER + el('p:notes', ROOT_NAMESPACES,
		el('p:cSld', null, el('p:spTree', null, ROOT_GROUP,
			placeholderXml(2, 'Slide Image Placeholder 1', { type: 'sldImg' }, '', ''),
			placeholderXml(3, 'Notes Placeholder 2', { type: 'body', idx: 1 }, '', `<a:bodyPr/><a:lstStyle/>${paragraphs.join('')}`),
			placeholderXml(4, 'Slide Number Placeholder 3', { type: 'sldNum', sz: 'quarter', idx: 5 }, '',
				`<a:bodyPr/><a:lstStyle/><a:p><a:fld id="${FIELD_ID}" type="slidenum"><a:rPr lang="en-US"/><a:t>${slideNumber}</a:t></a:fld><a:endParaRPr lang="en-US"/></a:p>`))),
		INHERIT_COLOR_MAP)
}
