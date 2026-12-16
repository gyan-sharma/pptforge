/** Building blocks for XML strings */

export const XML_HEADER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

export const NS = {
	a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
	c: 'http://schemas.openxmlformats.org/drawingml/2006/chart',
	p: 'http://schemas.openxmlformats.org/presentationml/2006/main',
	r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
	x: 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
	mc: 'http://schemas.openxmlformats.org/markup-compatibility/2006',
	p14: 'http://schemas.microsoft.com/office/powerpoint/2010/main',
	p159: 'http://schemas.microsoft.com/office/powerpoint/2015/09/main',
	adec: 'http://schemas.microsoft.com/office/drawing/2017/decorative',
	contentTypes: 'http://schemas.openxmlformats.org/package/2006/content-types',
	relationships: 'http://schemas.openxmlformats.org/package/2006/relationships',
} as const

type AttrValue = string | number | boolean | null | undefined
type Child = string | false | 0 | null | undefined | Child[]

// XML 1.0 has no way to represent these characters, not even escaped ones (they are common in text pasted from other apps)
// NOTE: with the `u` flag, surrogates only match when they are not part of a pair
// eslint-disable-next-line no-control-regex
const INVALID_CHARS = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uD800-\uDFFF\uFFFE\uFFFF]/gu

const ENTITIES: Record<string, string> = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', '\'': '&apos;' }
// Apps reading the file turn tabs and line-breaks of attributes into spaces, unless they are written like this
const ATTR_ENTITIES: Record<string, string> = { ...ENTITIES, '\t': '&#9;', '\n': '&#10;', '\r': '&#13;' }

/** Make a value safe to use as XML text */
export function escapeXml (value: unknown): string {
	if (value === undefined || value === null) return ''
	return String(value).replace(INVALID_CHARS, '').replace(/[&<>"']/g, char => ENTITIES[char])
}

/** Make a value safe to use as the value of an attribute */
function escapeAttr (name: string, key: string, value: string | number): string {
	// A file with `NaN` in it does not open, so this is the last chance to say so
	if (typeof value === 'number') {
		if (!Number.isFinite(value) || Math.abs(value) >= 1e21) throw new Error(`An option has an invalid number: ${value} (\`${key}\` of \`${name}\` in the file)`)
		return String(value)
	}
	return String(value).replace(INVALID_CHARS, '').replace(/[&<>"'\t\n\r]/g, char => ATTR_ENTITIES[char])
}

/**
 * Create an element
 * @param name - tag name
 * @param attrs - attributes: values are escaped, `true`/`false` become 1/0, and `null`/`undefined` are left out
 * @param children - content (already XML): falsy items are left out
 * @example el('a:off', { x: 1, y: 2 }) // <a:off x="1" y="2"/>
 */
export function el (name: string, attrs?: Record<string, AttrValue> | null, ...children: Child[]): string {
	let xml = `<${name}`
	for (const key in attrs) {
		const value = attrs[key]
		if (value === undefined || value === null) continue
		xml += ` ${key}="${typeof value === 'boolean' ? Number(value) : escapeAttr(name, key, value)}"`
	}
	const content = join(children)
	return content ? `${xml}>${content}</${name}>` : `${xml}/>`
}

/** Create an element which only has a `val` attribute, by far the most common kind */
export function val (name: string, value: string | number | boolean): string {
	return el(name, { val: value })
}

/** Create an element with text content */
export function textEl (name: string, text: unknown, attrs?: Record<string, AttrValue>): string {
	return el(name, attrs, escapeXml(text))
}

function join (children: Child[]): string {
	let xml = ''
	for (const child of children) if (child) xml += Array.isArray(child) ? join(child) : child
	return xml
}
