/** Reads the type and dimensions of images from their first bytes, as every environment measures them differently (or not at all) */

import { hasOwn } from './utils/misc'

export interface ImageInfo {
	type: 'bmp' | 'emf' | 'gif' | 'jpeg' | 'png' | 'svg' | 'tiff' | 'webp' | 'wmf'
	/** Pixels. Missing when the file does not tell */
	width?: number
	height?: number
	/** How a photo has to be turned and mirrored to look right (2-8, as defined by EXIF). Missing when it is fine as it is */
	orientation?: number
	/** Where the file says so, in order to remove it */
	orientationOffset?: number
	orientationIsLittleEndian?: boolean
}

const ascii = (bytes: Uint8Array, start: number, length: number): string => String.fromCharCode(...bytes.subarray(start, start + length))

function getType (bytes: Uint8Array): Exclude<ImageInfo['type'], 'svg'> | undefined {
	if (bytes.length < 4) return undefined
	const start = ascii(bytes, 0, 4)
	if (start === '\x89PNG') return 'png'
	if (start === 'GIF8') return 'gif'
	if (start === 'RIFF' && ascii(bytes, 8, 4) === 'WEBP') return 'webp'
	if (start === 'II*\0' || start === 'MM\0*') return 'tiff'
	if (start === '\xd7\xcd\xc6\x9a') return 'wmf'
	if (start === '\x01\0\0\0' && ascii(bytes, 40, 4) === ' EMF') return 'emf'
	if (bytes[0] === 0xff && bytes[1] === 0xd8) return 'jpeg'
	// Only two letters, so also look at the size of the header which follows
	if (start.startsWith('BM') && bytes.length >= 26 && [12, 40, 52, 56, 64, 108, 124].includes(bytes[14]) && bytes[15] === 0) return 'bmp'
	return undefined
}

/** Images are not larger than this (pixels). A file which says otherwise is damaged, or made to look like an image */
const MAX_PIXELS = 1000000

/** @returns `undefined` when the format is not recognized */
export function readImageInfo (bytes: Uint8Array): ImageInfo | undefined {
	const info = readInfo(bytes)
	const isSize = (value: number | undefined): boolean => value !== undefined && value > 0 && value <= MAX_PIXELS
	if (!info || (isSize(info.width) && isSize(info.height))) return info
	return { ...info, width: undefined, height: undefined }
}

function readInfo (bytes: Uint8Array): ImageInfo | undefined {
	const type = getType(bytes)
	if (!type) return readSvgInfo(bytes)

	const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
	try {
		switch (type) {
			case 'png': return { type, width: view.getUint32(16), height: view.getUint32(20) }
			case 'gif': return { type, width: view.getUint16(6, true), height: view.getUint16(8, true) }
			case 'bmp': return { type, width: Math.abs(view.getInt32(18, true)), height: Math.abs(view.getInt32(22, true)) }
			case 'webp': return { type, ...readWebpSize(bytes, view) }
			case 'jpeg': return { type, ...readJpegInfo(view) }
		}
	} catch (ex) {
		// The file is damaged or incomplete: continue without dimensions
		if (!(ex instanceof RangeError)) throw ex
	}
	return { type }
}

function readJpegInfo (view: DataView): Partial<ImageInfo> {
	/** `null` when the file has EXIF data which does not say */
	let orientation: ReturnType<typeof readExifOrientation>
	for (let pos = 2; pos < view.byteLength;) {
		if (view.getUint8(pos) !== 0xff) break
		const marker = view.getUint8(pos + 1)
		if (marker === 0xff) {
			pos++ // padding
			continue
		}
		// SOF0-SOF15 contain the size, except DHT (C4), JPG (C8) and DAC (CC)
		if (marker >= 0xc0 && marker <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(marker)) {
			return { width: view.getUint16(pos + 7), height: view.getUint16(pos + 5), ...orientation }
		}
		// NOTE: Files can have several of these segments (XMP uses the same marker), and only the first one with EXIF data counts
		if (marker === 0xe1 && orientation === undefined) orientation = readExifOrientation(view, pos + 4)
		pos += 2 + view.getUint16(pos + 2)
	}
	return {}
}

/** The orientation is one of the first notes: a list longer than this is not worth reading to the end */
const MAX_EXIF_ENTRIES = 512

/**
 * Cameras store photos as the sensor sees them, and note how to turn them
 * @returns `undefined` when this is not EXIF data, and `null` when it does not say how to turn the photo
 */
function readExifOrientation (view: DataView, start: number): Pick<ImageInfo, 'orientation' | 'orientationOffset' | 'orientationIsLittleEndian'> | null | undefined {
	try {
		if (view.getUint32(start) !== 0x45786966) return undefined // "Exif"
		const tiff = start + 6
		const byteOrder = view.getUint16(tiff)
		const isLittleEndian = byteOrder === 0x4949
		// "II" or "MM", followed by the number which says that this is TIFF data
		if ((!isLittleEndian && byteOrder !== 0x4d4d) || view.getUint16(tiff + 2, isLittleEndian) !== 42) return null
		const ifd = tiff + view.getUint32(tiff + 4, isLittleEndian)
		const count = Math.min(MAX_EXIF_ENTRIES, view.getUint16(ifd, isLittleEndian))
		for (let idx = 0; idx < count; idx++) {
			const entry = ifd + 2 + idx * 12
			if (view.getUint16(entry, isLittleEndian) !== 0x0112) continue
			const orientation = view.getUint16(entry + 8, isLittleEndian)
			return orientation >= 2 && orientation <= 8 ? { orientation, orientationOffset: entry + 8, orientationIsLittleEndian: isLittleEndian } : null
		}
	} catch (ex) {
		if (!(ex instanceof RangeError)) throw ex
	}
	return null
}

function readWebpSize (bytes: Uint8Array, view: DataView): { width: number, height: number } | undefined {
	switch (ascii(bytes, 12, 4)) {
		case 'VP8 ':
			return { width: view.getUint16(26, true) & 0x3fff, height: view.getUint16(28, true) & 0x3fff }
		case 'VP8L': {
			const bits = view.getUint32(21, true)
			return { width: (bits & 0x3fff) + 1, height: ((bits >> 14) & 0x3fff) + 1 }
		}
		case 'VP8X':
			return { width: (view.getUint32(24, true) & 0xffffff) + 1, height: (view.getUint32(26, true) >>> 8) + 1 }
		default:
			return undefined
	}
}

// SVG ==============================================================================================
// NOTE: Images come from anywhere, so every step here looks at each character only once (regular expressions easily need much more)

const PIXELS_PER_UNIT: Record<string, number> = { '': 1, px: 1, pt: 96 / 72, pc: 16, in: 96, cm: 96 / 2.54, mm: 96 / 25.4 }
const isSpace = (char: string | undefined): boolean => char === ' ' || char === '\n' || char === '\t' || char === '\r'

/**
 * Find the start tag of an SVG image, and return what follows its name.
 * It has to be the first element: text which merely contains an `<svg>`, like a web page, is not an image
 */
function findSvgTag (text: string): string | undefined {
	let pos = 0
	// NOTE: Files have a few of these before the image starts. One which has thousands is not worth the time
	for (let count = 0; ; count++) {
		while (isSpace(text[pos]) || text[pos] === '﻿') pos++
		let end: number
		if (text.startsWith('<?', pos)) end = text.indexOf('?>', pos)
		else if (text.startsWith('<!--', pos)) end = text.indexOf('-->', pos)
		else if (text.startsWith('<!', pos)) {
			// A document type can contain declarations of its own, between brackets
			end = text.indexOf('>', pos)
			const bracket = end < 0 ? -1 : text.slice(pos, end).indexOf('[')
			const close = bracket >= 0 ? text.indexOf(']', pos + bracket) : 0
			if (close !== 0) end = close < 0 ? -1 : text.indexOf('>', close)
		} else break
		if (end < pos || count >= MAX_PROLOG_ITEMS) return undefined
		pos = text.indexOf('>', end) + 1
	}
	// The name can have a prefix: `<svg:svg xmlns:svg="http://www.w3.org/2000/svg">`
	const name = /^<(?:[a-z_][\w.-]{0,40}:)?svg(?=[\s>/])/i.exec(text.slice(pos, pos + 50))
	if (!name) return undefined

	const start = pos + name[0].length
	let quote = ''
	for (let idx = start; idx < text.length; idx++) {
		const char = text[idx]
		if (quote) quote = char === quote ? '' : quote
		else if (char === '"' || char === '\'') quote = char
		else if (char === '>') return text.slice(start, idx + 1)
	}
	// The tag is longer than what was read of the file
	return text.slice(start)
}

/** @param tag - a start tag, from the end of its name */
function readAttributes (tag: string): Map<string, string> {
	const attrs = new Map<string, string>()
	let pos = 0
	while (pos < tag.length) {
		while (isSpace(tag[pos])) pos++
		let start = pos
		while (pos < tag.length && !isSpace(tag[pos]) && !'=>/'.includes(tag[pos])) pos++
		const name = tag.slice(start, pos).toLowerCase()
		while (isSpace(tag[pos])) pos++
		if (tag[pos] !== '=') {
			if (!name) pos++
			continue
		}
		pos++
		while (isSpace(tag[pos])) pos++
		const quote = tag[pos]
		if (quote === '"' || quote === '\'') {
			const end = tag.indexOf(quote, pos + 1)
			if (end < 0) break
			attrs.set(name, tag.slice(pos + 1, end))
			pos = end + 1
		} else {
			start = pos
			while (pos < tag.length && !isSpace(tag[pos]) && tag[pos] !== '>') pos++
			attrs.set(name, tag.slice(start, pos))
		}
	}
	return attrs
}

/** Number of bytes in which the start tag of an SVG image is expected */
const SVG_START = 65536
/** Number of declarations and comments which can come before the image */
const MAX_PROLOG_ITEMS = 1000

/** Whether a file starts like XML does before its first element: with a declaration, a document type or a comment */
function isXmlStart (bytes: Uint8Array): boolean {
	const start = new TextDecoder().decode(bytes.subarray(0, 64)).replace(/^\uFEFF/, '').trimStart()
	return start.startsWith('<?') || start.startsWith('<!')
}

function readSvgInfo (bytes: Uint8Array): ImageInfo | undefined {
	const read = (size: number): string | undefined => findSvgTag(new TextDecoder().decode(bytes.subarray(0, size)))
	// The start of the file is enough, unless it holds a long comment (of an editor, or a license) before the image begins
	const tag = read(SVG_START) ?? (bytes.length > SVG_START && isXmlStart(bytes) ? read(SVG_START * 64) : undefined)
	if (!tag) return undefined
	const attrs = readAttributes(tag)

	const [width, height] = ['width', 'height'].map(name => {
		const [, number, unit = ''] = /^\s*(\d+\.?\d*|\.\d+)\s*([a-z]*)\s*$/i.exec((attrs.get(name) ?? '').slice(0, 40)) ?? []
		const scale = hasOwn(PIXELS_PER_UNIT, unit.toLowerCase()) ? PIXELS_PER_UNIT[unit.toLowerCase()] : NaN
		const size = Number(number) * scale
		return size > 0 && Number.isFinite(size) ? size : 0
	})
	const viewBox = (attrs.get('viewbox') ?? '').slice(0, 200).trim().split(/[\s,]+/).map(Number)
	const [boxWidth, boxHeight] = [viewBox[2], viewBox[3]].map(size => (size > 0 && Number.isFinite(size) ? size : 0))
	const ratio = boxWidth && boxHeight ? boxWidth / boxHeight : 0

	if (width && height) return { type: 'svg', width, height }
	if (width && ratio) return { type: 'svg', width, height: width / ratio }
	if (height && ratio) return { type: 'svg', width: height * ratio, height }
	return ratio ? { type: 'svg', width: boxWidth, height: boxHeight } : { type: 'svg' }
}
