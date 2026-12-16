/**
 * Loads images, audio and video, and stores each file only once - no matter how many slides use it
 */

import type JSZip from 'jszip'
import { readImageInfo, type ImageInfo } from './image-size'
import type { MediaSource, SlideBase } from './types'
import { describe, hasOwn, isNodeRuntime } from './utils/misc'

/** Preview of audio and video without a `cover` */
export const PLAY_BUTTON = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAUAAAAC0BAAAAAAFf0fMAAAB/ElEQVR42u3aPU4CQRjGce40QCAYGxupbUwwUtgaL6G2WtAaLIgnMLZSGE2s9ggUxsRoQUEwgsBoYWA/ZraBzTwx/+cEv7DLzrwfJSOeEkCAAAECBAgQIECAAAECBAgQIECAAAECBAgQIECAAAECBAgQIECA4sD9q8ja2fO5KHD33v7l40wR2BraZRZ3esBjm8iTGvDApvKoBazbTDpKwMogC5zvCQEvrCNvOsC6daYjA+y7gd8qwIb15FYEeO0DTjSANevNqQTw0A98lQAO/MC5ArBuc9IRALbzgGMBYJQHnIUHVm1ujoIDt5aWT9dv+RAcuHoFR7VhAS/h2sDVOTwyDuE0NLA8jAFNMyNc7AQGxs65X6Bpbvy0WxfYSAJNKw3sBQZup4CZ6uklMLCdBqbrz3Fg4GUGaE4SwK/AwOssMFlCTQIDIwfQdDd4GhcCLHd1gNYFNOVYnScJNJW+ONBUI4D/+hEL/UnkPzPyH2r5o07+siB/3ZK/sMpf+eWLJvmyU75w1299yDeP5Ntv8g1M/RawfBNdfgyhP8iRH4XJDxP949ieCNA30J4aFaD8SoD8UoX+Wor8Yo/+apT+cllqPe/G6AFjC47vkguORn5FtJgABAgQIECAAAECBAgQIECAAAECBAgQIECAAAECBAgQIECAAAECBFhAfgCTL3FWySWS/QAAAABJRU5ErkJggg=='
/** Stands in for SVG images in apps without SVG support, when the SVG cannot be rasterized */
const SVG_PLACEHOLDER = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAKAAAAB4BAAAAACVOUuyAAABw0lEQVR42u3aUW7DIAwA0N7/KITkAGjjAJHWAzDJByCwM0xTl7U4kGDHH6vqfDbSiwOGWKYXI3xdngCcvgSvqKCCCiqooIIKPjv4acy7JBh+So5RDky3IuYqBs430EqBea2zQAiMKzgJgWEFRyHQreAgBN6LVQX/zaSIp414YosvvXObQwbh7StMwhusG2Q/Aak+9PyPVDDEOTsCG+uBDS6tdOOCc2tBMMHcTmAeGNtLjAe69ibAAn+XGOmdd8Gwt61wQLO38THA5Q+0MuB8/xqBBJgf2k+TBBgfQPTOHyzQPXbIoEwnYICpaLn5cnBHBhgK0KJHAR1EXUEoZ38kgwmBHt0BKhgQaFF6jkQwbzqhgEIHGrhsQI/Wz0gD5w1o8dgCBcyV7i+gJ5Eqh1gBPZ58IICuAlo8FGM/mKodb8A3+uvDUAU9nqv+krjek7ebyKETXBpd/k0yTZ3g3ADf8A9DH5j7TyZ8Fxj7waELdOZEiBUwUU5jhg4wkM53/DFIOzAaDsGFeATlj8CZCNoDMJNPya77YCSDdh905lyIGEx0rwwRg4EBFiFi0JmTISKQ88ZliNolVlBBBRVU8LXAl/sT1DeAM30pxfDZ6AAAAABJRU5ErkJggg=='

const CONTENT_TYPES: Record<string, string> = {
	avi: 'video/x-msvideo',
	bmp: 'image/bmp',
	emf: 'image/x-emf',
	gif: 'image/gif',
	jpeg: 'image/jpeg',
	m4a: 'audio/mp4',
	m4v: 'video/mp4',
	mov: 'video/quicktime',
	mp3: 'audio/mpeg',
	mp4: 'video/mp4',
	mpeg: 'video/mpeg',
	mpg: 'video/mpeg',
	ogg: 'audio/ogg',
	png: 'image/png',
	svg: 'image/svg+xml',
	tiff: 'image/tiff',
	wav: 'audio/wav',
	webm: 'video/webm',
	webp: 'image/webp',
	wma: 'audio/x-ms-wma',
	wmf: 'image/x-wmf',
	wmv: 'video/x-ms-wmv',
}
const EXTENSIONS_BY_TYPE: Record<string, string> = { 'audio/mpeg': 'mp3', 'audio/mp4': 'm4a', 'video/quicktime': 'mov', 'video/x-msvideo': 'avi', 'video/x-ms-wmv': 'wmv' }
const ALIASES: Record<string, string> = { jpg: 'jpeg', tif: 'tiff', 'svg+xml': 'svg', 'x-wav': 'wav', 'x-emf': 'emf', 'x-wmf': 'wmf' }
const DEFAULT_EXTENSIONS = { audio: 'mp3', image: 'png', video: 'mp4' }
/** Extensions of the files which describe the package itself: media with one of these would take over their content type */
const RESERVED_EXTENSIONS = ['rels', 'xml', 'xlsx']

type MediaKind = 'audio' | 'image' | 'video'

const lookup = (table: Record<string, string>, key: string): string | undefined => (hasOwn(table, key) ? table[key] : undefined)

/**
 * Determine the extension and content type of a file
 * @param hint - content type, or a path, URL or file name with an extension
 */
export function getMediaType (kind: MediaKind, hint: string): { extn: string, contentType: string } {
	const name = hint.slice(0, 2000)
	const extension = lookup(EXTENSIONS_BY_TYPE, name.toLowerCase()) ??
		(/^\w+\/[\w+.-]+$/.test(name) && name.startsWith(kind) ? name.split('/')[1] : /\.(\w+)$/.exec(name.split(/[?#]/)[0].split(/[\\/]/).pop() ?? '')?.[1])
	let extn = (extension ?? DEFAULT_EXTENSIONS[kind]).toLowerCase()
	extn = lookup(ALIASES, extn) ?? extn
	if (!/^[a-z0-9]{1,10}$/.test(extn) || RESERVED_EXTENSIONS.includes(extn)) extn = DEFAULT_EXTENSIONS[kind]
	return { extn, contentType: lookup(CONTENT_TYPES, extn) ?? `${kind}/${extn}` }
}

/** Tell audio from video by a content type, path or extension. `undefined` when it is neither */
export function getMediaKind (hint: string): 'audio' | 'video' | undefined {
	const type = /^(audio|video)\//.exec(hint)?.[1] ?? /^(audio|video)\//.exec(getMediaType('image', hint).contentType)?.[1]
	return type as 'audio' | 'video' | undefined
}

/** Split a data URL into type and content. Base64 data without the leading `data:` is fine as well */
function splitDataUrl (data: string): { contentType: string, isBase64: boolean, start: number } | undefined {
	// The part before the content is short, so there is no need to search megabytes of data
	const start = data.slice(0, 300)
	const match = /^(?:data:)?([\w+.-]+\/[\w+.-]+)?[^,]{0,200};base64,/i.exec(start) ?? /^data:([\w+.-]+\/[\w+.-]+)?[^,]{0,200},/i.exec(start)
	return match ? { contentType: (match[1] ?? '').toLowerCase(), isBase64: /;base64,$/i.test(match[0]), start: match[0].length } : undefined
}

export const isDataUrl = (value: unknown): value is string => typeof value === 'string' && splitDataUrl(value) !== undefined

/** @returns type of the data */
export function getDataType (data: string, method: string, option = 'data'): string {
	const url = typeof data === 'string' ? splitDataUrl(data) : undefined
	if (!url) throw new Error(`${method} \`${option}\` should be a data URL. Ex: 'data:image/png;base64,iVBORw0KGgo[...]'`)
	return url.contentType
}

/** A file of the package */
export interface MediaFile {
	/** Path relative to `ppt/` */
	target: string
	extn: string
	contentType: string
	bytes: Uint8Array
	/** Dimensions of images (pixels) */
	width?: number
	height?: number
	/** How a photo has to be turned and mirrored to look right (2-8, as defined by EXIF) */
	orientation?: number
	/** Original of an SVG image, when this file is its PNG fallback */
	svg?: MediaFile
}

/** Replaces the way files are loaded */
export type MediaLoader = (path: string) => unknown

/** All media of one export */
export class MediaStore {
	private readonly files = new Map<string, MediaFile>()
	/** What there is to say about the files. Loading them takes a while, so the one who created the store decides where this goes */
	readonly warnings: string[] = []

	/**
	 * Load everything used by the slides (and their masters)
	 * @param loader - loads the files which `path` refers to, instead of reading them from disk or the network
	 */
	async load (slides: SlideBase[], loader?: MediaLoader | null): Promise<void> {
		const sources = new Map<string, MediaSource>()
		for (const slide of slides) {
			for (const rel of slide._rels) if ('media' in rel) sources.set(rel.media.source, rel.media)
			if (slide._backgroundMedia) sources.set(slide._backgroundMedia.source, slide._backgroundMedia)
		}

		// One file which cannot be used stops the others, as there will be no presentation to put them in
		const controller = new AbortController()
		const limits: Limits = { signal: controller.signal, bytesLeft: MAX_TOTAL_SIZE }
		const loaded = await mapWithLimit([...sources.values()], MAX_LOADS, async media => await prepare(media, await loadBytes(media.source, loader, limits), this.warnings)).catch((ex: unknown) => {
			controller.abort()
			throw ex
		})
		const fallbacks = await Promise.all(loaded.map(async ({ media, bytes, info }) => (info?.type === 'svg' ? await createSvgFallback(media, bytes, info) : undefined)))

		// Number files in the order in which slides use them, so the same presentation always results in the same file
		const byContent = new Map<string, MediaFile[]>()
		loaded.forEach(({ media, bytes, info }, idx) => {
			const isImage = media.contentType.startsWith('image/')
			// The content tells more than the name does (a URL may not even have an extension)
			const { extn, contentType } = info ? getMediaType('image', `.${info.type}`) : media
			const file: MediaFile = { target: `media/${isImage ? 'image' : 'media'}${idx + 1}.${extn}`, extn, contentType, bytes, width: info?.width, height: info?.height, orientation: info?.orientation }

			// The same file can have several names. Photos which only differ in how to turn them are not the same
			const key = `${extn}:${bytes.length}:${hashBytes(bytes)}:${file.orientation ?? 1}`
			const duplicate = byContent.get(key)?.find(other => isEqual(other.svg?.bytes ?? other.bytes, bytes))
			if (duplicate) {
				this.files.set(media.source, duplicate)
				return
			}
			const fallback = fallbacks[idx]
			const stored = fallback ? { ...file, target: `media/image${idx + 1}.png`, extn: 'png', contentType: 'image/png', bytes: fallback, svg: file } : file
			byContent.set(key, [...byContent.get(key) ?? [], stored])
			this.files.set(media.source, stored)
		})
	}

	get (media: MediaSource): MediaFile {
		const file = this.files.get(media.source)
		if (!file) throw new Error('Media was added while exporting. Wait for the export to finish before changing slides')
		return file
	}

	/** Every file, including SVG originals */
	all (): MediaFile[] {
		return [...new Set(this.files.values())].flatMap(file => (file.svg ? [file, file.svg] : [file]))
	}

	addToZip (zip: JSZip): void {
		// NOTE: These formats are compressed already: trying again costs time and gains nothing
		for (const { target, bytes, extn } of this.all()) {
			zip.file(`ppt/${target}`, bytes, { createFolders: false, ...(['svg', 'bmp', 'wav', 'emf', 'wmf', 'tiff'].includes(extn) ? {} : { compression: 'STORE' }) })
		}
	}
}

function isEqual (a: Uint8Array, b: Uint8Array): boolean {
	if (a.length !== b.length) return false
	for (let idx = 0; idx < a.length; idx++) if (a[idx] !== b[idx]) return false
	return true
}

/** Number which is the same for the same content. The start and end of a file are enough to tell most files apart */
function hashBytes (bytes: Uint8Array): number {
	const SAMPLE = 65536
	const parts = bytes.length > SAMPLE * 2 ? [bytes.subarray(0, SAMPLE), bytes.subarray(bytes.length - SAMPLE)] : [bytes]
	let hash = 0x811c9dc5
	for (const part of parts) for (let idx = 0; idx < part.length; idx++) hash = Math.imul(hash ^ part[idx], 0x01000193)
	return hash >>> 0
}

/** Name of a file in messages. Data URLs can be megabytes long */
const getName = (source: string): string => (isDataUrl(source) ? `${source.slice(0, 40)}...` : source)

/** Text has no bytes below a tab, while the first bytes of images, audio and video nearly always do */
function looksLikeText (bytes: Uint8Array): boolean {
	const start = bytes.subarray(0, 512)
	// Text of two bytes per character says so with its first two
	if ((start[0] === 0xff && start[1] === 0xfe) || (start[0] === 0xfe && start[1] === 0xff)) return true
	return start.every(byte => byte >= 0x20 || byte === 0x09 || byte === 0x0a || byte === 0x0d)
}

const startsWith = (bytes: Uint8Array, text: string, offset = 0): boolean => bytes.length >= offset + text.length && [...text].every((char, idx) => bytes[offset + idx] === char.charCodeAt(0))

/** Whether a file starts like one of the common kinds of audio and video */
function looksLikeAudioOrVideo (bytes: Uint8Array): boolean {
	const [first, second, third] = bytes
	// MP4, MOV, M4A, M4V and 3GP: a list of boxes, of which these come first
	if (['ftyp', 'moov', 'mdat', 'free', 'skip', 'wide', 'pnot'].some(box => startsWith(bytes, box, 4))) return true
	// WAV and AVI, AIFF
	if (startsWith(bytes, 'RIFF') && (startsWith(bytes, 'WAVE', 8) || startsWith(bytes, 'AVI ', 8))) return true
	if (startsWith(bytes, 'FORM') && startsWith(bytes, 'AIF', 8)) return true
	// MP3 with a tag, Ogg, FLAC, MIDI, Flash video, AMR and AU
	if (['ID3', 'OggS', 'fLaC', 'MThd', 'FLV', '#!AMR', '.snd'].some(text => startsWith(bytes, text))) return true
	// WebM and Matroska, WMV and WMA, MPEG video
	if (startsWith(bytes, '\x1a\x45\xdf\xa3') || startsWith(bytes, '\x30\x26\xb2\x75') || startsWith(bytes, '\0\0\x01\xba') || startsWith(bytes, '\0\0\x01\xb3')) return true
	// MPEG transport stream: every packet of 188 bytes starts the same
	if (first === 0x47 && bytes[188] === 0x47) return true
	// AAC without a container starts with a frame: 12 bits which are set, no layer, and a sample rate which exists
	if (first === 0xff && (second & 0xf6) === 0xf0 && ((third >> 2) & 0x0f) < 13) return true
	// So does MP3 without a tag: 11 bits which are set, followed by a version, layer, bit rate and sample rate which exist
	return first === 0xff && (second & 0xe0) === 0xe0 && (second & 0x18) !== 0x08 && (second & 0x06) !== 0 && (third & 0xf0) !== 0xf0 && (third & 0x0c) !== 0x0c
}

/** @returns the kind of text a file holds, without quoting any of it */
function describeText (bytes: Uint8Array): string {
	const start = new TextDecoder().decode(bytes.subarray(0, 512)).trimStart().toLowerCase()
	if (/^(<!doctype html|<html|<head|<body)/.test(start)) return 'a web page (often one which says that the file was not found, or that signing in is needed)'
	if (/^[{[]/.test(start)) return 'JSON (often an error from the server)'
	if (/^<\?xml|^</.test(start)) return 'XML which is not an SVG image'
	return 'a text file'
}

/** Kinds of images which start with letters, like text can */
const LETTERED_IMAGES = ['bmp', 'gif', 'webp']

/**
 * Check that a file is what it is used as, and find out what an image looks like
 * @param warnings - gets what there is to say about a file which is used
 */
async function prepare (media: MediaSource, bytes: Uint8Array, warnings: string[]): Promise<{ media: MediaSource, bytes: Uint8Array, info?: ImageInfo }> {
	const isImage = media.contentType.startsWith('image/')
	const name = getName(media.source)
	if (bytes.length === 0) throw new Error(`Unable to use media: "${name}" is empty`)

	const info = isImage ? readImageInfo(bytes) : undefined
	if ((!info || LETTERED_IMAGES.includes(info.type)) && looksLikeText(bytes)) {
		// Such as a page saying that the image is gone, or a path which points at the wrong file
		// NOTE: What the file says is not repeated, as it could be a file with secrets which a path should never have pointed at
		throw new Error(`Unable to use media: "${name}" is not ${isImage ? 'an image' : 'audio or video'}, but ${describeText(bytes)}`)
	}
	// A file which was read for the presentation has to be what it is used as: a path can point at any file, and what is added
	// to a presentation leaves with it. Content which was given as `data` is the caller's own to give
	const isOwnData = isDataUrl(media.source)
	if (isImage && !info) {
		const problem = `"${name}" is not an image of a kind which is recognized (PNG, JPEG, GIF, SVG, WebP, BMP, TIFF, EMF or WMF)`
		if (!isOwnData) throw new Error(`Unable to use media: ${problem}. To use another kind of image, give its content as \`data\``)
		warnings.push(`${problem}, so PowerPoint may not show it`)
	}
	if (!isImage && !isOwnData && !looksLikeAudioOrVideo(bytes)) {
		throw new Error(`Unable to use media: "${name}" is not audio or video of a kind which is recognized (such as MP4, MOV, MP3, WAV, WMV and WebM). To use another kind, give its content as \`data\``)
	}

	// Apps disagree on whether to turn a photo as its EXIF data says. The slide does that instead, so the note has to go
	if (info?.orientation && info.orientationOffset !== undefined) {
		// NOTE: `slice()` of a `Buffer` is not a copy, and the file belongs to whoever loaded it
		const copy = new Uint8Array(bytes)
		new DataView(copy.buffer, copy.byteOffset, copy.byteLength).setUint16(info.orientationOffset, 1, info.orientationIsLittleEndian)
		return { media, bytes: copy, info }
	}
	return { media, bytes, info }
}

/** Without data for this long (milliseconds), a download has failed */
const IDLE_TIMEOUT = 30000
/** Files cannot be larger than this (bytes) */
const MAX_SIZE = 1024 ** 3
/** The files which are read or downloaded for one presentation cannot be larger than this together (bytes) */
const MAX_TOTAL_SIZE = 2 * 1024 ** 3
/** Number of files which are loaded at the same time */
const MAX_LOADS = 6

const GB = 1024 ** 3
const tooLarge = (): Error => new Error(`the file is larger than ${MAX_SIZE / GB} GB`)

/** What the files of one presentation share */
interface Limits {
	/** Says when the files are no longer needed */
	signal: AbortSignal
	bytesLeft: number
}

/** Count the bytes of a file which is read or downloaded */
function useBytes (limits: Limits, count: number): void {
	limits.bytesLeft -= count
	if (limits.bytesLeft < 0) throw new Error(`the files of the presentation are larger than ${MAX_TOTAL_SIZE / GB} GB together`)
}

/** Like `Promise.all()` of `items.map(task)`, with no more than `limit` tasks at the same time */
async function mapWithLimit<T, R> (items: T[], limit: number, task: (item: T) => Promise<R>): Promise<R[]> {
	const results = new Array<R>(items.length)
	let next = 0
	let hasFailed = false
	const work = async (): Promise<void> => {
		while (next < items.length && !hasFailed) {
			const idx = next++
			try {
				results[idx] = await task(items[idx])
			} catch (ex) {
				hasFailed = true
				throw ex
			}
		}
	}
	await Promise.all(Array.from({ length: Math.min(limit, items.length) }, work))
	return results
}

/** @returns the content of a data URL, or `undefined` when the text is something else */
function dataUrlToBytes (source: string): Uint8Array | undefined {
	const url = splitDataUrl(source)
	if (!url) return undefined
	const content = source.slice(url.start)
	if (url.isBase64) return base64ToBytes(content)
	// NOTE: Data which is not encoded works in browsers too, as long as it has no `#`
	let text = content
	try {
		text = decodeURIComponent(content)
	} catch { /* A `%` which is not part of an encoded character: the data is not encoded */ }
	return new TextEncoder().encode(text)
}

async function loadBytes (source: string, loader: MediaLoader | null | undefined, limits: Limits): Promise<Uint8Array> {
	const data = dataUrlToBytes(source)
	if (data) return data
	try {
		if (loader) return await toBytes(await loader(source))
		if (isNodeRuntime() && !/^https?:/i.test(source)) {
			// Dynamic import keeps `fs` out of browser builds (webpack cannot parse `node:` URLs, so it has to leave this one alone)
			const { readFile, stat } = await import(/* webpackIgnore: true */ 'node:fs/promises')
			const file = /^file:/i.test(source) ? new URL(source) : source
			// NOTE: Reading a pipe or a device may never end, and a folder is not a file either
			const stats = await stat(file)
			if (!stats.isFile()) throw new Error('it is not a file')
			if (stats.size > MAX_SIZE) throw tooLarge()
			useBytes(limits, stats.size)
			return await readFile(file, { signal: limits.signal })
		}
		return await download(source, limits)
	} catch (ex) {
		// `fetch` hides the useful part (DNS failure, refused connection, etc.) in `cause`
		const error = ex as Error & { cause?: Error }
		throw new Error(`Unable to load media: "${source}" (${error.cause?.message || error.message || String(ex)})`)
	}
}

async function toBytes (content: unknown): Promise<Uint8Array> {
	if (content instanceof Uint8Array) return content
	if (content instanceof ArrayBuffer) return new Uint8Array(content)
	if (typeof Blob !== 'undefined' && content instanceof Blob) return new Uint8Array(await content.arrayBuffer())
	const data = typeof content === 'string' ? dataUrlToBytes(content) : undefined
	if (data) return data
	// NOTE: Text is not repeated here, as it could be the content of a file
	const kind = typeof content === 'string' ? 'text which is not a data URL (to use text as an SVG image, return `new TextEncoder().encode(text)`)' : content === null || typeof content !== 'object' ? describe(content) : `an object of type ${Object.prototype.toString.call(content).slice(8, -1)}`
	throw new Error(`\`loadMedia\` should return a Uint8Array, ArrayBuffer, Blob or data URL, not ${kind}`)
}

async function download (url: string, limits: Limits): Promise<Uint8Array> {
	const controller = new AbortController()
	let timer: ReturnType<typeof setTimeout> | undefined
	let isIdle = false
	const restartTimer = (): void => {
		clearTimeout(timer)
		timer = setTimeout(() => {
			isIdle = true
			controller.abort()
		}, IDLE_TIMEOUT)
	}
	// Another file of the presentation could not be used, so there is no need for this one
	const stop = (): void => controller.abort()
	limits.signal.addEventListener('abort', stop)

	try {
		if (limits.signal.aborted) stop()
		restartTimer()
		const res = await fetch(url, { signal: controller.signal })
		if (!res.ok) throw new Error(`HTTP ${res.status} ${res.statusText}`.trim())
		if (Number(res.headers?.get('content-length')) > MAX_SIZE) throw tooLarge()

		const reader = res.body?.getReader?.()
		if (!reader) {
			const bytes = new Uint8Array(await res.arrayBuffer())
			if (bytes.length > MAX_SIZE) throw tooLarge()
			useBytes(limits, bytes.length)
			return bytes
		}
		const chunks: Uint8Array[] = []
		let size = 0
		for (;;) {
			restartTimer()
			const { done, value } = await reader.read()
			if (done) break
			size += value.length
			if (size > MAX_SIZE) throw tooLarge()
			useBytes(limits, value.length)
			chunks.push(value)
		}
		const bytes = new Uint8Array(size)
		let offset = 0
		for (const chunk of chunks) {
			bytes.set(chunk, offset)
			offset += chunk.length
		}
		return bytes
	} catch (ex) {
		// Nothing more is needed of a download which has failed
		controller.abort()
		if (isIdle) throw new Error(`no data for ${IDLE_TIMEOUT / 1000} seconds`)
		throw ex
	} finally {
		clearTimeout(timer)
		limits.signal.removeEventListener('abort', stop)
	}
}

function base64ToBytes (base64: string): Uint8Array {
	if (typeof Buffer !== 'undefined') return Buffer.from(base64, 'base64')
	const binary = atob(base64)
	const bytes = new Uint8Array(binary.length)
	for (let idx = 0; idx < binary.length; idx++) bytes[idx] = binary.charCodeAt(idx)
	return bytes
}

/** Create the PNG that is shown by apps without support for SVG */
async function createSvgFallback (media: MediaSource, bytes: Uint8Array, info: ImageInfo): Promise<Uint8Array> {
	if (isNodeRuntime() || typeof document === 'undefined') return base64ToBytes(SVG_PLACEHOLDER.slice(SVG_PLACEHOLDER.indexOf(',') + 1))

	const url = URL.createObjectURL(new Blob([bytes as BlobPart], { type: 'image/svg+xml' }))
	try {
		const image = new Image()
		await new Promise((resolve, reject) => {
			image.onload = resolve
			image.onerror = () => reject(new Error('the image could not be decoded'))
			image.src = url
		})
		// SVG images are sharp at any size, so make small ones larger
		const [width, height] = [info.width || image.width || 300, info.height || image.height || 150]
		const scale = Math.max(1, Math.min(8, 1200 / Math.max(width, height)))
		const canvas = document.createElement('canvas')
		canvas.width = Math.min(4096, Math.round(width * scale))
		canvas.height = Math.min(4096, Math.round(height * scale))
		canvas.getContext('2d')?.drawImage(image, 0, 0, canvas.width, canvas.height)
		const png = canvas.toDataURL('image/png')
		return base64ToBytes(png.slice(png.indexOf(',') + 1))
	} catch (ex) {
		throw new Error(`Unable to create the preview of SVG image: "${getName(media.source)}" (${(ex as Error).message})`)
	} finally {
		URL.revokeObjectURL(url)
	}
}
