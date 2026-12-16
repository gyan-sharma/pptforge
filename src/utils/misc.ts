export function isNodeRuntime (): boolean {
	return typeof process !== 'undefined' && !!process.versions?.node && process.release?.name === 'node'
}

/** Whether an object has a property itself, as opposed to inheriting it (like `constructor` and `toString`) */
export const hasOwn = (object: object, key: PropertyKey): boolean => Object.prototype.hasOwnProperty.call(object, key)

/** Objects written as `{ … }`, including those without a prototype and those of another window or `vm` context */
export function isPlainObject (value: unknown): value is Record<string, unknown> {
	if (value === null || typeof value !== 'object' || Array.isArray(value)) return false
	const proto = Object.getPrototypeOf(value) as object | null
	return proto === null || proto === Object.prototype || (Object.getPrototypeOf(proto) === null && proto.constructor?.name === 'Object')
}

/** Options never need to be nested deeper than this, so anything beyond refers to itself */
const MAX_DEPTH = 40

/** Copy plain objects and arrays at any depth, so options shared between calls are never modified */
export function clone<T> (value: T, depth = 0): T {
	if (depth > MAX_DEPTH) throw new Error('Options are nested too deep: an object probably contains itself')
	if (Array.isArray(value)) return value.map(item => clone(item, depth + 1)) as T
	if (isPlainObject(value)) return Object.fromEntries(Object.entries(value).map(([key, item]) => [key, clone(item, depth + 1)])) as T
	return value
}

/** Combine options: the ones of a child override those of its parent, unless they are missing */
export function inherit<T extends object> (parent: T, child: T): T {
	const result = { ...parent }
	for (const key in child) if (child[key] !== undefined && child[key] !== null) result[key] = child[key]
	return result
}

/** A short and stable id, for things which need one that stays the same when the presentation is exported again */
export function hashText (text: string, seed = 0x811c9dc5): number {
	let hash = seed
	for (let idx = 0; idx < text.length; idx++) hash = Math.imul(hash ^ text.charCodeAt(idx), 0x01000193)
	return hash >>> 0
}

/** Create an id in the format of a UUID from text. The same text always results in the same id */
export function toUuid (text: string): string {
	const hex = [0x811c9dc5, 0x1234567, 0x9e3779b9, 0x85ebca6b].map(seed => hashText(text, seed).toString(16).padStart(8, '0')).join('').toUpperCase()
	return `${hex.slice(0, 8)}-${hex.slice(8, 12)}-4${hex.slice(13, 16)}-A${hex.slice(17, 20)}-${hex.slice(20, 32)}`
}

// Messages ==========================================================================================

/** Show a value in a message: on one line, not too long, and with quotes around text */
export function describe (value: unknown): string {
	let text: string
	try {
		text = (typeof value === 'string' || (typeof value === 'object' && value !== null) ? JSON.stringify(value) : undefined) ?? String(value)
	} catch {
		text = Object.prototype.toString.call(value)
	}
	return text.length > 80 ? `${text.slice(0, 77)}...` : text
}

export type WarningHandler = (message: string) => void

let warningHandler: WarningHandler | undefined
/** Where the warnings of the task at hand go, when that is not `warningHandler`: `'console'` stands for no handler at all */
let pin: WarningHandler | 'console' | undefined
/** Presentations can have a handler of their own. Their slides and slide masters are known by their labels */
const owners = new WeakMap<() => string, () => WarningHandler | null>()
/** What is being worked on, such as a slide and one of its objects. Functions are only called when there is something to say */
type Label = string | (() => string)
const scope: Label[] = []
const getScope = (): string => scope.map(label => (typeof label === 'function' ? label() : label)).join(', ')
const located = new WeakSet<Error>()

export const getWarningHandler = (): WarningHandler | undefined => warningHandler

/** @returns the handler, or `null` for none */
export function toWarningHandler (handler: unknown): WarningHandler | null {
	if (handler !== undefined && handler !== null && typeof handler !== 'function') throw new Error('`onWarning` should be a function, or `null` to write warnings to the console')
	return (handler as WarningHandler | null | undefined) ?? null
}

export function setWarningHandler (handler: WarningHandler | null | undefined): void {
	warningHandler = toWarningHandler(handler) ?? undefined
}

/** Send the warnings of everything with this label to the handler of its presentation, when it has one */
export function setWarningOwner (label: () => string, getHandler: () => WarningHandler | null): void {
	owners.set(label, getHandler)
}

/**
 * Run a task whose warnings go to this handler, whatever the handler of all presentations is (or becomes while a file is created)
 * @param handler - `'console'` for none. Nothing changes without one
 */
export function pinned<T> (handler: WarningHandler | 'console' | null | undefined, task: () => T): T {
	if (!handler) return task()
	const before = pin
	pin = handler
	try {
		return task()
	} finally {
		pin = before
	}
}

/** Warnings of the task at hand, as the same mistake tends to be found more than once (by every cell of a table, for example) */
const reported = new Set<string>()

let isMuted = false

/** Run a task without its warnings: for estimates of what is reported in full when it is added or created */
export function muted<T> (task: () => T): T {
	const before = isMuted
	isMuted = true
	try {
		return task()
	} finally {
		isMuted = before
	}
}

/** Report something which was ignored or corrected */
export function warn (message: string): void {
	if (isMuted) return
	// Messages repeat names from the input, which should not be able to start a line of their own in a log
	const text = (scope.length > 0 ? `${getScope()}: ${message}` : message).replace(/\p{Cc}+/gu, ' ')
	if (scope.length > 0) {
		if (reported.has(text)) return
		reported.add(text)
	}
	const handler = pin === undefined ? warningHandler : pin === 'console' ? undefined : pin
	if (!handler) {
		console.warn(text)
		return
	}
	try {
		handler(text)
	} catch (ex) {
		// A handler which stops at the first warning: its message says where the problem is already
		if (ex instanceof Error) located.add(ex)
		throw ex
	}
}

/** Run a task, and add to its warnings and errors what they are about. EX: `Slide 2, "Chart 1": …` */
export function within<T> (label: Label, task: () => T): T {
	// A task which is part of another one with the same label has nothing to add
	if (scope[scope.length - 1] === label) return task()
	const own = typeof label === 'function' ? owners.get(label)?.() : undefined
	if (own && pin !== own) return pinned(own, () => within(label, task))
	scope.push(label)
	try {
		return task()
	} catch (ex) {
		// The innermost task knows the whole path, so the ones around it leave the message alone
		if (ex instanceof Error && !located.has(ex)) {
			const message = `${getScope()}: ${ex.message}`
			// NOTE: Node.js prints the stack, which holds a copy of the message
			// IMPORTANT: The message can hold text of the caller, in which `$&` and the like should stay what they are
			try {
				if (ex.stack?.includes(ex.message)) ex.stack = ex.stack.replace(ex.message, () => message)
				ex.message = message
			} catch { /* An error which cannot be changed is passed on as it is */ }
			located.add(ex)
		}
		throw ex
	} finally {
		scope.pop()
		if (scope.length === 0) reported.clear()
	}
}

/** Keep `within()` from adding to the message of this error, for the ones which already say where they come from */
export function keepMessage<T extends Error> (error: T): T {
	located.add(error)
	return error
}

/** Names for in a message: the first ones, as a list of thousands helps nobody */
export function listNames (names: string[], most = 10): string {
	const shown = names.slice(0, most).map(name => (name.length > 80 ? `${name.slice(0, 77)}...` : name))
	return shown.join(', ') + (names.length > most ? ` and ${names.length - most} more` : '')
}

/**
 * Find the name which was probably meant
 * @returns `undefined` when none of the names is similar enough to be a typo
 */
export function closest (name: string, names: Iterable<string>): string | undefined {
	const target = name.toLowerCase()
	let best: string | undefined
	let bestDistance = Math.max(1, Math.floor(name.length / 3)) + 1
	for (const candidate of names) {
		const other = candidate.toLowerCase()
		if (other === target) return candidate
		if (Math.abs(other.length - target.length) >= bestDistance) continue
		const distance = editDistance(target, other, bestDistance)
		if (distance < bestDistance) [best, bestDistance] = [candidate, distance]
	}
	if (best !== undefined || target.length < 3) return best
	// The start of a name is a hint too, when there is only one name which starts like that. EX: `master` for `masterName`
	let match: string | undefined
	let count = 0
	for (const candidate of names) {
		if (!candidate.toLowerCase().startsWith(target)) continue
		match = candidate
		count++
	}
	return count === 1 ? match : undefined
}

/** Number of characters to add, remove or replace to get from one text to another (which stops counting at `limit`) */
function editDistance (a: string, b: string, limit: number): number {
	let previous = Array.from({ length: b.length + 1 }, (_, idx) => idx)
	for (let row = 1; row <= a.length; row++) {
		const current = [row]
		let lowest = row
		for (let col = 1; col <= b.length; col++) {
			current[col] = Math.min(previous[col] + 1, current[col - 1] + 1, previous[col - 1] + (a[row - 1] === b[col - 1] ? 0 : 1))
			lowest = Math.min(lowest, current[col])
		}
		if (lowest >= limit) return limit
		previous = current
	}
	return previous[b.length]
}

// Values of options =================================================================================

/** Use `value` when it is one of the allowed ones, warn about any other, and return the fallback instead */
export function oneOf<const T extends string> (value: unknown, allowed: readonly T[], fallback: T, option: string): T
export function oneOf<const T extends string> (value: unknown, allowed: readonly T[], fallback: undefined, option: string): T | undefined
export function oneOf<const T extends string> (value: unknown, allowed: readonly T[], fallback: T | undefined, option: string): T | undefined {
	if (value === undefined || value === null) return fallback
	if (allowed.includes(value as T)) return value as T
	const hint = typeof value === 'string' ? closest(value, allowed) : undefined
	const action = fallback === undefined ? 'It is ignored' : `Using "${fallback}"`
	warn(`Unknown \`${option}\`: ${describe(value)}. ${action} (${hint ? `did you mean "${hint}"? ` : ''}options: ${allowed.join(', ')})`)
	return fallback
}

/** Limit a number to a range, and use the fallback when there is none */
export function clamp (value: unknown, min: number, max: number, fallback: number): number {
	const number = value === undefined || value === null || value === '' ? NaN : Number(value)
	return Number.isNaN(number) ? fallback : Math.min(max, Math.max(min, number))
}

/**
 * Read a number. Text holding a number is fine too, anything else is reported and replaced by the fallback
 * @param range - smallest and largest value allowed. Values outside are moved to the nearest one, which is reported as well
 */
export function toNumber (value: unknown, option: string, range: readonly [min: number, max: number], fallback: number): number
export function toNumber (value: unknown, option: string, range?: readonly [min: number, max: number], fallback?: number): number | undefined
export function toNumber (value: unknown, option: string, [min, max]: readonly [number, number] = [-1e9, 1e9], fallback?: number): number | undefined {
	if (value === undefined || value === null) return fallback
	const number = typeof value === 'number' ? value : typeof value === 'string' && value.trim() !== '' ? Number(value) : NaN
	if (!Number.isFinite(number)) {
		warn(`Invalid \`${option}\`: ${describe(value)}. It should be a number${fallback === undefined ? ', so it is ignored' : `: using ${fallback}`}`)
		return fallback
	}
	if (number < min || number > max) {
		const limited = Math.min(max, Math.max(min, number))
		// Limits which only exist to keep numbers sane are not worth mentioning
		const range = max >= 1e9 ? (min <= -1e9 ? 'a smaller number' : `${min} or more`) : min <= -1e9 ? `${max} or less` : `${min} to ${max}`
		warn(`\`${option}\` should be ${range}: using ${limited} instead of ${number}`)
		return limited
	}
	return number
}

/** Read an on/off option. Everything but `undefined` and `null` is either on or off, as files cannot hold anything else */
export const toBoolean = (value: unknown): boolean | undefined => (value === undefined || value === null ? undefined : !!value && value !== 'false')
