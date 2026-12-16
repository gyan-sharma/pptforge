/** Module hooks: `import 'pptforge'` in a script resolves to this package, also in a folder where it is not installed */
import { dirname, resolve as resolvePath } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'

const ENTRY = pathToFileURL(resolvePath(dirname(fileURLToPath(import.meta.url)), '../dist/pptforge.mjs')).href

/** Used with `module.register()` (asynchronous hooks, Node.js 20.6 and later) */
export async function resolve (specifier, context, next) {
	if (specifier !== 'pptforge') return next(specifier, context)
	try { return await next(specifier, context) } catch { return { url: ENTRY, shortCircuit: true } }
}

/** Used with `module.registerHooks()` (synchronous hooks, which newer versions prefer) */
export function resolveSync (specifier, context, next) {
	if (specifier !== 'pptforge') return next(specifier, context)
	try { return next(specifier, context) } catch { return { url: ENTRY, shortCircuit: true } }
}
