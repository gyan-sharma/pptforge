/** Loaded with `node --import`: lets scripts import 'pptforge' from anywhere (Node.js 20.6 or later) */
import * as module from 'node:module'
import { resolveSync } from './resolve-hooks.mjs'

if (typeof module.registerHooks === 'function') module.registerHooks({ resolve: resolveSync })
else module.register('./resolve-hooks.mjs', import.meta.url)
