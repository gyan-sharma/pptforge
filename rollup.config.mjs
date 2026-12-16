import { readFileSync, writeFileSync } from 'node:fs'
import commonjs from '@rollup/plugin-commonjs'
import json from '@rollup/plugin-json'
import resolve from '@rollup/plugin-node-resolve'
import terser from '@rollup/plugin-terser'
import typescript from '@rollup/plugin-typescript'

const pkg = JSON.parse(readFileSync(new URL('./package.json', import.meta.url), 'utf8'))
const banner = `/*! PPTForge ${pkg.version} | MIT License | https://github.com/gyan-sharma/pptforge */`
const input = 'src/pptforge.ts'
const nodeBuiltins = /^node:/

/** The same type definitions serve both module systems, but TypeScript needs a file for each */
const copyTypes = {
	name: 'copy-types',
	writeBundle () {
		const types = readFileSync('types/index.d.ts', 'utf8')
		writeFileSync('types/index.d.mts', types)
		// CommonJS modules are the class itself: `const PPTForge = require('pptforge')`
		writeFileSync('types/index.d.cts', types.replace('export default PPTForge', 'export = PPTForge'))
	},
}

export default [
	// Node.js and bundlers (JSZip is installed as a dependency)
	{
		input,
		external: [nodeBuiltins, ...Object.keys(pkg.dependencies)],
		plugins: [json(), typescript({ noEmitOnError: true }), copyTypes],
		output: [
			{ file: 'dist/pptforge.mjs', format: 'es', banner },
			{
				file: 'dist/pptforge.cjs',
				format: 'cjs',
				exports: 'default',
				interop: 'auto',
				banner,
				// Support `require('pptforge').default` as well, which is what transpiled ES modules use
				outro: 'PPTForge.default = PPTForge;',
			},
		],
	},
	// <script> tag (includes JSZip)
	{
		input,
		external: [nodeBuiltins],
		plugins: [resolve({ browser: true }), commonjs(), json(), typescript({ noEmitOnError: true }), terser({ format: { comments: /^!|@license|JSZip v/ } })],
		output: { file: 'dist/pptforge.min.js', format: 'iife', name: 'PPTForge', banner },
	},
]
