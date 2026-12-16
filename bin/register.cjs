/* eslint-disable @typescript-eslint/no-require-imports, no-undef -- a CommonJS file, as it has to be for `node --require` */
/** Loaded with `node --require`: lets CommonJS scripts `require('pptforge')` from anywhere. Works in every version of Node.js */
const Module = require('node:module')
const path = require('node:path')

const original = Module._resolveFilename
Module._resolveFilename = function (request, ...rest) {
	try {
		return original.call(this, request, ...rest)
	} catch (error) {
		if (request === 'pptforge') return path.resolve(__dirname, '../dist/pptforge.cjs')
		throw error
	}
}
