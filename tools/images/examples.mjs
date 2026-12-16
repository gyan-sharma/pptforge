/**
 * Creates the pictures of the example presentations in `docs/images/examples/`, which the website and the README show.
 * Needs LibreOffice (`soffice`), `pdftoppm` and `cwebp`, and the fonts of the examples
 *
 * Usage: `node tools/images/examples.mjs` for all of them, or `node tools/images/examples.mjs pitch-deck` for one
 */
import { execFileSync } from 'node:child_process'
import { cpSync, existsSync, mkdirSync, mkdtempSync, readdirSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'
import { DECKS } from '../site/decks.mjs'

const ROOT = fileURLToPath(new URL('../../', import.meta.url))
const OUTPUT = join(ROOT, 'docs/images/examples')
const FONTS = /^(Arial|Georgia|Tahoma|Trebuchet MS|Courier New)( Bold)?( Italic)?\.tt[cf]$/
const [only] = process.argv.slice(2)

const work = mkdtempSync(join(tmpdir(), 'pptforge-'))
try {
	// LibreOffice gets its own settings folder, with the fonts of the examples (on macOS, it does not find all of them itself)
	mkdirSync(join(work, 'profile/user/fonts'), { recursive: true })
	for (const folder of ['/System/Library/Fonts', '/System/Library/Fonts/Supplemental'].filter((item) => existsSync(item))) {
		for (const file of readdirSync(folder).filter((item) => FONTS.test(item))) cpSync(join(folder, file), join(work, 'profile/user/fonts', file))
	}
	mkdirSync(OUTPUT, { recursive: true })
	// The feature tour has its own pictures: see `tools/images/create.mjs`
	for (const { file } of DECKS.filter(({ images, file: name }) => !images && (!only || only === name))) {
		execFileSync(process.execPath, [join(ROOT, `examples/${file}.mjs`)], { stdio: ['ignore', 'ignore', 'inherit'] })
		execFileSync('soffice', [`-env:UserInstallation=${pathToFileURL(join(work, 'profile'))}`, '--headless', '--convert-to', 'pdf', '--outdir', work, join(ROOT, `examples/${file}.pptx`)], { stdio: ['ignore', 'ignore', 'inherit'] })
		// Twice the size, so that the smaller picture has smooth edges
		execFileSync('pdftoppm', ['-r', '192', '-png', join(work, `${file}.pdf`), join(work, file)])
		const pages = readdirSync(work).filter((item) => item.startsWith(`${file}-`) && item.endsWith('.png')).sort()
		for (const page of pages) {
			const number = Number(/-(\d+)\.png$/.exec(page)[1])
			execFileSync('cwebp', ['-quiet', '-preset', 'drawing', '-q', '86', '-sharp_yuv', '-resize', '1280', '720', join(work, page), '-o', join(OUTPUT, `${file}-${number}.webp`)])
		}
		console.log(`${file}: ${pages.length} pictures`)
	}
} finally {
	rmSync(work, { recursive: true, force: true })
}
