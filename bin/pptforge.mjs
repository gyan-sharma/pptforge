#!/usr/bin/env node
/**
 * Command line helper.
 *   npx pptforge build <script.mjs> [args]   run a deck script (.mjs or .cjs), also where pptforge is not installed
 *   npx pptforge preview <deck.pptx> [dir]   turn every slide into a PNG with LibreOffice, to look at (--dpi 80, --fonts <folder>)
 *   npx pptforge init [folder]               copy the brand folder into your project (default: ./brand), to fill in with your own brand
 *   npx pptforge brand-check [folder]        check brand.json: hex colors, logo files, contrast of every text pair
 *   npx pptforge skill [folder] [--force]    copy the agent skill (default: ./.claude/skills/pptforge)
 *   npx pptforge --help | --version
 */
import { cpSync, existsSync, mkdirSync, readdirSync, readFileSync, rmSync } from 'node:fs'
import { spawnSync } from 'node:child_process'
import { tmpdir } from 'node:os'
import { basename, dirname, join, resolve } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const [command, ...rest] = process.argv.slice(2)
const flags = new Map()
const args = []
// What follows the script of `build` belongs to that script, flags too
for (let idx = 0; idx < (command === 'build' ? 0 : rest.length); idx++) {
	if (rest[idx].startsWith('--')) flags.set(rest[idx], ['--force'].includes(rest[idx]) ? true : rest[++idx])
	else args.push(rest[idx])
}
const fail = (message) => { console.error(message); process.exit(1) }
const USAGE = `Usage:
  npx pptforge build <script.mjs> [args]   run a deck script, also where pptforge is not installed
  npx pptforge preview <deck.pptx> [dir]   one PNG for each slide, made with LibreOffice (--dpi 80, --fonts <folder>)
  npx pptforge init [folder]               copy the dummy brand folder into your project
  npx pptforge brand-check [folder]        check the colors, logos and contrast in brand.json
  npx pptforge skill [folder] [--force]    copy the skill for AI agents into your project
  npx pptforge --version                   print the version`

const which = (name) => {
	const result = spawnSync(process.platform === 'win32' ? 'where' : 'which', [name], { encoding: 'utf8' })
	return result.status === 0 ? result.stdout.split('\n')[0].trim() : undefined
}

if (command === '--help' || command === '-h' || command === 'help') {
	console.log(USAGE)
} else if (command === '--version' || command === '-v') {
	console.log(JSON.parse(readFileSync(resolve(root, 'package.json'), 'utf8')).version)
} else if (command === 'init') {
	const target = resolve(args[0] ?? 'brand')
	if (existsSync(target)) fail(`${target} exists already. Nothing was copied, so your brand is safe. Choose another folder: npx pptforge init <folder>`)
	cpSync(resolve(root, 'brand'), target, { recursive: true })
	const name = args[0] ?? 'brand'
	console.log(`Copied the dummy brand to ${target}\n\nNext:\n  1. Put your logos in ${resolve(target, 'logos')} and point brand.json at them\n  2. Set your colors and fonts in brand.json\n  3. npx pptforge brand-check ${name}\n  4. In your decks: import { loadBrand, applyBrand } from './${name}/brand.mjs'\n\nAgents: read ${name}/README.md and never type a color in a deck.`)
} else if (command === 'brand-check') {
	const result = spawnSync(process.execPath, [resolve(root, 'brand/check.mjs'), resolve(args[0] ?? 'brand')], { stdio: 'inherit' })
	process.exit(result.status ?? 1)
} else if (command === 'skill') {
	const target = resolve(args[0] ?? '.claude/skills', args[0] ? '' : 'pptforge')
	if (existsSync(target) && !flags.get('--force')) fail(`${target} exists already. Use --force to replace it with this version of the skill`)
	mkdirSync(dirname(target), { recursive: true })
	cpSync(resolve(root, 'skills/pptforge'), target, { recursive: true })
	console.log(`Copied the skill to ${target}\nAgents which read skills from that folder now know how to make presentations with PPTForge. For agents without skills, add this to AGENTS.md:\n\n  Create PowerPoint files with the npm package pptforge. Read ${join(target, 'SKILL.md')} before you start.`)
} else if (command === 'build') {
	const [script, ...scriptArgs] = rest
	if (!script) fail('Usage: npx pptforge build <script.mjs> [args]')
	if (!existsSync(script)) fail(`${resolve(script)} does not exist`)
	const [major, minor] = process.versions.node.split('.').map(Number)
	// NOTE: `require('pptforge')` works in every version. `import 'pptforge'` needs module hooks, from Node.js 20.6
	const hooks = major > 20 || (major === 20 && minor >= 6) ? ['--import', pathToFileURL(resolve(root, 'bin/register.mjs')).href] : []
	if (hooks.length === 0) console.error('Node.js 20.6 or later lets ES module scripts import pptforge from anywhere. This version supports `require` only; `import` needs `npm install pptforge`.')
	const result = spawnSync(process.execPath, ['--require', resolve(root, 'bin/register.cjs'), ...hooks, resolve(script), ...scriptArgs], { stdio: 'inherit' })
	process.exit(result.status ?? 1)
} else if (command === 'preview') {
	const [deck, folder] = args
	if (!deck) fail('Usage: npx pptforge preview <deck.pptx> [dir]')
	if (!existsSync(deck)) fail(`${resolve(deck)} does not exist`)
	const office = ['soffice', 'libreoffice'].map(which).find(Boolean)
		?? ['/Applications/LibreOffice.app/Contents/MacOS/soffice', 'C:\\Program Files\\LibreOffice\\program\\soffice.exe'].find(existsSync)
	const rasterizer = which('pdftoppm')
	if (!office) fail('LibreOffice was not found. Install it (macOS: `brew install --cask libreoffice`, Debian or Ubuntu: `sudo apt install libreoffice-impress`), then run this again')
	if (!rasterizer) fail('pdftoppm was not found. Install Poppler (macOS: `brew install poppler`, Debian or Ubuntu: `sudo apt install poppler-utils`), then run this again')
	const fonts = flags.get('--fonts')
	if (fonts !== undefined && !existsSync(resolve(String(fonts)))) fail(`The folder for --fonts, ${resolve(String(fonts))}, does not exist`)
	const out = resolve(folder ?? `${basename(deck, '.pptx')}-preview`)
	mkdirSync(out, { recursive: true })
	// Pictures of an earlier run, which may have had more slides
	for (const name of readdirSync(out)) if (/^slide-\d+\.png$/.test(name)) rmSync(join(out, name))
	// A private profile, so that fonts can be added to it without installing them: LibreOffice does not see every font which the computer has
	const profile = join(tmpdir(), `pptforge-preview-${process.pid}`)
	process.on('exit', () => rmSync(profile, { recursive: true, force: true }))
	if (fonts !== undefined) cpSync(resolve(String(fonts)), join(profile, 'user/fonts'), { recursive: true })
	const converted = spawnSync(office, [`-env:UserInstallation=${pathToFileUrl(profile)}`, '--headless', '--convert-to', 'pdf', '--outdir', out, resolve(deck)], { encoding: 'utf8' })
	const pdf = join(out, `${basename(deck, '.pptx')}.pdf`)
	if (converted.status !== 0 || !existsSync(pdf)) fail(`LibreOffice could not open the file.\n${converted.stderr ?? ''}`)
	const pages = spawnSync(rasterizer, ['-r', String(flags.get('--dpi') ?? 80), '-png', pdf, join(out, 'slide')], { encoding: 'utf8' })
	if (pages.status !== 0) fail(`pdftoppm failed.\n${pages.stderr}`)
	const images = readdirSync(out).filter((name) => /^slide-\d+\.png$/.test(name)).sort()
	console.log(`${images.length} slide${images.length === 1 ? '' : 's'} in ${out}:\n${images.map((name) => `  ${join(out, name)}`).join('\n')}\n\nThis is how LibreOffice draws the file, not PowerPoint. Fonts which it cannot find show as another font: add them with --fonts <folder>.`)
} else {
	console[command ? 'error' : 'log'](USAGE)
	process.exit(command ? 1 : 0)
}

function pathToFileUrl (path) {
	return `file://${path.startsWith('/') ? '' : '/'}${path.replace(/\\/g, '/')}`
}
