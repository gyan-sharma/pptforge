import assert from 'node:assert/strict'
import { spawnSync } from 'node:child_process'
import { existsSync } from 'node:fs'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import path from 'node:path'
import { describe, it } from 'node:test'
import { fileURLToPath } from 'node:url'

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..')
const run = (args, options = {}) => spawnSync(process.execPath, [path.join(root, 'bin/pptforge.mjs'), ...args], { encoding: 'utf8', ...options })
const tools = ['soffice', 'libreoffice', 'pdftoppm'].map((name) => spawnSync('which', [name]).status === 0)
const hasPreviewTools = tools[0] && tools[2]
const [major, minor] = process.versions.node.split('.').map(Number)

describe('command line', () => {
	it('prints what it can do, and fails for what it cannot', () => {
		assert.match(run([]).stdout, /npx pptforge build/)
		const unknown = run(['explode'])
		assert.equal(unknown.status, 1)
		assert.match(unknown.stderr, /npx pptforge preview/)
	})

	it('prints help and its version', () => {
		const help = run(['--help'])
		assert.equal(help.status, 0)
		assert.match(help.stdout, /npx pptforge build/)
		const version = run(['--version'])
		assert.equal(version.status, 0)
		assert.match(version.stdout, /^\d+\.\d+\.\d+\n$/)
	})

	it('gives a script all of its arguments, flags too', async () => {
		const dir = await mkdtemp(path.join(tmpdir(), 'build-'))
		await writeFile(path.join(dir, 'args.cjs'), 'console.log(JSON.stringify(process.argv.slice(2)))\n')
		const result = run(['build', path.join(dir, 'args.cjs'), 'a', '--out', 'x.pptx', '--force', 'b'], { cwd: dir })
		assert.equal(result.status, 0, result.stderr)
		assert.deepEqual(JSON.parse(result.stdout), ['a', '--out', 'x.pptx', '--force', 'b'])
	})

	it('explains a brand folder which is missing or broken, without a stack trace', async () => {
		const dir = await mkdtemp(path.join(tmpdir(), 'brand-'))
		const missing = run(['brand-check', path.join(dir, 'nothere')])
		assert.equal(missing.status, 1)
		assert.match(missing.stderr, /does not exist/)
		assert.doesNotMatch(missing.stderr, /\n\s+at /)
		await writeFile(path.join(dir, 'brand.json'), '{')
		assert.match(run(['brand-check', dir]).stderr, /not valid JSON/)
		await writeFile(path.join(dir, 'brand.json'), '{"name":"x","logos":{}}')
		const noColors = run(['brand-check', dir])
		assert.equal(noColors.status, 1)
		assert.match(noColors.stderr, /has no "colors"/)
		await writeFile(path.join(dir, 'brand.json'), JSON.stringify({ name: 'x', colors: { ink: '#111111', background: 'FFFFFF' }, textPairs: [['ink', 'background']], logos: { aspect: 4 } }))
		const badHex = run(['brand-check', dir])
		assert.equal(badHex.status, 1)
		assert.doesNotMatch(badHex.stdout + badHex.stderr, /NaN/)
	})

	it('builds a script which imports pptforge from a folder where it is not installed', { skip: major < 20 || (major === 20 && minor < 6) }, async () => {
		const dir = await mkdtemp(path.join(tmpdir(), 'build-'))
		await writeFile(path.join(dir, 'deck.mjs'), "import PPTForge from 'pptforge'\nconst pptx = new PPTForge()\npptx.addSlide({ title: 'Hi' })\nawait pptx.writeFile({ fileName: process.argv[2] })\n")
		const result = run(['build', path.join(dir, 'deck.mjs'), path.join(dir, 'out.pptx')], { cwd: dir })
		assert.equal(result.status, 0, result.stderr)
		assert.ok(existsSync(path.join(dir, 'out.pptx')))
		assert.equal(run(['build', path.join(dir, 'missing.mjs')]).status, 1)
	})

	it('builds a CommonJS script which requires pptforge from a folder where it is not installed', async () => {
		const dir = await mkdtemp(path.join(tmpdir(), 'build-'))
		await writeFile(path.join(dir, 'deck.cjs'), "const PPTForge = require('pptforge')\nconst pptx = new PPTForge()\npptx.addSlide({ title: 'Hi' })\npptx.writeFile({ fileName: process.argv[2] }).then(() => console.log('done'))\n")
		const result = run(['build', path.join(dir, 'deck.cjs'), path.join(dir, 'out.pptx')], { cwd: dir })
		assert.equal(result.status, 0, result.stderr)
		assert.ok(existsSync(path.join(dir, 'out.pptx')))
	})

	it('copies the skill, and does not replace one without --force', async () => {
		const target = path.join(await mkdtemp(path.join(tmpdir(), 'skill-')), 'skills/pptforge')
		assert.equal(run(['skill', target]).status, 0)
		assert.ok(existsSync(path.join(target, 'SKILL.md')))
		const again = run(['skill', target])
		assert.equal(again.status, 1)
		assert.match(again.stderr, /--force/)
		assert.equal(run(['skill', target, '--force']).status, 0)
	})

	it('says what to install when it cannot make a preview', async () => {
		const dir = await mkdtemp(path.join(tmpdir(), 'preview-'))
		await writeFile(path.join(dir, 'a.pptx'), 'not a presentation')
		assert.equal(run(['preview', path.join(dir, 'missing.pptx')]).status, 1)
		const result = run(['preview', path.join(dir, 'a.pptx')], { env: { ...process.env, PATH: '' } })
		if (!existsSync('/Applications/LibreOffice.app/Contents/MacOS/soffice')) {
			assert.equal(result.status, 1)
			assert.match(result.stderr, /LibreOffice was not found/)
		}
	})

	it('makes a PNG of each slide', { skip: !hasPreviewTools }, async () => {
		const dir = await mkdtemp(path.join(tmpdir(), 'preview-'))
		await writeFile(path.join(dir, 'deck.mjs'), "import PPTForge from 'pptforge'\nconst pptx = new PPTForge()\npptx.addSlide({ title: 'One' })\npptx.addSlide({ title: 'Two' })\nawait pptx.writeFile({ fileName: process.argv[2] })\n")
		assert.equal(run(['build', path.join(dir, 'deck.mjs'), path.join(dir, 'deck.pptx')]).status, 0)
		const result = run(['preview', path.join(dir, 'deck.pptx'), path.join(dir, 'png')])
		assert.equal(result.status, 0, result.stderr)
		assert.match(result.stdout, /2 slides/)
		assert.ok(existsSync(path.join(dir, 'png/slide-2.png')))
	})
})
