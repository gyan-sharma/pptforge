import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { test } from 'node:test'
import PPTForge from '../dist/pptforge.mjs'
import { exportDeck } from './helpers.mjs'

const README = new URL('../README.md', import.meta.url)

test('the examples in the README guide create a valid presentation', async (t) => {
	t.mock.method(console, 'table', () => {})
	const warnings = []
	PPTForge.onWarning = (message) => warnings.push(message)
	t.after(() => { PPTForge.onWarning = null })
	const markdown = (await readFile(README, 'utf8')).replace(/\r\n/g, '\n')
	// Examples that need a browser, a server or files are marked with `<!-- skip-test -->`
	const blocks = [...markdown.matchAll(/(<!-- skip-test -->\n)?```js\n([\s\S]*?)\n```/g)]
		.filter(([, skip, code]) => !skip && !code.startsWith('import '))
		.map(([, , code]) => code)
	assert.ok(blocks.length >= 10, `only ${blocks.length} examples found`)

	const pptx = new Function('PPTForge', `${blocks.join('\n;\n')}\nreturn pptx`)(PPTForge)
	await exportDeck(pptx)
	assert.ok(pptx.slides.length > 5)
	assert.deepEqual(warnings, [])
	// The example of the layout check has the problems which it explains
	const draft = pptx.slides.findIndex((slide) => slide.title === 'Draft') + 1
	assert.deepEqual(pptx.checkLayout().filter(({ slide }) => slide === draft).map(({ severity, rule, object }) => `${severity} ${rule} ${object}`), ['warning text-overflow Text 1', 'warning off-slide Chart 1'])
})

// These examples are complete scripts
for (const [file, run] of [
	['skills/pptforge/SKILL.md', ''],
	['docs/ai-agents.md', 'await createDeck(JSON.parse(json)).writeFile({})'],
]) {
	test(`the example in ${file} creates a valid and accessible presentation`, async (t) => {
		t.mock.method(console, 'table', () => {})
		const warn = t.mock.method(console, 'warn', () => {})
		// The examples may choose what happens with warnings
		t.after(() => { PPTForge.onWarning = null })
		const markdown = (await readFile(new URL(`../${file}`, import.meta.url), 'utf8')).replace(/\r\n/g, '\n')
		const code = /```js\n([\s\S]*?)\n```/.exec(markdown)[1].replace(/^import .*$/m, '').replace('export function', 'function')
		const json = /```json\n([\s\S]*?)\n```/.exec(markdown)?.[1]

		const decks = []
		class Deck extends PPTForge {
			async writeFile () { decks.push(this) }
		}
		const AsyncFunction = (async () => {}).constructor
		await new AsyncFunction('PPTForge', 'json', `${code}\n${run}`)(Deck, json)
		assert.equal(decks.length, 1)
		await exportDeck(decks[0])
		assert.deepEqual(decks[0].checkAccessibility(), [])
		assert.deepEqual(decks[0].checkLayout(), [])
		assert.equal(warn.mock.callCount(), 0)
	})
}
