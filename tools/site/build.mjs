/**
 * Creates the website in `_site/`. Its examples and answers come from the documentation, so there is only one version of them.
 * Also creates what search engines and language models read: structured data, `sitemap.xml`, `robots.txt`, `llms.txt` and `llms-full.txt`
 * Usage: `npm run site`
 */
import { execFileSync } from 'node:child_process'
import { cp, mkdir, readFile, rm, writeFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { ICONS } from '../../examples/icons.mjs'
import { DECKS } from './decks.mjs'
import { escape, section, slugify, toHtml as markdownToHtml } from './markdown.mjs'
import { PAGES } from './pages.mjs'

const ROOT = new URL('../../', import.meta.url)
const URL_REPO = 'https://github.com/gyan-sharma/pptforge'
const URL_SITE = 'https://gyan-sharma.github.io/pptforge/'
/** The day of this build, for `lastmod` in the sitemap and `dateModified` in the structured data */
const TODAY = new Date().toISOString().slice(0, 10)
const read = async (file) => (await readFile(new URL(file, ROOT), 'utf8')).replace(/\r\n/g, '\n')

/** Where each part of the documentation is on the website: a whole file, or a heading of README.md */
const PAGE_OF_FILE = new Map(PAGES.flatMap(({ slug, sources }) => sources.filter(([, heading]) => !heading).map(([file]) => [file, slug])))
const PAGE_OF_HEADING = new Map(PAGES.flatMap(({ slug, sources }) => sources.filter(([file, heading]) => heading && file === 'README.md').map(([, heading]) => [slugify(heading), slug])))

/**
 * Turns the target of a link in a Markdown file into a URL for the website
 * @param {string} url
 * @param {string} file The Markdown file which has the link
 * @param {string} base How the page reaches the root of the website: '' for the home page, '../' for a guide page
 * @param {Set<string>} [ids] The ids of the headings on the page itself
 */
function resolveLink (url, file, base, ids = new Set()) {
	if (/^[a-z]+:/i.test(url)) return url
	const [target, hash = ''] = url.split('#')
	const path = target ? new URL(target, new URL(file, 'https://repo/')).pathname.slice(1) : file
	if (!target && ids.has(hash)) return `#${hash}`
	if (path.startsWith('docs/images/')) return `${base}images/${path.slice('docs/images/'.length)}`
	if (PAGE_OF_FILE.has(path)) return `${base}${PAGE_OF_FILE.get(path)}/${hash ? `#${hash}` : ''}`
	if (path === 'README.md' && PAGE_OF_HEADING.has(hash)) return `${base}${PAGE_OF_HEADING.get(hash)}/#${hash}`
	return `${URL_REPO}/blob/main/${path}${hash ? `#${hash}` : ''}`
}

/** Only supports what the questions in the README use: code and links */
const toHtml = (markdown) => escape(markdown)
	.replace(/`([^`]+)`/g, '<code>$1</code>')
	.replace(/\[([^\]]+)\]\(([^)]+)\)/g, (_, text, url) => `<a href="${resolveLink(url, 'README.md', '')}">${text}</a>`)
/** Markdown with complete addresses in its links and images, outside of code blocks */
function absoluteLinks (markdown, file) {
	let inCode = false
	return markdown.split('\n').map((line) => {
		if (line.startsWith('```')) inCode = !inCode
		if (inCode) return line
		return line
			.replace(/(\]\()([^)\s]+)(\))/g, (_, open, url, close) => `${open}${new URL(resolveLink(url, file, ''), URL_SITE).href}${close}`)
			.replace(/(<img\b[^>]*\bsrc=")([^"]+)/g, (_, start, url) => `${start}${new URL(resolveLink(url, file, ''), URL_SITE).href}`)
	}).join('\n')
}
/** Markdown whose highest heading is a `##`, under the `#` of the page */
function atLevelTwo (markdown) {
	let inCode = false
	const lines = markdown.split('\n').map((line) => {
		if (line.startsWith('```')) inCode = !inCode
		return { line, heading: inCode ? null : /^(#{1,6}) /.exec(line) }
	})
	const levels = lines.filter(({ heading }) => heading).map(({ heading }) => heading[1].length)
	const shift = levels.length > 0 ? 2 - Math.min(...levels) : 0
	return lines.map(({ line, heading }) => heading ? `${'#'.repeat(Math.max(1, Math.min(6, heading[1].length + shift)))}${line.slice(heading[1].length)}` : line).join('\n')
}
const toText = (markdown) => markdown.replace(/`([^`]+)`/g, '$1').replace(/\[([^\]]+)\]\(([^)]+)\)/g, '$1')

const [page, guide, readme, skill, overview, types, packageJson] = await Promise.all(['tools/site/index.html', 'docs/ai-agents.md', 'README.md', 'skills/pptforge/SKILL.md', 'llms.txt', 'types/index.d.ts', 'package.json'].map(read))
const { version, description } = JSON.parse(packageJson)
const json = /```json\n([\s\S]*?)\n```/.exec(guide)[1]
const createDeck = /```js\n([\s\S]*?)\n```/.exec(guide)[1].replace(/^import .*\n+/, '').replace('export function', 'function')
const questions = /## Questions and answers\n([\s\S]*?)\n## /.exec(readme)[1].split('\n### ').slice(1).map((item) => {
	const [question, ...answer] = item.trim().split(/\n+/)
	return { question, answer }
})
if (questions.length === 0) throw new Error('README.md has no questions')
const answers = questions.map(({ question, answer }) => `<article><h3>${toHtml(question)}</h3>${answer.map((text) => `<p>${toHtml(text)}</p>`).join('')}</article>`).join('\n\t\t\t')

// ---------------------------------------------------------------- Example decks

const gallery = DECKS.map(({ file, title, text, tags, slides, images }) => {
	const pictures = slides.map((slide, idx) => ({ src: images ? `images/${images[idx]}.webp` : `images/examples/${file}-${idx + 1}.webp`, alt: escape(`${title}: ${slide}`) }))
	const [first] = pictures
	return `<article class="deck">
			<div class="about">
				<h3>${escape(title)}</h3>
				<p>${escape(text)}</p>
				<ul class="tags">${tags.map((tag) => `<li>${escape(tag)}</li>`).join('')}</ul>
				<div class="actions">
					<a class="button small" href="examples/${file}.pptx" download>Download .pptx</a>
					<a class="button small quiet" href="${URL_REPO}/blob/main/examples/${file}.mjs">Read the source</a>
				</div>
			</div>
			<div class="viewer">
				<img class="main" src="${first.src}" width="1280" height="720" loading="lazy" alt="${first.alt}">
				<div class="thumbs">${pictures.map(({ src, alt }, idx) => `<button type="button" aria-pressed="${idx === 0}"><img src="${src}" width="1280" height="720" loading="lazy" alt="${alt}"></button>`).join('')}</div>
			</div>
		</article>`
}).join('\n\t\t')

// ---------------------------------------------------------------- Structured data, for search engines and assistants which answer questions

const author = { '@type': 'Person', name: 'gyan-sharma', url: 'https://github.com/gyan-sharma' }
const jsonLd = JSON.stringify({
	'@context': 'https://schema.org',
	'@graph': [
		{ '@type': 'WebSite', '@id': `${URL_SITE}#site`, name: 'PPTForge', alternateName: ['PPT as code', 'PowerPoint as code'], url: URL_SITE },
		{
			'@type': 'SoftwareApplication', '@id': `${URL_SITE}#software`, name: 'PPTForge', description, url: URL_SITE, softwareVersion: version,
			applicationCategory: 'DeveloperApplication', operatingSystem: 'Any: Node.js 18 or later, and web browsers',
			offers: { '@type': 'Offer', price: '0', priceCurrency: 'USD' }, license: 'https://opensource.org/license/mit',
			downloadUrl: 'https://www.npmjs.com/package/pptforge', installUrl: 'https://www.npmjs.com/package/pptforge', image: `${URL_SITE}images/social-preview.png`, author,
			sameAs: [URL_REPO, 'https://www.npmjs.com/package/pptforge'], softwareHelp: { '@type': 'CreativeWork', url: `${URL_SITE}quick-start/` }, dateModified: TODAY,
			featureList: ['PowerPoint as code', 'Native, editable charts and tables', 'Shapes from SVG paths', 'Connectors which stay attached', 'Layout and accessibility checks', 'Skill and llms.txt for AI agents'],
		},
		{ '@type': 'SoftwareSourceCode', name: 'PPTForge', codeRepository: URL_REPO, programmingLanguage: ['JavaScript', 'TypeScript'], runtimePlatform: ['Node.js', 'Web browser'], license: 'https://opensource.org/license/mit', author },
		{
			'@type': 'HowTo', name: 'How to create a PowerPoint file with JavaScript',
			step: [
				{ '@type': 'HowToStep', name: 'Install', text: 'Run: npm install pptforge' },
				{ '@type': 'HowToStep', name: 'Describe the slides', text: 'Create a presentation with new PPTForge(), add slides with addSlide(), and add text, charts, tables and shapes with positions in inches.' },
				{ '@type': 'HowToStep', name: 'Check and save', text: 'Call checkLayout() and checkAccessibility(), then writeFile({ fileName: "deck.pptx" }).' },
			],
		},
		{
			'@type': 'ItemList', name: 'Example presentations made with PPTForge',
			itemListElement: DECKS.map(({ file, title, text }, idx) => ({ '@type': 'ListItem', position: idx + 1, item: { '@type': 'CreativeWork', name: title, description: text, url: `${URL_SITE}examples/${file}.pptx`, encodingFormat: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' } })),
		},
		{ '@type': 'FAQPage', mainEntity: questions.map(({ question, answer }) => ({ '@type': 'Question', name: toText(question), acceptedAnswer: { '@type': 'Answer', text: toText(answer.join(' ')) } })) },
	],
// So that nothing in the text can end the script element
}).replace(/</g, '\\u003c')

// ---------------------------------------------------------------- Page

const icon = (name) => {
	if (!ICONS[name]) throw new Error(`tools/site/index.html uses the icon "${name}", which examples/icons.mjs does not have`)
	return `<svg class="icon" viewBox="0 0 24 24" aria-hidden="true"><path d="${ICONS[name]}"/></svg>`
}
const guides = PAGES.map(({ slug, title, description }) => `<div><h3><a href="${slug}/">${escape(title)}</a></h3><p>${escape(description)}</p></div>`).join('\n\t\t\t')
const values = { json: escape(json), createDeck, answers, gallery, jsonLd, version, guides }
const html = page.replace(/\{\{icon:(\w+)\}\}/g, (_, name) => icon(name)).replace(/\{\{(\w+)\}\}/g, (_, name) => values[name])

const output = new URL('_site/', ROOT)
await rm(output, { recursive: true, force: true })
await mkdir(new URL('examples/', output), { recursive: true })
await writeFile(new URL('index.html', output), html)
await cp(new URL('docs/images/', ROOT), new URL('images/', output), { recursive: true })

// ---------------------------------------------------------------- Guide pages, one question each

const style = /<style>[\s\S]*?<\/style>/.exec(page)[0].replace('</style>', `
		/* Guide pages */
		.doc { display: grid; grid-template-columns: minmax(0, 1fr) 15rem; gap: clamp(2rem, 5vw, 4rem); align-items: start; padding-block: clamp(2.5rem, 6vw, 4.5rem); }
		.doc article { display: grid; gap: 1.1rem; min-width: 0; }
		.doc article h1 { font-size: clamp(2.2rem, 4.6vw, 3.2rem); }
		.doc article h2 { font-size: clamp(1.5rem, 2.6vw, 1.9rem); margin-top: 1.5rem; }
		.doc article h3 { margin-top: 0.75rem; }
		.doc article ul, .doc article ol { margin: 0; padding-left: 1.3rem; display: grid; gap: 0.35rem; }
		.doc article pre { margin: 0; background: var(--code); border: 1px solid var(--line); border-radius: 10px; padding: 0.9rem 1rem; overflow-x: auto; font-size: 0.82rem; line-height: 1.6; }
		.doc article img { border-radius: 10px; border: 1px solid var(--line); }
		.doc .table { overflow-x: auto; }
		.doc table { border-collapse: collapse; width: 100%; font-size: 0.95rem; background: var(--surface); }
		.doc th, .doc td { border: 1px solid var(--line); padding: 0.5rem 0.7rem; text-align: left; vertical-align: top; }
		.doc th { background: var(--code); }
		.doc aside { position: sticky; top: 6rem; display: grid; gap: 0.5rem; font-size: 0.92rem; }
		.doc aside a { color: var(--ink-2); text-decoration: none; }
		.doc aside a:hover, .doc aside a[aria-current] { color: var(--blue); }
		.crumbs { font-size: 0.9rem; color: var(--muted); }
		@media (max-width: 860px) { .doc { grid-template-columns: 1fr; } .doc aside { position: static; } }
	</style>`)
const head = /<head>[\s\S]*?<\/head>/.exec(page)[0]
const nav = /<nav class="nav"[\s\S]*?<\/nav>/.exec(page)[0].replace(/\{\{icon:(\w+)\}\}/g, (_, name) => icon(name)).replace('href="#top"', 'href="../"').replace(/href="#(\w+)"/g, 'href="../#$1"')
const footer = /<footer>[\s\S]*?<\/footer>/.exec(page)[0].replace('{{version}}', version).replace(/href="(llms(-full)?\.txt|compare\/)"/g, 'href="../$1"')
for (const { slug, title, description, intro, sources } of PAGES) {
	const url = `${URL_SITE}${slug}/`
	const markdown = await Promise.all(sources.map(async ([file, heading]) => ({ file, text: heading ? section(await read(file), heading) : await read(file) })))
	// A whole file brings its own title as `#`, which becomes the title of the page
	const ids = new Set(markdown.flatMap(({ text }) => [...text.matchAll(/^#{1,6} (.*)$/gm)].map(([, heading]) => slugify(heading))))
	const parts = markdown.map(({ file, text }) => {
		const body = text.replace(/^# .*\n/, '')
		// The highest heading of each part becomes an h2, under the h1 of the page
		const levels = [...body.matchAll(/^(#{1,6}) /gm)].map(([, marks]) => marks.length)
		const top = levels.length > 0 ? Math.min(...levels) : 2
		return markdownToHtml(body, { link: (target) => resolveLink(target, file, '../', ids), shift: 2 - top })
	})
	const headings = parts.flatMap(({ headings: list }) => list).filter(({ level }) => level === 2)
	const pageLd = JSON.stringify({
		'@context': 'https://schema.org',
		'@graph': [
			{ '@type': 'TechArticle', headline: title, description, url, inLanguage: 'en', dateModified: TODAY, image: `${URL_SITE}images/social-preview.png`, author, publisher: author, isPartOf: { '@id': `${URL_SITE}#site` }, about: { '@id': `${URL_SITE}#software` }, proficiencyLevel: 'Beginner', dependencies: 'Node.js 18 or later, or a web browser' },
			{ '@type': 'BreadcrumbList', itemListElement: [{ '@type': 'ListItem', position: 1, name: 'PPTForge', item: URL_SITE }, { '@type': 'ListItem', position: 2, name: title, item: url }] },
		],
	}).replace(/</g, '\\u003c')
	const pageHead = head
		.replace(/<style>[\s\S]*?<\/style>/, style)
		.replace(/<title>[\s\S]*?<\/title>/, `<title>${escape(title)} | PPTForge</title>`)
		.replace(/(<meta name="description" content=")[^"]*/, `$1${escape(description)}`)
		.replace(/(<link rel="canonical" href=")[^"]*/, `$1${url}`)
		.replace(/(<meta property="og:(?:title)" content=")[^"]*/, `$1${escape(title)}`)
		.replace(/(<meta name="twitter:title" content=")[^"]*/, `$1${escape(title)}`)
		.replace(/(<meta (?:property="og|name="twitter):description" content=")[^"]*/g, `$1${escape(description)}`)
		.replace(/(<meta property="og:url" content=")[^"]*/, `$1${url}`)
		.replace(/(<meta property="og:type" content=")[^"]*/, '$1article')
		.replace(/href="(llms(-full)?\.txt)"/g, 'href="../$1"')
		.replace('</title>', `</title>\n\t<link rel="alternate" type="text/markdown" href="../${slug}.md" title="This page as Markdown">`)
		.replace('{{jsonLd}}', pageLd)
	const others = PAGES.map((other) => `<a href="../${other.slug}/"${other.slug === slug ? ' aria-current="page"' : ''}>${escape(other.title)}</a>`).join('')
	const body = `<!DOCTYPE html>
<html lang="en">
${pageHead}
<body>
${nav}
<main class="wrap doc">
	<article>
		<p class="crumbs"><a href="../">PPTForge</a> / Guides</p>
		<h1>${escape(title)}</h1>
		${intro ? `<p class="lead">${markdownToHtml(intro, { link: (target) => target }).html.replace(/^<p>|<\/p>$/g, '')}</p>` : ''}
		${parts.map(({ html: part }) => part).join('\n')}
		<p><a class="button" href="../#start">Get started</a></p>
	</article>
	<aside aria-label="On this page and other guides">
		${headings.length > 1 ? `<strong>On this page</strong>${headings.map(({ id, text }) => `<a href="#${id}">${escape(text)}</a>`).join('')}<hr>` : ''}
		<strong>Guides</strong>${others}
	</aside>
</main>
${footer}
</body>
</html>
`
	await mkdir(new URL(`${slug}/`, output), { recursive: true })
	await writeFile(new URL(`${slug}/index.html`, output), body)
	// The same page as Markdown, which language models read more easily than HTML. Links are complete addresses, as the file is read on its own
	const text = markdown.map(({ file, text: part }) => atLevelTwo(absoluteLinks(part.replace(/^# .*\n/, '').replace(/<!--[\s\S]*?-->\n?/g, ''), file)).trim()).join('\n\n')
	await writeFile(new URL(`${slug}.md`, output), `# ${title}\n\n${intro ? `${intro}\n\n` : ''}${text}\n\nSource: ${url}. Complete documentation: ${URL_SITE}llms-full.txt\n`)
}

// The presentations people can download are made now, by the same scripts they can read
for (const { file } of DECKS) {
	execFileSync(process.execPath, [fileURLToPath(new URL(`examples/${file}.mjs`, ROOT))], { stdio: ['ignore', 'ignore', 'inherit'] })
	for (const type of ['pptx', 'mjs']) await cp(new URL(`examples/${file}.${type}`, ROOT), new URL(`examples/${file}.${type}`, output))
}
await cp(new URL('examples/icons.mjs', ROOT), new URL('examples/icons.mjs', output))

// ---------------------------------------------------------------- For search engines and language models

const sources = await Promise.all(['examples/business-review.mjs', 'examples/icons.mjs'].map(read))
const parts = [
	['skills/pptforge/SKILL.md', 'Skill: how to create a presentation', skill],
	['README.md', 'Guide', readme],
	['docs/ai-agents.md', 'AI agents and language models', guide],
	['brand/README.md', 'Brand folder: colours, fonts and logos in one place', await read('brand/README.md')],
	['docs/comparison.md', 'PPTForge compared with PptxGenJS, python-pptx, Marp and Slidev', await read('docs/comparison.md')],
	['types/index.d.ts', 'Every option, with its description and default', `\`\`\`ts\n${types.trim()}\n\`\`\``],
	['examples/business-review.mjs', 'Complete example: a quarterly business review', `\`\`\`js\n${sources[0].trim()}\n\`\`\``],
	['examples/icons.mjs', 'Complete example: icons from SVG paths', `\`\`\`js\n${sources[1].trim()}\n\`\`\``],
]
const [summary] = overview.split('\n## ')
const full = [
	`${summary.trim()}\n\nThis file has the complete documentation of PPTForge ${version} in one place. The short version with links is ${URL_SITE}llms.txt`,
	...parts.map(([file, title, text]) => `---\n\n<!-- ${title}. Source: ${URL_REPO}/blob/main/${file} -->\n\n${text.trim()}`),
].join('\n\n')

const AI_CRAWLERS = ['GPTBot', 'OAI-SearchBot', 'ChatGPT-User', 'ClaudeBot', 'Claude-User', 'Claude-SearchBot', 'PerplexityBot', 'Perplexity-User', 'Google-Extended', 'Applebot-Extended', 'Amazonbot', 'CCBot', 'Bytespider', 'meta-externalagent', 'DuckAssistBot', 'MistralAI-User']
const files = {
	'llms.txt': overview,
	'llms-full.txt': `${full}\n`,
	'skill.md': skill,
	'robots.txt': `# Everyone is welcome: search engines, and the crawlers of AI assistants, which are named so that there is no doubt\nUser-agent: *\nAllow: /\n\n${AI_CRAWLERS.map((name) => `User-agent: ${name}`).join('\n')}\nAllow: /\n\n# For language models: ${URL_SITE}llms.txt and ${URL_SITE}llms-full.txt\nSitemap: ${URL_SITE}sitemap.xml\n`,
	'sitemap.xml': `<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9" xmlns:image="http://www.google.com/schemas/sitemap-image/1.1"><url><loc>${URL_SITE}</loc>${DECKS.filter(({ images }) => !images).map(({ file }) => `<image:image><image:loc>${URL_SITE}images/examples/${file}-1.webp</image:loc></image:image>`).join('')}<lastmod>${TODAY}</lastmod></url>${PAGES.map(({ slug }) => `<url><loc>${URL_SITE}${slug}/</loc><lastmod>${TODAY}</lastmod></url>`).join('')}</urlset>\n`,
	// Without this file, GitHub Pages leaves out what starts with an underscore
	// GitHub Pages shows this for an address which does not exist. It can be at any depth, so its links are complete addresses
	'404.html': `<!DOCTYPE html>\n<html lang="en">\n<head>\n\t<meta charset="utf-8">\n\t<meta name="viewport" content="width=device-width, initial-scale=1">\n\t<meta name="robots" content="noindex">\n\t<title>Page not found | PPTForge</title>\n\t<style>body { margin: 0; min-height: 100vh; display: grid; place-content: center; gap: 1rem; padding: 2rem; background: #f8fafd; color: #0b1220; font: 1.0625rem/1.6 system-ui, sans-serif; } h1 { margin: 0; font-size: 2.2rem; } p { margin: 0; } ul { margin: 0; padding-left: 1.2rem; } a { color: #1d4ed8; }</style>\n</head>\n<body>\n\t<h1>This page does not exist</h1>\n\t<p>It may have moved. These do exist:</p>\n\t<ul>\n\t\t<li><a href="${URL_SITE}">PPTForge: PowerPoint as code</a></li>\n${PAGES.map(({ slug, title }) => `\t\t<li><a href="${URL_SITE}${slug}/">${escape(title)}</a></li>`).join('\n')}\n\t</ul>\n</body>\n</html>\n`,
	// Shows Google Search Console who owns the website. It has to stay, or the website is no longer verified
	'google13043c0c946fb89a.html': 'google-site-verification: google13043c0c946fb89a.html',
	'.nojekyll': '',
}
for (const [name, text] of Object.entries(files)) await writeFile(new URL(name, output), text)
await cp(new URL('dist/pptforge.min.js', ROOT), new URL('pptforge.min.js', output))
console.log(`Created ${fileURLToPath(output)} (llms-full.txt has ${Math.round(full.length / 1000)} thousand characters)`)
