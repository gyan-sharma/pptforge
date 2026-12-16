/**
 * Turns the Markdown of the documentation into HTML for the guide pages of the website.
 * Supports what the documentation uses: headings, paragraphs, lists, tables, code blocks, images, and inline code, bold, italics and links
 */

export const escape = (text) => text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')

/** The id GitHub gives a heading, so links to `#a-heading` keep working */
export const slugify = (text) => text.toLowerCase().replace(/<[^>]+>/g, '').replace(/[`*_]/g, '').replace(/[^\p{L}\p{N}\s-]/gu, '').trim().replace(/\s/g, '-')

/**
 * @param {string} markdown
 * @param {(url: string) => string} link Turns the target of a link or image into the URL to use
 */
export function inline (markdown, link) {
	const codes = []
	let text = escape(markdown.replace(/`([^`]+)`/g, (_, code) => `\uE000${codes.push(code) - 1}\uE000`))
	text = text
		.replace(/!\[([^\]]*)\]\(([^)\s]+)\)/g, (_, alt, url) => `<img src="${link(url)}" alt="${alt}" loading="lazy">`)
		.replace(/\[([^\]]+)\]\(([^)\s]+)\)/g, (_, label, url) => `<a href="${link(url)}">${label}</a>`)
		.replace(/\*\*([^*]+)\*\*/g, '<strong>$1</strong>')
		.replace(/(^|[\s(])\*([^*\s][^*]*)\*/g, '$1<em>$2</em>')
	return text.replace(/\uE000(\d+)\uE000/g, (_, idx) => `<code>${escape(codes[Number(idx)])}</code>`)
}

/** Plain text, for descriptions and structured data */
export const plain = (markdown) => markdown.replace(/`([^`]+)`/g, '$1').replace(/!?\[([^\]]*)\]\([^)]+\)/g, '$1').replace(/\*\*?([^*]+)\*\*?/g, '$1')

/**
 * @param {string} markdown
 * @param {{ link: (url: string) => string, shift?: number }} options `shift` moves headings down, so a `#` in a source file becomes an `h2` on a page with its own `h1`
 * @returns {{ html: string, headings: { level: number, text: string, id: string }[] }}
 */
export function toHtml (markdown, { link, shift = 0 }) {
	const lines = markdown.replace(/\r\n/g, '\n').replace(/<!--[\s\S]*?-->/g, '').split('\n')
	const out = []
	const headings = []
	let idx = 0
	const isBlockStart = (line) => /^(#{1,6} |```|\s*[-*] |\s*\d+\. |\|)/.test(line) || /^<(img|p|div)\b/.test(line)
	while (idx < lines.length) {
		const line = lines[idx]
		if (line.trim() === '') { idx++; continue }
		const fence = /^```(\w*)/.exec(line)
		if (fence) {
			const code = []
			idx++
			while (idx < lines.length && !lines[idx].startsWith('```')) code.push(lines[idx++])
			idx++
			out.push(`<pre${fence[1] ? ` data-lang="${fence[1]}"` : ''}><code>${escape(code.join('\n'))}</code></pre>`)
			continue
		}
		const heading = /^(#{1,6}) (.*)$/.exec(line)
		if (heading) {
			const level = Math.min(6, heading[1].length + shift)
			const id = slugify(heading[2])
			headings.push({ level, text: plain(heading[2]), id })
			out.push(`<h${level} id="${id}">${inline(heading[2], link)}</h${level}>`)
			idx++
			continue
		}
		if (line.startsWith('|')) {
			const rows = []
			while (idx < lines.length && lines[idx].startsWith('|')) rows.push(lines[idx++])
			const cells = (row) => row.replace(/^\||\|$/g, '').split(/(?<!\\)\|/).map((cell) => inline(cell.trim().replace(/\\\|/g, '|'), link))
			const [head, , ...body] = rows
			out.push(`<div class="table"><table><thead><tr>${cells(head).map((cell) => `<th>${cell}</th>`).join('')}</tr></thead><tbody>${body.map((row) => `<tr>${cells(row).map((cell) => `<td>${cell}</td>`).join('')}</tr>`).join('')}</tbody></table></div>`)
			continue
		}
		const item = /^(\s*)([-*]|\d+\.) /
		if (item.test(line)) {
			const ordered = /\d/.test(item.exec(line)[2])
			const items = []
			while (idx < lines.length && (item.test(lines[idx]) || (/^\s+\S/.test(lines[idx]) && items.length > 0))) {
				if (item.test(lines[idx])) items.push(lines[idx].replace(item, ''))
				else items[items.length - 1] += ` ${lines[idx].trim()}`
				idx++
			}
			const tag = ordered ? 'ol' : 'ul'
			out.push(`<${tag}>${items.map((text) => `<li>${inline(text, link)}</li>`).join('')}</${tag}>`)
			continue
		}
		if (/^<img\b/.test(line)) {
			// Pictures in HTML, as the README uses them: only the source and the description are kept
			const src = /src="([^"]+)"/.exec(line)?.[1]
			const alt = /alt="([^"]*)"/.exec(line)?.[1] ?? ''
			if (src) out.push(`<p><img src="${link(src)}" alt="${alt}" loading="lazy"></p>`)
			idx++
			continue
		}
		if (/^<\/?\w/.test(line)) { idx++; continue }
		const paragraph = []
		while (idx < lines.length && lines[idx].trim() !== '' && (paragraph.length === 0 || !isBlockStart(lines[idx]))) paragraph.push(lines[idx++].trim())
		out.push(`<p>${inline(paragraph.join(' '), link)}</p>`)
	}
	return { html: out.join('\n'), headings }
}

/**
 * The part of a Markdown file under a heading, up to the next heading of the same or a higher level
 * @param {string} markdown
 * @param {string} title The text of the heading
 */
export function section (markdown, title) {
	const lines = markdown.replace(/\r\n/g, '\n').split('\n')
	let inCode = false
	let start = -1
	let level = 0
	for (let idx = 0; idx < lines.length; idx++) {
		if (lines[idx].startsWith('```')) inCode = !inCode
		if (inCode) continue
		const heading = /^(#{1,6}) (.*)$/.exec(lines[idx])
		if (!heading) continue
		if (start === -1 && heading[2].trim() === title) { start = idx; level = heading[1].length; continue }
		if (start !== -1 && heading[1].length <= level) return lines.slice(start, idx).join('\n')
	}
	if (start === -1) throw new Error(`The documentation has no heading "${title}", which a page of the website uses`)
	return lines.slice(start).join('\n')
}
