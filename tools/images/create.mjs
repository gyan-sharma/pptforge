/**
 * Creates the images of the README. All of them are slides made with PPTForge, the banner too
 *
 * Usage: `npm run images`
 * Needs LibreOffice (soffice), Poppler (pdftoppm) and WebP (cwebp, dwebp)
 */
import { execFileSync } from 'node:child_process'
import { cp, mkdir, mkdtemp, readdir, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'
import PPTForge from '../../dist/pptforge.mjs'

const ROOT = fileURLToPath(new URL('../..', import.meta.url))
const OUTPUT = join(ROOT, 'docs/images')
const SLIDES = ['cover', 'shapes', 'charts', 'table', 'connectors', 'trendline']
const temp = await mkdtemp(join(tmpdir(), 'pptforge-'))
const run = (command, ...args) => execFileSync(command, args, { stdio: ['ignore', 'ignore', 'inherit'] })

// LibreOffice does not always find the fonts of macOS, unless they are in its profile
const MAC_FONTS = '/System/Library/Fonts'
const fonts = join(temp, 'profile/user/fonts')
await mkdir(fonts, { recursive: true })
for (const folder of [MAC_FONTS, join(MAC_FONTS, 'Supplemental')]) {
	const files = await readdir(folder).catch(() => [])
	for (const file of files.filter((name) => /^(Arial|Georgia|Menlo)( Bold)?( Italic)?\.tt[cf]$/.test(name))) await cp(join(folder, file), join(fonts, file))
}

/** @returns PNG files, which are large so that scaling them down gives smooth edges */
async function render (file, name, [width, height]) {
	run('soffice', `-env:UserInstallation=${pathToFileURL(join(temp, 'profile'))}`, '--headless', '--convert-to', 'pdf', '--outdir', temp, file)
	run('pdftoppm', '-scale-to-x', String(width), '-scale-to-y', String(height), '-png', join(temp, `${name}.pdf`), join(temp, name))
	return (await readdir(temp)).filter((item) => item.startsWith(`${name}-`) && item.endsWith('.png')).sort().map((item) => join(temp, item))
}
const toWebp = (input, output, [width, height]) => run('cwebp', '-quiet', '-preset', 'drawing', '-q', '92', '-sharp_yuv', '-resize', String(width), String(height), input, '-o', output)

// ---------------------------------------------------------------- Slides of the showcase
run(process.execPath, join(ROOT, 'examples/showcase.mjs'))
const slides = await render(join(ROOT, 'examples/showcase.pptx'), 'showcase', [4800, 2700])
SLIDES.forEach((name, idx) => toWebp(slides[idx], join(OUTPUT, `${name}.webp`), [1600, 900]))

// ---------------------------------------------------------------- Banner
const [PAPER, INK, MUTED, LINE] = ['F7F9FC', '0F172A', '5B6B82', 'E2E8F0']
const pptx = new PPTForge()
pptx.defineLayout({ name: 'BANNER', width: 12.8, height: 6.4 })
pptx.layout = 'BANNER'
const slide = pptx.addSlide()
slide.background = { color: PAPER }
slide.addShape('ellipse', { x: 4.6, y: -3.4, w: 13, h: 13, fill: { gradient: { type: 'radial', stops: [{ color: 'DBEAFE' }, { color: 'CCFBF1', position: 55 }, { color: PAPER, position: 100 }] } }, decorative: true })

// A wall of slides, continuing outside of the banner
const [width, height, gap] = [3.72, 2.0925, 0.24]
// The slides of the example presentations, which `tools/images/examples.mjs` created
const example = (name) => {
	const png = join(temp, `${name}.png`)
	run('dwebp', '-quiet', join(OUTPUT, 'examples', `${name}.webp`), '-o', png)
	return png
}
const wall = [['architecture-2', 'business-review-2', 'pitch-deck-1', 'impact-report-2'], ['business-review-3', 'impact-report-1', 'business-review-1', 'architecture-1']].map((column) => column.map(example))
// NOTE: Every slide is rotated on its own, because LibreOffice does not rotate the content of cropped images in a rotated group
const ANGLE = -9
const [cos, sin] = [Math.cos((ANGLE * Math.PI) / 180), Math.sin((ANGLE * Math.PI) / 180)]
wall.forEach((column, columnIdx) => column.forEach((path, idx) => {
	const [dx, dy] = [(columnIdx - 0.5) * (width + gap), (idx - 1.5 - columnIdx * 0.36) * (height + gap)]
	const center = { x: 10 + dx * cos - dy * sin, y: 3.1 + dx * sin + dy * cos }
	slide.addImage({
		path, x: center.x - width / 2, y: center.y - height / 2, w: width, h: height, rotate: ANGLE,
		shape: 'roundRect', rectRadius: 0.09, line: { color: LINE, width: 0.75 }, shadow: { type: 'outer', blur: 16, offset: 6, angle: 90, color: INK, opacity: 0.16 },
	})
}))

slide.addText('PPTForge', { x: 0.65, y: 0.55, w: 5, h: 0.5, fontFace: 'Arial', fontSize: 20, bold: true, color: '1D4ED8', margin: 0, valign: 'middle' })
slide.addText([{ text: 'PowerPoint', options: { color: INK, breakLine: true } }, { text: 'as code.', options: { color: '1D4ED8' } }], { x: 0.65, y: 1.05, w: 5.2, h: 1.6, fontFace: 'Arial', fontSize: 46, bold: true, margin: 0, valign: 'middle', lineSpacingMultiple: 0.92 })

const COLORS = { keyword: '1D4ED8', name: INK, string: '0F766E', method: 'B45309', plain: MUTED }
const code = [
	[['keyword', 'import'], ['name', ' PPTForge '], ['keyword', 'from'], ['string', ' \'pptforge\'']],
	[],
	[['keyword', 'const'], ['name', ' pptx '], ['plain', '= '], ['keyword', 'new'], ['name', ' PPTForge'], ['plain', '()']],
	[['keyword', 'const'], ['name', ' slide '], ['plain', '= '], ['name', 'pptx'], ['plain', '.'], ['method', 'addSlide'], ['plain', '()']],
	[],
	[['name', 'slide'], ['plain', '.'], ['method', 'addText'], ['plain', '('], ['string', '\'Third quarter 2026\''], ['plain', ')']],
	[['name', 'slide'], ['plain', '.'], ['method', 'addTable'], ['plain', '('], ['name', 'regions'], ['plain', ')']],
	[['name', 'slide'], ['plain', '.'], ['method', 'addChart'], ['plain', '('], ['string', '\'bar\''], ['plain', ', '], ['name', 'revenue'], ['plain', ')']],
	[],
	[['keyword', 'await'], ['name', ' pptx'], ['plain', '.'], ['method', 'writeFile'], ['plain', '()']],
]
slide.addShape('roundRect', { x: 0.65, y: 2.85, w: 4.75, h: 2.95, rectRadius: 0.14, fill: { color: 'FFFFFF' }, line: { color: LINE, width: 1 }, shadow: { type: 'outer', blur: 18, offset: 6, angle: 90, color: INK, opacity: 0.14 }, decorative: true })
slide.addText(
	code.flatMap((tokens) => (tokens.length ? tokens : [['plain', ' ']]).map(([type, text], idx, all) => ({ text, options: { color: COLORS[type], breakLine: idx === all.length - 1 } }))),
	{ x: 0.95, y: 3.0, w: 4.3, h: 2.65, fontFace: 'Menlo', fontSize: 12.5, margin: 0, valign: 'middle', lineSpacingMultiple: 1.08 }
)

const bannerFile = join(temp, 'banner.pptx')
await pptx.writeFile({ fileName: bannerFile })
const [banner] = await render(bannerFile, 'banner', [5120, 2560])
toWebp(banner, join(OUTPUT, 'banner.webp'), [2560, 1280])

// GitHub does not accept WebP for the picture shown when someone shares a link to the repository
toWebp(banner, join(temp, 'social.webp'), [1280, 640])
run('dwebp', '-quiet', join(temp, 'social.webp'), '-o', join(OUTPUT, 'social-preview.png'))

await rm(temp, { recursive: true })
console.log(`Created ${SLIDES.length + 2} images in docs/images/`)
