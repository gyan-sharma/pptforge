// Compiled by `npm run typecheck` to check the published type definitions (ES modules)
import PPTForge from 'pptforge'

const pptx = new PPTForge()
pptx.layout = 'LAYOUT_WIDE'
pptx.defineSlideMaster({ title: 'MAIN', background: { color: 'FFFFFF' } })

const slide: PPTForge.Slide = pptx.addSlide({ masterName: 'MAIN' })
const options: PPTForge.TextPropsOptions = { x: 1, y: '10%', align: 'center', hyperlink: { url: 'https://example.com' } }
slide
	.addText([{ text: 'Hello', options: { bold: true } }], options)
	.addShape(PPTForge.ShapeType.rect, { x: 1, y: 1, w: 1, h: 1 })
	.addChart(pptx.ChartType.bar, [{ name: 'a', labels: ['x'], values: [1] }], { x: 1, y: 1 })
	.addChart([{ type: pptx.ChartType.line, data: [{ name: 'a', labels: ['x'], values: [1] }], options: {} }], { x: 1, y: 1 })
	.addTable([['a', { text: 'b', options: { colspan: 2 } }]], { autoPage: true })
slide.addNotes('notes').transition = { type: 'fade' }
slide.addGroup((group) => {
	group.addShape('ellipse', { x: 1, y: 1, w: 1, h: 1, fill: { gradient: { stops: ['FF0000', { color: 'accent1', position: 80 }] } } })
})
slide.title = 'Title'
slide.addConnector({ from: 'a', to: { x: 1, y: '50%' }, type: 'elbow', fromSide: 'right', line: { color: 'accent1+40%' } })
slide.addImage({ path: 'a.png', shape: 'roundRect', decorative: true })
const issues: PPTForge.AccessibilityIssue[] = pptx.checkAccessibility()
pptx.theme = { colors: { accent1: '2F6FED' } }
const warnings: string[] = []
pptx.onWarning = (message) => warnings.push(message)
PPTForge.onWarning = null

const fileName: string = await pptx.writeFile()
const buffer: Buffer = await pptx.write({ outputType: 'nodebuffer' })
const blob: Blob = await pptx.write()
const response = new Response(await pptx.stream())
console.log(issues, fileName, buffer, blob, response, PPTForge.PlaceholderType.title)

// @ts-expect-error: unknown alignment
slide.addText('Hello', { align: 'middle' })
// @ts-expect-error: unknown shape
slide.addShape('squircle')
// @ts-expect-error: slides are created by `addSlide()`
pptx.slides.push(slide)
// @ts-expect-error: warnings are text, given to a function
pptx.onWarning = 'strict'
