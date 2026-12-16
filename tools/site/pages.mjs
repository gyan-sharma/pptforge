/**
 * The guide pages of the website. Each one gets its own address, title and description, so search engines and assistants can find the answer to one question.
 * The text comes from the documentation: `sources` names a file and, optionally, the heading of the part to use
 */
export const PAGES = [
	{
		slug: 'quick-start',
		title: 'Create a PowerPoint file with JavaScript in Node.js',
		description: 'Install PPTForge with npm, write a short script, and get a real, editable .pptx file. Works with ES modules, CommonJS, TypeScript and the browser.',
		intro: 'One package, one script, one file. Nothing else has to be installed: no PowerPoint, no server and no template.',
		sources: [['README.md', 'Install'], ['README.md', 'Quick start'], ['README.md', 'Positions, sizes and colors']],
	},
	{
		slug: 'text',
		title: 'Text in PowerPoint slides from code: fonts, bullets and links',
		description: 'Add text boxes, bullets, numbered lists, links and mixed formatting to PowerPoint slides with JavaScript, with text which shrinks to fit its box.',
		intro: 'Text made with PPTForge is real PowerPoint text: people can select it, change it and search it.',
		sources: [['README.md', 'Text']],
	},
	{
		slug: 'tables',
		title: 'Create PowerPoint tables with JavaScript',
		description: 'Build native, editable PowerPoint tables from arrays or HTML tables, with merged cells, styles, and long tables which continue on the next slide.',
		intro: 'Tables made with PPTForge are native PowerPoint tables. A table which is too long for one slide continues on the next one, with its header repeated.',
		sources: [['README.md', 'Tables'], ['README.md', 'HTML tables']],
	},
	{
		slug: 'images-and-media',
		title: 'Images, video and audio in PowerPoint from code',
		description: 'Place pictures, SVG images, video and audio on PowerPoint slides with JavaScript, from files, web addresses or data, with cropping and safe loading.',
		intro: 'Pictures and media are put into the file itself, so the presentation works without a connection.',
		sources: [['README.md', 'Images'], ['README.md', 'Audio and video'], ['README.md', 'Loading files safely']],
	},
	{
		slug: 'slide-masters',
		title: 'Slide masters, sections and speaker notes from code',
		description: 'Define slide masters with placeholders, logos and page numbers, group slides in sections, and add speaker notes and transitions with JavaScript.',
		intro: 'A slide master holds what every slide shares: background, logo, page number and placeholders. Define it once, and every slide which names it follows.',
		sources: [['README.md', 'Slide masters'], ['README.md', 'Sections, notes and slide options'], ['README.md', 'Presentation settings']],
	},
	{
		slug: 'export',
		title: 'Save, download or stream a .pptx file from Node.js and the browser',
		description: 'Write a PowerPoint file to disk, send it from a server as a stream or buffer, or let people download it in the browser. Also: what PPTForge does not do.',
		intro: 'The same script saves a file in Node.js and starts a download in the browser. A server can send the presentation without writing it to disk.',
		sources: [['README.md', 'Exporting'], ['README.md', 'Limitations']],
	},
	{
		slug: 'brand',
		title: 'Brand PowerPoint presentations from code',
		description: 'Keep your colours, fonts and logos in one brand folder, check their contrast, and build every PowerPoint deck from it with PPTForge.',
		intro: 'A brand folder holds the colours, fonts and logos of your decks. Every deck takes them from there, so a new logo or colour is one change, and `npx pptforge brand-check` makes sure the result stays readable.',
		sources: [['README.md', 'Your brand'], ['brand/README.md']],
	},
	{
		slug: 'command-line',
		title: 'PPTForge command line: build, preview and check decks',
		description: 'npx pptforge builds deck scripts, makes a picture of every slide, sets up a brand folder, checks it, and copies the skill for AI agents.',
		intro: 'PPTForge comes with a command line. It needs no setup: `npx` downloads it the first time.',
		sources: [['README.md', 'Command line']],
	},
	{
		slug: 'charts',
		title: 'Create native PowerPoint charts with JavaScript',
		description: 'Bar, line, pie, doughnut, area, scatter, bubble and radar charts which stay real, editable PowerPoint charts, with the numbers in an embedded workbook.',
		intro: 'Charts made with PPTForge are native PowerPoint charts. They contain a workbook with their numbers, so people can change them in PowerPoint after the deck is built.',
		sources: [['README.md', 'Charts']],
	},
	{
		slug: 'diagrams',
		title: 'Diagrams in PowerPoint from code: shapes, SVG paths and connectors',
		description: 'Draw architecture diagrams, flows and illustrations as native PowerPoint shapes, with connectors which stay attached when someone moves a box.',
		intro: 'Shapes, SVG paths and connectors are native PowerPoint objects. Connectors stay attached to the shapes they join, so a diagram can still be rearranged by hand.',
		sources: [['README.md', 'Shapes'], ['README.md', 'Connectors']],
	},
	{
		slug: 'checks',
		title: 'Check PowerPoint layout and accessibility before saving',
		description: 'checkLayout() finds text which does not fit, objects off the slide, overlaps and small text. checkAccessibility() finds missing titles, descriptions and poor contrast.',
		intro: 'A script cannot see its slides. PPTForge checks them for what usually goes wrong, and returns a list which people and AI agents can act on.',
		sources: [['README.md', 'Checks and warnings'], ['README.md', 'Accessibility']],
	},
	{
		slug: 'ai-agents',
		title: 'Create PowerPoint files with AI agents and LLMs',
		description: 'Let Claude, ChatGPT, Gemini, Cursor, Copilot or your own app create real, editable .pptx files with PPTForge: a skill, llms.txt, prompts and JSON.',
		intro: '',
		sources: [['docs/ai-agents.md']],
	},
	{
		slug: 'compare',
		title: 'PPTForge vs PptxGenJS, python-pptx, Marp and Slidev',
		description: 'How PPTForge compares with PptxGenJS, python-pptx and Markdown slide tools: editable output, checks, AI agent support and how recently each was released.',
		intro: '',
		sources: [['docs/comparison.md']],
	},
]
