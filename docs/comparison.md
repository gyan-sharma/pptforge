# PPTForge compared with other ways to create PowerPoint files

There are several ways to make a `.pptx` file from code. They differ in language, in whether the result can still be edited, and in whether they can change a file which already exists. This page helps you choose. If something here is out of date, please [open an issue](https://github.com/gyan-sharma/pptforge/issues).

## At a glance

| | PPTForge | PptxGenJS | python-pptx | Marp, Slidev and other Markdown tools |
| --- | --- | --- | --- | --- |
| Language | JavaScript and TypeScript | JavaScript and TypeScript | Python | Markdown |
| Runs in | Node.js and the browser | Node.js and the browser | Python | A command line or dev server |
| Creates new presentations | Yes | Yes | Yes | Yes |
| Opens and changes existing files | No | No | Yes | No |
| Native, editable charts and tables | Yes | Yes | Yes | Not by default: slides are usually exported as pictures |
| Checks layout and accessibility before saving | Yes, `checkLayout()` and `checkAccessibility()` | No | No | No |
| Warns about misspelled options | Yes, with the name which was probably meant | No | | |
| Skill and `llms.txt` for AI agents | Yes | | | |
| Brand folder and command line | Yes, `npx pptforge` | No | | |
| Connectors which stay attached | Yes, `addConnector()` | No | Yes | No |
| Latest release | 1.3.0, December 2026 | 4.0.1, June 2025 | 1.0.2, August 2024 | Marp CLI September 2026, Slidev December 2026 |
| License | MIT | MIT | MIT | MIT |

Release dates were checked on npm and PyPI on 16 December 2026. An empty cell means the feature is not part of that tool's own documentation as far as this page knows, not that it cannot be done with more code.

## PPTForge and PptxGenJS

PPTForge is the actively maintained, more capable successor to [PptxGenJS](https://github.com/gitbrent/PptxGenJS). It started from the PptxGenJS code, as its [license](../LICENSE) records, so the way you describe slides is familiar: a presentation, slides, and `addText()`, `addChart()`, `addTable()` and `addShape()` with positions in inches. Since then it has been developed much further.

**Maintenance, as of 16 December 2026:**

| | PPTForge | PptxGenJS |
| --- | --- | --- |
| Latest release | 1.3.0, 16 December 2026 | 4.0.1, 26 June 2025 |
| Last change to the main branch | 16 December 2026 | 26 June 2025 |
| Open issues and pull requests | 0 | 240 issues and 84 pull requests |

Bugs reported against PptxGenJS since mid-2025 have had no release to fix them. PPTForge is released as it changes, with every change tested in CI on Linux, macOS and Windows and validated with Microsoft's Open XML SDK.

**What PPTForge has that PptxGenJS 4.0.1 does not** (checked against the published package of each):

- **Checks before saving.** `checkLayout()` finds text which does not fit its box, objects off the slide, overlaps, lines through content and text which is too small, also inside turned groups and on slide masters. `checkAccessibility()` finds missing titles, descriptions and table headers, and text with too little contrast.
- **Mistakes do not pass silently.** An option which does not exist gives a warning with the name which was probably meant, and warnings can be turned into errors. Wrong values fail with a message that says what to do, instead of producing a broken file.
- **Diagrams.** `addConnector()` draws lines which stay attached to the shapes they join, including elbow and curved lines, and `svgPath` turns an SVG path into a native, editable shape.
- **Brand in one place.** A brand folder holds colours, fonts and logos, and `npx pptforge brand-check` tests them, including contrast. `fontWeight` picks semibold and other weights.
- **Command line.** `npx pptforge build`, `preview`, `init`, `brand-check` and `skill`.
- **Made for AI agents.** A skill for coding agents, `llms.txt` and `llms-full.txt`, and error messages a model can act on.
- **Accessibility built in.** `decorative` marks objects screen readers should skip, and `pptx.decorativeShapes` does it for whole diagrams.

**Moving from PptxGenJS** is mostly a change of the import, as the main methods have the same names: `import PPTForge from 'pptforge'` and `new PPTForge()`. Run `checkLayout()` on the result, and read the warnings: they point out options which were never used.

## PPTForge and python-pptx

[python-pptx](https://python-pptx.readthedocs.io) is the choice when your work is in Python, or when you have to open and change a presentation which already exists, such as filling in a template. PPTForge only creates new files, and runs where JavaScript runs, including the browser, so a web app can make the file on the visitor's device.

## PPTForge and Markdown slide tools

[Marp](https://marp.app) and [Slidev](https://sli.dev) turn Markdown into slides, which is quick for talks that are presented as they are. When they export to PowerPoint, the slides are usually pictures, so people cannot change a chart or a table afterwards. PPTForge is for decks which others will edit, and for decks built from data, where a chart has to be a real chart.

## When PPTForge is not the right tool

- You have to change an existing `.pptx` file: use python-pptx, or another library which reads files.
- You need animations of objects, or newer chart types such as waterfall, treemap and funnel: see the [limitations](../README.md#limitations).
- You want to present in a browser and never need a `.pptx`: a Markdown or HTML slide tool is simpler.
