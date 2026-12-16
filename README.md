<h1 align="center">
  <img src="docs/images/banner.webp" alt="PPTForge: PowerPoint as code. Code next to the slides it creates" width="100%">
</h1>

<div align="center">

**PowerPoint as code.** PPTForge is a free JavaScript library which turns a script into a real, editable PowerPoint (`.pptx`) file,<br>
with native charts, tables, diagrams, images and video.<br>
For Node.js, the browser and [AI agents](#for-ai-agents). No PowerPoint, server or template needed.

[![npm](https://img.shields.io/npm/v/pptforge?color=1D4ED8&label=npm)](https://www.npmjs.com/package/pptforge)
[![CI](https://github.com/gyan-sharma/pptforge/actions/workflows/ci.yml/badge.svg)](https://github.com/gyan-sharma/pptforge/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
![Node.js 18+](https://img.shields.io/badge/node-%E2%89%A5%2018-339933)
![TypeScript types included](https://img.shields.io/badge/types-included-3178C6)

[**Website**](https://gyan-sharma.github.io/pptforge/) · [Examples](#example-decks) · [Install](#install) · [Quick start](#quick-start) · [AI agents](#for-ai-agents) · [Guide](#guide) · [Checks](#checks-and-warnings) · [Accessibility](#accessibility) · [Exporting](#exporting) · [Questions](#questions-and-answers) · [Contributing](CONTRIBUTING.md)

</div>

<p align="center">
  <img src="docs/images/examples/business-review-1.webp" alt="Cover of a quarterly business review, with a drawing of rising bars and two cards with key numbers" width="49%">
  <img src="docs/images/examples/pitch-deck-1.webp" alt="Cover of a pitch deck, with a drawing of apartment buildings with solar panels under a sun" width="49%">
  <img src="docs/images/examples/architecture-2.webp" alt="System diagram: clients, a gateway, four services and three data stores, joined by connectors" width="49%">
  <img src="docs/images/examples/impact-report-1.webp" alt="Cover of an impact report, with a drawing of hills, a sun and wind turbines" width="49%">
</p>

<div align="center"><sub>Not a single picture in there: the drawings are shapes and SVG paths, and the charts and tables are real ones.<br>Every slide comes from a script in <a href="examples/"><code>examples/</code></a>, and the banner is a PPTForge slide too. Rendered with LibreOffice.</sub></div>

## A deck is a script

<table>
<tr>
<td width="50%" valign="top">

<!-- skip-test -->
```js
const revenue = [14.8, 16.0, 16.2, 17.4, 18.4]

slide.addChart('bar', [{
  name: 'Revenue',
  labels: quarters,
  values: revenue,
}], { x: 0.8, y: 1.6, w: 8, h: 4 })
```

Next quarter is a one-line change:

```diff
- const revenue = [14.8, 16.0, 16.2, 17.4]
+ const revenue = [14.8, 16.0, 16.2, 17.4, 18.4]
```

</td>
<td width="50%" valign="top">

<img src="docs/images/examples/business-review-3.webp" alt="Slide with a stacked bar chart of revenue by segment, next to three key numbers" width="100%">

Run the script again, and every chart, table and total follows. The result is a normal PowerPoint file: colleagues can still change the numbers in PowerPoint.

</td>
</tr>
</table>

| | |
| --- | --- |
| **Versioned and reviewed** | A deck is a text file. See what changed in a diff, and review it in a pull request. |
| **Built from data** | Read a database, an API or a spreadsheet, and compute the slides. |
| **Repeatable** | The weekly report, or one deck per customer, is a loop. |
| **Checked** | [`checkLayout()`](#checks-and-warnings) finds text which does not fit, before anyone sees it. |
| **Written by AI agents** | Models write code well. A [skill](skills/pptforge/SKILL.md) tells them the rest. |

## Example decks

Complete presentations of six slides each, with their numbers at the top of the script. Click a slide to read its source, or download the `.pptx` files from the [website](https://gyan-sharma.github.io/pptforge/#examples).

### Quarterly business review

<p align="center">
  <a href="examples/business-review.mjs"><img src="docs/images/examples/business-review-2.webp" alt="Four key numbers on cards, each with a sparkline" width="32.5%"></a>
  <a href="examples/business-review.mjs"><img src="docs/images/examples/business-review-4.webp" alt="Bar chart and table of revenue by region" width="32.5%"></a>
  <a href="examples/business-review.mjs"><img src="docs/images/examples/business-review-5.webp" alt="Sales funnel drawn with shapes, with the rate of each step" width="32.5%"></a>
</p>

Cards with sparklines, a stacked chart, a table, a funnel and a timeline: [`examples/business-review.mjs`](examples/business-review.mjs)

### Seed pitch deck

<p align="center">
  <a href="examples/pitch-deck.mjs"><img src="docs/images/examples/pitch-deck-3.webp" alt="Three steps on cards, joined by arrows" width="32.5%"></a>
  <a href="examples/pitch-deck.mjs"><img src="docs/images/examples/pitch-deck-4.webp" alt="Market size as three nested circles" width="32.5%"></a>
  <a href="examples/pitch-deck.mjs"><img src="docs/images/examples/pitch-deck-6.webp" alt="Doughnut chart of the use of funds, and a timeline" width="32.5%"></a>
</p>

An illustrated cover, steps joined by connectors, market circles and a doughnut chart: [`examples/pitch-deck.mjs`](examples/pitch-deck.mjs)

### Architecture review

<p align="center">
  <a href="examples/architecture.mjs"><img src="docs/images/examples/architecture-1.webp" alt="Cover with a drawing of three stacked layers" width="32.5%"></a>
  <a href="examples/architecture.mjs"><img src="docs/images/examples/architecture-3.webp" alt="Request flow in five numbered steps with their time budgets" width="32.5%"></a>
  <a href="examples/architecture.mjs"><img src="docs/images/examples/architecture-4.webp" alt="Line chart of latency next to a table of objectives" width="32.5%"></a>
</p>

Diagrams as code, with connectors which stay attached when someone moves a box in PowerPoint: [`examples/architecture.mjs`](examples/architecture.mjs)

### Impact report

<p align="center">
  <a href="examples/impact-report.mjs"><img src="docs/images/examples/impact-report-2.webp" alt="Four numbers, each inside a progress ring" width="32.5%"></a>
  <a href="examples/impact-report.mjs"><img src="docs/images/examples/impact-report-3.webp" alt="Stacked column chart of emissions per year" width="32.5%"></a>
  <a href="examples/impact-report.mjs"><img src="docs/images/examples/impact-report-5.webp" alt="Water and packaging as rows of ten icons" width="32.5%"></a>
</p>

Progress rings, pictograms and charts, computed from a few numbers: [`examples/impact-report.mjs`](examples/impact-report.mjs)

### More

| Script | What it shows |
| --- | --- |
| [`examples/icons.mjs`](examples/icons.mjs) | 34 line icons as SVG paths, and `addIcon()` to place them |
| [`examples/showcase.mjs`](examples/showcase.mjs) | A dark feature tour: gradients, a trendline, merged cells and curved connectors |
| [`examples/browser.html`](examples/browser.html) | A web page which creates a presentation in the browser |

## Why PPTForge

- **Editable output.** Charts are real PowerPoint charts with an embedded workbook, and tables are real tables. Nothing is flattened into a picture.
- **One API everywhere.** The same code runs in Node.js, a bundled web app or a plain `<script>` tag. In the browser, files are generated on the user's device.
- **Ready for AI agents.** It comes with a [skill](skills/pptforge/SKILL.md) for agents, errors which say how to fix them, and checks with results a model can read.
- **Checks its own work.** `checkLayout()` finds text which does not fit its box and objects which are partly off the slide. `checkAccessibility()` lists missing titles, descriptions and table headers.
- **Mistakes do not pass silently.** A misspelled option gets a warning with the name which was probably meant: `` unknown option `fontsize`. Did you mean `fontSize`? ``
- **Small footprint.** [JSZip](https://stuk.github.io/jszip/) is the only runtime dependency.
- **Typed.** Type definitions cover every option, for both ES modules and CommonJS. The source code itself is compiled in strict mode.
- **Helpful errors.** A wrong chart type, missing image or malformed value fails with a message that says where it is and what to do, instead of creating a broken file.
- **Actively maintained.** Released as it improves, with every change tested on Linux, macOS and Windows. See [how it compares](docs/comparison.md) with PptxGenJS, python-pptx and Markdown slide tools.
- **Validated.** Tests check the XML, element order, relationships and ids inside generated files. CI also runs them through Microsoft's [Open XML SDK](https://github.com/dotnet/Open-XML-SDK) validator for Office 2013, 2019 and Microsoft 365.

## Install

```bash
npm install pptforge
```

```js
import PPTForge from 'pptforge'          // ES modules, TypeScript
const PPTForge = require('pptforge')     // CommonJS
```

Or load it in a web page, which defines a global `PPTForge` (JSZip is included):

```html
<script src="https://cdn.jsdelivr.net/npm/pptforge@1/dist/pptforge.min.js"></script>
```

For a website in production, use an exact version such as `pptforge@1.3.2`, with the `integrity` value which [jsDelivr](https://www.jsdelivr.com/package/npm/pptforge) shows for that file.

### Command line

```bash
npx pptforge build deck.mjs        # runs a deck script (.mjs or .cjs), also where pptforge is not installed
npx pptforge preview deck.pptx     # one PNG for each slide, made with LibreOffice and Poppler, to look at
npx pptforge init                  # copies the dummy brand folder into your project
npx pptforge brand-check           # checks brand.json: colors, logos and the contrast of text pairs
npx pptforge skill                 # copies the skill for AI agents to .claude/skills/pptforge
```

On macOS and Linux, [Homebrew](https://brew.sh) installs the command by itself, with Node.js: `brew install gyan-sharma/tap/pptforge`. After that it is `pptforge build deck.mjs`, without `npx`.

`preview` says what to install when LibreOffice or Poppler is missing, and `--fonts <folder>` shows your own fonts, which LibreOffice does not always find. It shows how LibreOffice draws the file, not PowerPoint.

## Quick start

```js
import PPTForge from 'pptforge'

const pptx = new PPTForge()
const slide = pptx.addSlide()

slide.addText('Hello, PowerPoint!', { x: 1, y: 1, w: 8, h: 1, fontSize: 32, bold: true, color: '2F6FED' })

await pptx.writeFile({ fileName: 'hello.pptx' })
```

Save this as `hello.mjs` and run `node hello.mjs`. In Node.js it saves the file to disk, and in a browser the same call starts a download.

## For AI agents

Language models can use PPTForge to create presentations which people can still edit. [`skills/pptforge/SKILL.md`](skills/pptforge/SKILL.md) tells them how: a workflow, a tested template, units, design rules and common mistakes. It is also part of the package, in `node_modules/pptforge/skills/pptforge/`.

| You use | Do this |
| --- | --- |
| Claude Code, Codex, Cursor, GitHub Copilot, Gemini CLI or another coding agent | [Add the skill](docs/ai-agents.md#coding-agents), or point to it from your `AGENTS.md` |
| A chat assistant which can run Node.js | [Paste this prompt](docs/ai-agents.md#chat-assistants) |
| Any other chat assistant | Ask it for JSON, and [turn that into a file on the website](https://gyan-sharma.github.io/pptforge/#json) |
| A model in your own app | [Let it return JSON](docs/ai-agents.md#your-own-app), and create the slides with your own design |

Agents which browse the web can start at [`llms.txt`](llms.txt). Agents which change this repository should read [`AGENTS.md`](AGENTS.md).

## Guide

- [Positions, sizes and colors](#positions-sizes-and-colors)
- [Text](#text) · [Tables](#tables) · [Charts](#charts) · [Shapes](#shapes) · [Connectors](#connectors) · [Images](#images) · [Audio and video](#audio-and-video)
- [Slide masters](#slide-masters) · [Sections, notes and slide options](#sections-notes-and-slide-options) · [HTML tables](#html-tables)
- [Presentation settings](#presentation-settings) · [Checks and warnings](#checks-and-warnings)

The examples below continue from this setup:

```js
const pptx = new PPTForge()
pptx.layout = 'LAYOUT_WIDE'
const slide = pptx.addSlide()
```

### Positions, sizes and colors

| Option | Values |
| --- | --- |
| `x`, `y`, `w`, `h` | Inches (`1.5`), or a percentage of the slide (`'50%'`) |
| Colors | Hex without `#` (`'2F6FED'`), a theme color (`pptx.SchemeColor.accent1`), or a lighter or darker shade of one (`'accent1+40%'`, `'accent1-25%'`) |
| Font sizes, line widths, text margins | Points |
| `transparency` | Percent, from 0 (opaque) to 100 (invisible) |

All `add…` methods return the slide, so calls can be chained. Options are copied, so one object can be shared by many calls.

Anything with a `fill`, as well as slide backgrounds, can be a solid color, gradient or pattern:

```js
pptx.addSlide().addShape(pptx.ShapeType.rect, {
  x: 1, y: 1, w: 4, h: 2,
  fill: { gradient: { angle: 90, stops: ['2F6FED', { color: '12A594', position: 80 }] } },
}).addShape(pptx.ShapeType.rect, {
  x: 6, y: 1, w: 4, h: 2,
  fill: { pattern: { type: 'wdUpDiag', color: '2F6FED', background: 'F4F6FB' } },
})
```

### Text

Pass a string, or an array of runs to mix styles:

```js
slide.addText(
  [
    { text: 'Revenue grew ' },
    { text: '30%', options: { bold: true, color: '12A594' } },
    { text: ' this year. ' },
    { text: 'Read more', options: { hyperlink: { url: 'https://example.com', tooltip: 'Full report' } } },
  ],
  { x: 0.5, y: 0.5, w: 12, h: 0.6, fontFace: 'Arial', fontSize: 18 }
)
```

Use `breakLine` to end a line, `bullet` for lists and `indentLevel` to nest them:

```js
slide.addText(
  [
    { text: 'Plan', options: { bullet: true, breakLine: true } },
    { text: 'Research', options: { bullet: true, indentLevel: 1, breakLine: true } },
    { text: 'Build', options: { bullet: { type: 'number' } } },
  ],
  { x: 0.5, y: 1.5, w: 5, h: 2 }
)
```

<details>
<summary><strong>Common text options</strong></summary>

| Option | Example | |
| --- | --- | --- |
| `align`, `valign` | `'center'`, `'middle'` | Horizontal and vertical alignment |
| `bold`, `italic`, `strike` | `true` | |
| `underline` | `{ style: 'sng', color: 'FF0000' }` | |
| `fontFace`, `fontSize`, `color` | `'Arial'`, `18`, `'333333'` | |
| `fontWeight` | `600` | 100 to 900. A weight is the name of a font face: `fontFace: 'Figtree'` with `fontWeight: 600` uses `Figtree SemiBold`, which has to be installed. 400 is regular, 700 is bold |
| `highlight` | `'FFE8A3'` | Background of the text itself |
| `fill` | `{ color: 'F4F6FB' }` | Background of the text box |
| `margin` | `10` or `[5, 10, 5, 10]` | Points: top, right, bottom, left |
| `lineSpacing`, `lineSpacingMultiple` | `28`, `1.5` | Points, or a multiple of the line height |
| `charSpacing` | `2` | Points |
| `columns`, `columnSpacing` | `2`, `12` | Number of columns, and the points between them |
| `fit` | `'shrink'` | `none`, `shrink` or `resize` |
| `rotate` | `45` | Degrees |
| `shape` | `pptx.ShapeType.roundRect` | Puts the text inside a shape |
| `shadow`, `glow`, `outline` | `{ type: 'outer', blur: 6 }` | Effects |
| `textFill` | `{ gradient: { stops: ['2F6FED', '12A594'] } }` | Gradient or pattern inside the letters |
| `rtlMode`, `lang` | `true`, `'ar-SA'` | Right-to-left and proofing language |

</details>

**Fonts.** PowerPoint, Keynote and Google Slides use the fonts of the computer which opens the file, and replace the ones they do not have. Use fonts which people have, or give them the font files. Previewing with LibreOffice shows a serif font for a font it cannot find, and variable fonts are often not found by their weight names: that is the preview, not the file.

### Tables

Rows are arrays of cells. A cell is a string, a number, or an object with its own options:

```js
slide.addTable(
  [
    [
      { text: 'Region', options: { bold: true, color: 'FFFFFF', fill: { color: '14213D' } } },
      { text: 'Revenue', options: { bold: true, color: 'FFFFFF', fill: { color: '14213D' }, colspan: 2 } },
    ],
    ['Europe', '$0.97M', '$1.18M'],
    ['Americas', '$1.24M', '$1.61M'],
  ],
  { x: 0.5, y: 4, w: 12, colW: [4, 4, 4], fontSize: 14, border: { pt: 1, color: 'E5E7EB' }, headerRow: true }
)
```

Use `headerRow` and `headerColumn` when the first row or column has headings, so screen readers can announce them.

Long tables can continue on as many new slides as they need:

```js
const rows = [['ID', 'Name'], ...Array.from({ length: 100 }, (_, idx) => [idx + 1, `Customer ${idx + 1}`])]

pptx.addSlide().addTable(rows, { x: 0.5, y: 0.5, w: 12, autoPage: true, autoPageRepeatHeader: true, autoPageHeaderRows: 1 })
```

Rows and merged cells are kept in one piece. New slides come right after the one with the table, and are listed in `slide.newAutoPagedSlides`. They have the same slide master, background and transition. Their title is the one of the first slide with a number, such as "Customers (2)", and the table continues below it.

Without `w` or `colW`, a table is as wide as the space between its `x` and the right margin of the slide.

### Charts

```js
const labels = ['Q1', 'Q2', 'Q3', 'Q4']

pptx.addSlide().addChart(
  pptx.ChartType.bar,
  [
    { name: 'Direct', labels, values: [42, 55, 61, 82] },
    { name: 'Partners', labels, values: [28, 30, 38, 49] },
  ],
  { x: 0.5, y: 0.5, w: 12, h: 6, chartColors: ['2F6FED', '12A594'], title: 'Revenue ($k)', legendPos: 'b' }
)
```

A `title`, `catAxisTitle`, `valAxisTitle` or `legendPos` is shown once you set it. Options such as `showTitle: false` and `showLegend: false` hide them again.

| Type | Useful options |
| --- | --- |
| `area`, `line` | `lineSize`, `lineSmooth`, `lineDash`, `lineDataSymbol`, `barGrouping: 'stacked'`, `catAxisPosition: 'onTick'` |
| `bar`, `bar3D` | `barDir: 'bar'` (horizontal), `barGrouping: 'stacked'` or `'percentStacked'`, `barGapWidthPct` |
| `pie`, `doughnut` | `showPercent`, `holeSize`, `firstSliceAng`. A pie shows one series, and a doughnut has a ring for each one |
| `radar` | `radarStyle`: `standard`, `marker` or `filled` |
| `scatter`, `bubble`, `bubble3D` | First series holds the X values. Bubble series also take `sizes` |
| Any with axes | `valAxisMinVal`, `valAxisMaxVal`, `valAxisMajorUnit`, `valAxisLabelFormatCode`, `valGridLine`, `valMinorGridLine`, `catMinorGridLine` |

Types are also accepted in any case, and as `'column'` (vertical bars) and `'donut'`.

Use `null` for a missing value. A series can have a `color`, and `pointColors` to highlight some of its values:

```js
pptx.addSlide().addChart(
  pptx.ChartType.bar,
  [{ name: 'Signups', labels, values: [12, 19, null, 31], color: 'C5CCDA', pointColors: [undefined, undefined, undefined, '2F6FED'] }],
  { x: 0.5, y: 0.5, w: 12, h: 6, showValue: true }
)
```

Replace values with your own `dataLabels`, and show where things are going with a `trendline`:

```js
pptx.addSlide().addChart(
  pptx.ChartType.bar,
  [{ name: 'Signups', labels, values: [12, 19, 24, 31], dataLabels: ['', '', '', 'Record: 31'], trendline: { type: 'linear', color: 'E5484D' } }],
  { x: 0.5, y: 0.5, w: 12, h: 6, showValue: true }
)
```

Trendlines can be `linear`, `exponential`, `logarithmic`, `polynomial`, `power` or `movingAverage`. Options such as `forward` and `showEquation` are in the type definitions.

With dates as labels, the axis becomes a time scale. Points are placed by their date, so a gap of a month is wider than a gap of a week:

```js
pptx.addSlide().addChart(
  pptx.ChartType.line,
  [{ name: 'Visitors', labels: [new Date(2026, 0, 5), new Date(2026, 0, 12), new Date(2026, 1, 16)], values: [120, 180, 260] }],
  { x: 0.5, y: 0.5, w: 12, h: 6, catLabelFormatCode: 'd mmm' }
)
```

Dates as text, such as `'2026-01-05'`, work the same way once there is a `catLabelFormatCode`.

Combine types, such as bars and a line, by passing an array:

```js
pptx.addSlide().addChart(
  [
    { type: pptx.ChartType.bar, data: [{ name: 'Revenue', labels, values: [42, 55, 61, 82] }] },
    { type: pptx.ChartType.line, data: [{ name: 'Target', labels, values: [40, 50, 65, 80] }], options: { chartColors: ['E5484D'] } },
  ],
  { x: 0.5, y: 0.5, w: 12, h: 6 }
)
```

The `options` of each part are its own. With `secondaryValAxis: true`, a part gets a second value axis on the right, which follows that part's axis options such as `valAxisTitle` and `valAxisLabelFormatCode`.

### Shapes

More than 180 PowerPoint shapes are available through `pptx.ShapeType`. Their names also work as text in any case, with or without spaces, as do common ones such as `'rectangle'`, `'circle'` and `'rounded rectangle'`:

```js
pptx.addSlide()
  .addShape(pptx.ShapeType.roundRect, {
    x: 1, y: 1, w: 4, h: 2, rectRadius: 0.2,
    fill: { color: 'FFFFFF' },
    line: { color: 'E5E7EB', width: 1 },
    shadow: { type: 'outer', blur: 8, offset: 2, angle: 90, color: '000000', opacity: 0.15 },
  })
  .addShape(pptx.ShapeType.line, { x: 1, y: 4, w: 4, h: 0, line: { color: '2F6FED', width: 2, endArrowType: 'triangle' } })
```

Draw your own shape with `custGeom`. Give its outline as `points`, or as the path data of an SVG image in `svgPath`. With a `viewBox`, the drawing is stretched over the shape, so an icon of 24 by 24 fits any size:

```js
pptx.addSlide()
  .addShape('custGeom', { x: 1, y: 1, w: 3, h: 2, fill: { color: '2F6FED' }, points: [{ x: 0, y: 2 }, { x: 1.5, y: 0 }, { x: 3, y: 2 }, { close: true }] })
  .addShape('custGeom', { x: 5, y: 1, w: 2, h: 2, svgPath: 'M12 2A10 10 0 1 0 12 22A10 10 0 1 0 12 2ZM7.5 12.5L10.5 15.5L16.5 9', viewBox: [24, 24], line: { color: '12A594', width: 3 } })
```

The result is a PowerPoint shape, not a picture: people can change its color, size and points. All path commands of SVG work, including arcs. [`examples/icons.mjs`](examples/icons.mjs) has a set of icons made this way.

Group objects to rotate them together, and to move them as one in PowerPoint:

```js
pptx.addSlide().addGroup((group) => {
  group.addShape(pptx.ShapeType.ellipse, { x: 1, y: 1, w: 1, h: 1, fill: { color: '2F6FED' } })
  group.addText('Step 1', { x: 2.2, y: 1, w: 3, h: 1 })
}, { objectName: 'Step 1', rotate: -5 })
```

### Connectors

Connect objects by their `objectName`. The line stays attached when someone moves them in PowerPoint:

```js
pptx.addSlide()
  .addText('Plan', { shape: 'roundRect', x: 1, y: 1, w: 2, h: 1, fill: 'accent1+80%', objectName: 'Plan' })
  .addText('Build', { shape: 'roundRect', x: 5, y: 3, w: 2, h: 1, fill: 'accent2+80%', objectName: 'Build' })
  .addConnector({ from: 'Plan', to: 'Build', type: 'elbow', line: { color: '6B7280', width: 2, endArrowType: 'triangle' } })
```

`type` is `straight`, `elbow` or `curved`. The closest sides are used, unless you set `fromSide` and `toSide`. Both ends can also be a position, such as `{ x: 4, y: 2 }`. Lines stay attached to text, images and common shapes. They start and end in the right place for other objects too, but do not follow them. Objects can be rotated, and inside groups. A connector inside a group which is rotated turns with that group, so add it to the slide itself when one of its ends is outside of the group.

### Images

Use a `path` (a URL, or a local file in Node.js) or a data URL in `data`:

<!-- skip-test -->
```js
slide.addImage({ path: 'images/logo.png', x: 1, y: 1, w: 2, altText: 'Company logo' })
slide.addImage({ path: 'https://example.com/photo.jpg', x: 4, y: 1, w: 3, h: 3, sizing: { type: 'cover' } })
slide.addImage({ data: 'data:image/png;base64,iVBORw0KGgo…', x: 9, y: 1, w: 1, h: 1, shape: 'ellipse' })
```

With only a width or a height, the image keeps its proportions. With both, `sizing` decides how it fits: `cover` crops what does not fit, and `contain` shows all of it. Use `shape` to crop an image to any shape, such as `roundRect`.

PNG, JPEG, GIF (including animated) and SVG are supported. An image used many times is stored once. Photos from phones and cameras are shown upright, as the orientation which they store is applied on the slide.

If an image cannot be loaded, or turns out to be something else (such as a web page which says that it was not found), the export is rejected with an error that names the file. In browsers, images from other domains need to allow it through CORS. To decide yourself how files are loaded, set [`pptx.loadMedia`](#loading-files-safely).

### Audio and video

<!-- skip-test -->
```js
slide.addMedia({ type: 'video', path: 'media/intro.mp4', cover: 'data:image/png;base64,iVBORw0KGgo…', x: 1, y: 1, w: 6, h: 3.4 })
slide.addMedia({ type: 'audio', path: 'media/theme.mp3', x: 1, y: 5, w: 1, h: 1 })
slide.addMedia({ type: 'online', link: 'https://www.youtube.com/embed/VIDEO_ID', x: 1, y: 1, w: 6, h: 3.4 })
```

### Slide masters

Define a look once and reuse it. Placeholders become editable fields in PowerPoint:

```js
pptx.defineSlideMaster({
  title: 'CONTENT',
  background: { color: 'FFFFFF' },
  objects: [
    { rect: { x: 0, y: 0, w: 0.2, h: '100%', fill: { color: '2F6FED' } } },
    { placeholder: { options: { name: 'title', type: 'title', x: 0.75, y: 0.4, w: 11.8, h: 0.8, fontSize: 28 }, text: 'Click to add a title' } },
  ],
  slideNumber: { x: 12.1, y: 6.95, fontSize: 10, color: '6B7280' },
})

pptx.addSlide({ masterName: 'CONTENT' }).addText('Quarterly review', { placeholder: 'title' })
```

### Your brand

Put the colours, fonts and logos of your brand in one folder, and let every deck read them from there. The package ships a `brand` folder with a dummy brand to start from:

```bash
npx pptforge init            # copies the dummy brand to ./brand, never over an existing folder
npx pptforge brand-check     # checks hex colours, logo files and the contrast of every text pair
```

Edit `brand/brand.json` and replace the logos in `brand/logos/`, then build decks from it:

```js
import PPTForge from 'pptforge'
import { applyBrand, loadBrand } from './brand/brand.mjs'

const brand = await loadBrand()
const pptx = new PPTForge()
applyBrand(pptx, brand) // theme, fonts, and the masters BRAND_CONTENT and BRAND_COVER
pptx.addSlide({ masterName: 'BRAND_COVER', title: 'Quarterly review' })
pptx.addSlide({ masterName: 'BRAND_CONTENT', title: 'Revenue grew 24%' })
  .addText('Key point', { x: 0.8, y: 1.7, w: 6, h: 1, fontSize: 24, color: brand.color('primary') })
```

`examples/brand-deck.mjs` uses every role. To rebrand, change `brand.json` and run the scripts again: no deck types a colour of its own. [`brand/README.md`](brand/README.md) explains the roles and what to do when the brand changes. It has a section for AI agents too, who must take assets from this folder and put new ones there.

### Sections, notes and slide options

```js
pptx.addSection({ title: 'Results' })

const results = pptx.addSlide({ sectionTitle: 'Results' })
results.background = { color: 'F4F6FB' } // or { gradient }, { pattern }, { path } or { data }, optionally with `transparency`
results.transition = { type: 'push', direction: 'left', duration: 0.8 }
results.addNotes('Mention the new partner channel.')
results.hidden = true
```

The `morph` transition moves objects from where they were on the previous slide. Give an object the same `objectName` on both slides, starting with `!!`. Versions of PowerPoint without morph fade instead:

```js
pptx.addSlide().addShape('ellipse', { x: 1, y: 3, w: 1, h: 1, fill: 'accent1', objectName: '!!ball' })

const after = pptx.addSlide().addShape('ellipse', { x: 10, y: 2, w: 3, h: 3, fill: 'accent2', objectName: '!!ball' })
after.transition = { type: 'morph', duration: 1.5 }
```

A background image covers the slide without changing its proportions. Use `sizing: 'stretch'` to stretch it instead.

A `hyperlink` can open a `url`, jump to a `slide`, or control the slide show with an `action`: `next`, `previous`, `first`, `last` or `end`. Links can lead to web pages, e-mail addresses and phone numbers. Other kinds are left out with a warning, because PowerPoint opens whatever a link points at. Allow more with `pptx.linkSchemes.push('file')`, which is the one for files next to the presentation.

### HTML tables

In the browser, an HTML table can be converted to slides together with its colors, borders, alignment and column widths:

<!-- skip-test -->
```js
const pptx = new PPTForge()
pptx.tableToSlides('sales') // id of the <table>, or the element itself
await pptx.writeFile({ fileName: 'sales.pptx' })
```

[`examples/browser.html`](examples/browser.html) is a complete page that does this.

### Presentation settings

```js
pptx.title = 'Annual report'
pptx.author = 'Finance team'
pptx.company = 'Example Inc.'
pptx.subject = 'FY 2026'
pptx.keywords = 'finance, annual'
pptx.theme = { headFontFace: 'Georgia', bodyFontFace: 'Arial', colors: { accent1: '2F6FED', accent2: '12A594' } }
pptx.rtlMode = false
pptx.lang = 'en-US' // for spell checking and screen readers. Text and charts can have their own `lang`
pptx.firstSlideNumber = 1
```

Objects using `pptx.SchemeColor` follow the colors of the theme, also when someone changes it in PowerPoint.

| `pptx.layout` | Size (inches) |
| --- | --- |
| `LAYOUT_16x9` (default) | 10 × 5.625 |
| `LAYOUT_16x10` | 10 × 6.25 |
| `LAYOUT_4x3` | 10 × 7.5 |
| `LAYOUT_WIDE` | 13.33 × 7.5 |

For any other size, define your own layout:

```js
pptx.defineLayout({ name: 'A4', width: 11.69, height: 8.27 })
pptx.layout = 'A4'
```

## Checks and warnings

A script cannot see its slides, so PPTForge looks for what usually goes wrong:

```js
const draft = pptx.addSlide({ title: 'Draft' })
draft.addText('A sentence which is far too long for the small box which it was given', { x: 1, y: 1, w: 2, h: 0.4, fontSize: 24 })
draft.addChart('bar', [{ name: 'Sales', labels: ['Europe', 'Asia'], values: [4, 7] }], { x: 9, y: 2, w: 6, h: 4, altText: 'Asia sold 7 million, Europe 4 million' })

console.table(pptx.checkLayout()) // severity, rule, message, slide and object
```

| Rule | Found when |
| --- | --- |
| `text-overflow` | Text needs more space than its box has. `fit: 'shrink'` lets PowerPoint make it smaller |
| `off-slide` | Text, an image, chart or table is partly outside of the slide |
| `overlap` | Two objects are partly on top of each other, or a shape without text is a quarter to three quarters on top of content. This is a `tip`, as it can be on purpose. Shapes inside each other, slight overlaps, lines and `decorative` shapes are left alone |
| `small-text` | A `fontSize` below 10 points in text, table cells or chart labels, which is hard to read in a room. This is a `tip` |

Objects in groups are checked like the others, also when the group is turned with `rotate` (groups in groups too). Connectors are followed along the way they are drawn (straight, elbow and curved): a line through other content is an `overlap` tip. Images from a local `path` are measured (Node.js 20.16 or 22.3 and later). Slide masters in use are checked once each: their issues have `master` instead of `slide`, so `LayoutIssue.slide` is optional, and slide content partly on top of master content is a tip on the slide. Only PowerPoint can measure text exactly, so these are estimates which stay silent when in doubt. An empty list is a good sign, not a proof. Shapes without text are only looked at for the `overlap` rule, and objects marked as `decorative` are left alone.

Options which do not exist, and values which cannot be used, give a warning which tells where the problem is:

<!-- skip-test -->
```js
slide.addText('Hello', { fontsize: 24 })
// Slide 1: addText(): unknown option `fontsize`. Did you mean `fontSize`?

PPTForge.onWarning = (message) => { throw new Error(message) } // stop at the first one
PPTForge.onWarning = (message) => warnings.push(message)       // or collect them
PPTForge.onWarning = null                                      // back to console.warn

pptx.onWarning = (message) => warnings.push(message)          // the warnings of this presentation only
```

`PPTForge.onWarning` is for the whole program. A server which makes presentations for several people at the same time gives each presentation its own `pptx.onWarning`, so the warnings of one request do not end up with another. A warning is always one line.

## Accessibility

```js
const overview = pptx.addSlide({ title: 'Sales by region' })
overview.addShape('rect', { x: 0, y: 0, w: '100%', h: 0.1, fill: 'accent1', decorative: true })
overview.addChart('bar', [{ name: 'Sales', labels: ['Europe', 'Asia'], values: [4, 7] }], { x: 1, y: 1, w: 8, h: 4, altText: 'Asia sold 7 million, Europe 4 million' })

console.table(pptx.checkAccessibility()) // severity, rule, message, slide and object
```

- **`title`** fills the title placeholder of the slide master. Without such a placeholder, the title is only there for screen readers and the outline.
- **`altText`** describes an object, and `decorative` tells screen readers to skip it. For a diagram or illustration made of many shapes, set `pptx.decorativeShapes = true` before adding them: shapes and connectors without text and without `altText` are then decoration, and only pictures, charts and media need a description one by one. Give `altText` to the shape or group which carries meaning.
- **`checkAccessibility()`** looks for missing titles, descriptions and table headers, merged cells, meaningless section names, and text with too little contrast. It follows the [rules](https://support.microsoft.com/office/rules-for-the-accessibility-checker-651e08f2-0fc3-4e10-aaca-74b4a67101c1) of the Accessibility Checker in PowerPoint, but does not check captions and reading order. Contrast is measured for text on its own solid fill, and for text on the solid background of its slide or master when no other object is behind it. Text on an image, a gradient or another object is not measured.
- **Slide masters** are the background of their slides: people see what is on them, but screen readers skip it. Their text is checked for contrast, and reported as a tip (`master-content`) because it is not read out. Put what matters on the slides, or in a placeholder.

## Exporting

| Method | Result |
| --- | --- |
| `writeFile({ fileName })` | Saves to disk (Node.js) or starts a download (browser), and resolves to the file name |
| `write({ outputType })` | Resolves to the content: `blob`, `arraybuffer`, `uint8array`, `base64`, `binarystring` or `nodebuffer` |
| `stream()` | Resolves to a web `ReadableStream`, such as for a `Response` |

`write()` returns a `blob` by default. Files are compressed. All three accept `compression: false`, which is faster but creates files that are several times larger.

Serving a presentation over HTTP:

<!-- skip-test -->
```js
import { createServer } from 'node:http'
import { Readable } from 'node:stream'
import PPTForge from 'pptforge'

createServer(async (req, res) => {
  try {
    const pptx = new PPTForge()
    pptx.addSlide().addText('Created on request', { x: 1, y: 1, w: 8, h: 1 })
    const stream = await pptx.stream()

    res.writeHead(200, {
      'Content-Type': 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
      'Content-Disposition': 'attachment; filename="report.pptx"',
    })
    Readable.fromWeb(stream).pipe(res)
  } catch (error) {
    console.error(error)
    res.writeHead(500).end()
  }
}).listen(3000)
```

Frameworks based on web standards can use `return new Response(await pptx.stream(), { headers })`.

### Loading files safely

> [!CAUTION]
> In Node.js, image and media `path` values are read from disk or fetched by your server. A path from a user or a language model could point at any file or internal address.

Set `pptx.loadMedia` to decide what can be loaded. It gets the `path`, and returns the content of the file:

<!-- skip-test -->
```js
import { readFile } from 'node:fs/promises'
import path from 'node:path'

const ASSETS = path.resolve('assets')

pptx.loadMedia = async (source) => {
  const file = path.resolve(ASSETS, source)
  if (!file.startsWith(ASSETS + path.sep)) throw new Error('Only files in assets/ can be used')
  return readFile(file)
}
```

PPTForge itself only uses a loaded file which it recognizes as an image (PNG, JPEG, GIF, SVG, WebP, BMP, TIFF, EMF or WMF), audio or video. Anything else is refused without repeating its content, whatever the file is called. To use another kind of file, give its content as `data`.

| Limit | Value |
| --- | --- |
| Files loaded at the same time | 6 |
| Time without data before a download stops | 30 seconds |
| Size of one file | 1 GB |
| Size of all files of a presentation | 2 GB |

When one file cannot be used, the other downloads stop. In Node.js, only regular files are read, so no folders, pipes or devices. There is no limit on the total time, and redirects are followed: set `pptx.loadMedia` when you need either. [SECURITY.md](SECURITY.md) lists what is and is not checked.

## Limitations

- PPTForge creates presentations. It does not open or edit existing `.pptx` files.
- Slide transitions are supported, but animations of objects are not.
- Newer chart types, such as waterfall, treemap and funnel, are not supported.
- Node.js has no canvas, so the PNG fallback stored next to an SVG is a placeholder there. Apps that support SVG show the real image, and older ones show the placeholder. Browsers create a proper fallback.
- Text is measured by estimate, because font metrics are not available. If `autoPage` breaks too early or too late, adjust `autoPageCharWeight` and `autoPageLineWeight`. `checkLayout()` uses the same estimates.
- `tableToSlides()` needs a DOM, so it only works in browsers.
- A connector inside a group which is rotated turns with that group. Add it to the slide itself when one of its ends is outside of the group.
- Sizes have limits which real presentations stay far below: 100,000 cells and 1,000 columns in a table, 255 series and a million values in a chart, 8 levels of chart labels, 100 colors in a gradient, and 100 tab stops.

## Questions and answers

### What is PPT as code?

PPT as code (or presentation as code) means that a script describes the slides, and a program creates the PowerPoint file from it. The script lives in Git next to the rest of your work, so a change is reviewed as a diff, and the deck is built again when its data changes. PPTForge does this with JavaScript, and the result is a normal `.pptx` file which people can still edit.

### How do I create a PowerPoint file with JavaScript?

Install PPTForge, create a presentation with `new PPTForge()`, add slides with `addSlide()`, and save it with `writeFile()`. The [quick start](#quick-start) is a complete example of 6 lines.

### Can ChatGPT, Claude, Gemini or another AI create PowerPoint files with PPTForge?

Yes. An assistant or agent which can run Node.js writes a script with PPTForge and runs it. Others can describe the slides as JSON, which [the website](https://gyan-sharma.github.io/pptforge/#json) or a small script of your own turns into a file. [The guide for AI agents](docs/ai-agents.md) explains both.

### Can people edit the slides afterwards?

Yes. Text, charts, tables, shapes and connectors are native PowerPoint objects. Charts contain a workbook with their numbers, so people can change those too.

### Do I need PowerPoint, or an account?

No. PPTForge writes the file itself. It needs no PowerPoint, no account and no API key, and it does not send your data anywhere.

### Does it work in the browser?

Yes. Load one script or use a bundler, and the file is created on the device of the visitor. It works with React, Vue, Svelte and plain HTML, because it does not depend on a framework.

### Can PPTForge open or change an existing presentation?

No. It only creates new files. Use a slide master to repeat your own design in every presentation.

### Is PPTForge an alternative to PptxGenJS?

Yes. PPTForge started from the PptxGenJS code and is its actively maintained successor, so the main methods have the same names. As of 16 December 2026, PptxGenJS had its last release (4.0.1) on 26 June 2025, with 240 open issues and 84 open pull requests. PPTForge adds layout and accessibility checks, warnings for misspelled options, attached connectors, SVG shapes, a brand folder, a command line and a skill for AI agents. [The comparison](docs/comparison.md) has the details.

### How do I use my company's colours, fonts and logo?

Run `npx pptforge init` to get a `brand` folder, put your colours, fonts and logos in `brand.json` and `logos/`, and check them with `npx pptforge brand-check`. Decks take everything from that folder, so a new brand means changing one place. See [Your brand](#your-brand).

### Is there a command line?

Yes. `npx pptforge build deck.mjs` runs a deck script, `npx pptforge preview deck.pptx` makes a picture of each slide, and `init`, `brand-check` and `skill` set up a project. See [Command line](#command-line).

### Is PPTForge free for commercial use?

Yes. It is open source under the [MIT license](LICENSE), which allows commercial use.

## Development

```bash
git clone https://github.com/gyan-sharma/pptforge.git
cd PPTForge
npm install
npm run check
```

| Command | |
| --- | --- |
| `npm run check` | Lint, build, type check and test |
| `npm run names` | Update the list of option names, after changing `types/index.d.ts` |
| `npm run dev` | Rebuild on change |
| `npm test` | Run the tests against `dist/` |
| `npm run example` | Create `examples/showcase.pptx` |
| `npm run decks` | Create the presentations which CI validates, in `tools/decks/` |
| `npm run site` | Create the website in `_site/` |
| `npm run images` | Recreate the images of this README and of the example decks (needs LibreOffice, Poppler and WebP) |

```text
src/pptforge.ts       Presentation: slides, sections, masters and export methods
src/slide.ts         Slide methods
src/objects.ts       Validates input and adds objects to slides
src/accessibility.ts Accessibility checker
src/layout-check.ts  Layout checker
src/option-names.ts  Names of all options, generated from the types
src/export.ts        Puts all files of a presentation in a ZIP archive
src/media.ts         Loads images, audio and video
src/chart/           Charts and their embedded workbooks
src/table/           Table grid, paging and HTML tables
src/xml/             Slides, text, tables, masters, theme and package files
src/utils/           XML, units and colors
types/index.d.ts     Public type definitions, also used by the source code
skills/pptforge/      Instructions for AI agents which create presentations
tools/images/        Creates the images of this README, with PPTForge
tools/site/          Website, published with every change of `main`
tools/validate/      Validator using the Open XML SDK of Microsoft
```

[Notes on the PowerPoint format](docs/pptx-format.md) explains the rules behind the XML, with links to the documentation of Microsoft and LibreOffice.

Bug reports and pull requests are welcome. [CONTRIBUTING.md](CONTRIBUTING.md) explains how changes are proposed, and who merges them. [CHANGELOG.md](CHANGELOG.md) lists what changed in each version.

## License

[MIT](LICENSE). See the license file for copyright notices.
