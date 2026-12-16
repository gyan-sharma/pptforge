---
name: pptforge
description: Create PowerPoint presentations (.pptx) with JavaScript. Use when someone asks for a PowerPoint file, slide deck, pitch deck, slides or a report as .pptx, with text, native charts, tables, diagrams, images or speaker notes. Creates new files with the PPTForge library in Node.js or a browser. Cannot open or edit existing presentations.
license: MIT
compatibility: Needs Node.js 18 or later. LibreOffice and Poppler are optional, to look at the result.
---

# Create presentations with PPTForge

PPTForge writes real `.pptx` files. Charts, tables and shapes are native objects which people can edit in PowerPoint, not pictures.

## Workflow

0. **Brand.** If the project has a `brand/` folder, it is the brand: read `brand/README.md` and `brand/brand.json`, and take every color, font and logo through `brand/brand.mjs` (see "Brand" below).
1. **Plan** one message per slide, and write it as the title: "Churn fell by half", not "Churn". Use the facts you were given. Never make up numbers, and mark placeholders clearly.
2. **Install** with `npm install pptforge`.
3. **Write** one script, based on the template below. Keep colors, fonts and positions in constants.
4. **Run** it, with `node deck.mjs`, or `npx pptforge build deck.mjs` where pptforge is not installed next to the script. Errors and warnings say where the problem is and what to change, such as ``unknown option `fontsize`. Did you mean `fontSize`?``. Fix every one of them.
5. **Check** the output of `checkLayout()` and `checkAccessibility()`. Fix every `warning` and `error`, and read the tips. Empty lists mean that nothing was found.
6. **Look** at every slide, when LibreOffice is available. The checks are estimates and cannot judge a design. Fix text that does not fit, overlaps and empty areas, then look again:

   ```bash
   npx pptforge preview deck.pptx          # one PNG for each slide; --fonts <folder> for fonts LibreOffice does not find
   ```

   Without the command line helper: `soffice --headless --convert-to pdf deck.pptx` and `pdftoppm -r 80 -png deck.pdf slide`.

## Template

```js
import PPTForge from 'pptforge'

const INK = '1B1233'
const MUTED = '6B6285'
const ACCENT = 'C8683F'

const pptx = new PPTForge()
// Stop at the first mistake, such as an option which does not exist
pptx.onWarning = (message) => { throw new Error(message) }
pptx.layout = 'LAYOUT_WIDE' // 13.33 x 7.5 inches. Set this before adding anything
pptx.title = 'Quarterly review'
pptx.theme = { headFontFace: 'Georgia', bodyFontFace: 'Arial', colors: { accent1: ACCENT } }

pptx.defineSlideMaster({
  title: 'CONTENT',
  background: { color: 'F7F5FB' },
  objects: [{ placeholder: { options: { name: 'title', type: 'title', x: 0.8, y: 0.5, w: 11.7, h: 0.9, fontFace: 'Georgia', fontSize: 30, color: INK, align: 'left', valign: 'middle', margin: 0 }, text: 'Title' } }],
  slideNumber: { x: 11.9, y: 6.95, w: 0.6, h: 0.3, fontSize: 10, color: MUTED, align: 'right' },
})

// Text
const summary = pptx.addSlide({ masterName: 'CONTENT', title: 'We grew faster than planned' }) // fills the title placeholder
summary.addText(
  [
    { text: 'Revenue is 12% above plan', options: { bullet: true, breakLine: true } },
    { text: 'Churn fell from 4.1% to 2.4%', options: { bullet: true } },
  ],
  { x: 0.8, y: 1.7, w: 7, h: 1.6, fontSize: 18, color: INK, valign: 'top', margin: 0 }
)
summary.addNotes('Start with the result, then explain the reasons.')

// Chart
const growth = pptx.addSlide({ masterName: 'CONTENT', title: 'June was our best month so far' })
growth.addChart(
  'bar',
  [{ name: 'Revenue ($k)', labels: ['Apr', 'May', 'Jun'], values: [61, 70, 82], color: 'C9C2DB', pointColors: [undefined, undefined, ACCENT] }],
  { x: 0.8, y: 1.6, w: 11.7, h: 5, showValue: true, valAxisHidden: true, valGridLine: { style: 'none' }, catAxisLabelFontSize: 14, dataLabelFontSize: 14, altText: 'Bar chart: revenue grew from $61k in April to $82k in June' }
)

// Table
const regions = pptx.addSlide({ masterName: 'CONTENT', title: 'Europe grew the most' })
const head = (text) => ({ text, options: { bold: true, color: 'FFFFFF', fill: { color: INK } } })
regions.addTable(
  [[head('Region'), head('2025'), head('2026')], ['Europe', '$0.97M', '$1.18M'], ['Americas', '$1.24M', '$1.31M']],
  { x: 0.8, y: 1.7, w: 11.7, colW: [5.7, 3, 3], rowH: 0.5, headerRow: true, fontSize: 14, color: INK, valign: 'middle', border: { pt: 0.75, color: 'DCD6EA' }, altText: 'Revenue by region' }
)

// Diagram
const plan = pptx.addSlide({ masterName: 'CONTENT', title: 'Three steps until the launch' })
const steps = ['Design', 'Build', 'Launch']
steps.forEach((name, idx) => {
  plan.addText(name, { shape: 'roundRect', rectRadius: 0.12, x: 0.8 + idx * 4.2, y: 3, w: 3.3, h: 1.3, objectName: name, fill: { color: 'FFFFFF' }, line: { color: ACCENT, width: 1.5 }, fontSize: 18, color: INK, align: 'center', valign: 'middle' })
  if (idx > 0) plan.addConnector({ from: steps[idx - 1], to: name, line: { color: MUTED, width: 2, endArrowType: 'triangle' }, altText: `${steps[idx - 1]} comes before ${name}` })
})

console.table([...pptx.checkLayout(), ...pptx.checkAccessibility()]) // empty when nothing was found
await pptx.writeFile({ fileName: 'deck.pptx' })
```

## Brand

When the project has `brand/brand.json`, the deck has no colors, fonts or logos of its own:

```bash
npx pptforge brand-check   # must end with: Brand is valid.
```

- Use `loadBrand()` and `applyBrand(pptx, brand)` from `brand/brand.mjs`. They set the theme and define the masters `BRAND_CONTENT` and `BRAND_COVER`. Take colors with `brand.color('primary')`, chart colors with `brand.series`, and logos with `brand.logo('onLight')`.
- Never type a hex value, and never invent or redraw a logo. If a color or logo is missing, add it to the brand folder first, run `brand-check`, then use it.
- If the brand is still the dummy one (`name` is `Your Company`, the logo says `YOUR LOGO`), tell the user and ask for their logo and colors.
- When the user gives you brand assets or changes the brand, put them in `brand/`. No folder yet: `npx pptforge init`.

## Units and values

| What | Use |
| --- | --- |
| `x`, `y`, `w`, `h` | Inches, or a percentage of the slide such as `'50%'`. Never pixels |
| Font sizes, line widths, `margin` | Points. 72 points are 1 inch, so `margin: 8` is a good padding for a card |
| Colors | Six hex digits: `'C8683F'`. Theme colors: `'accent1'`, `'tx1'`, `'bg1'`. Shades: `'accent1+40%'` is lighter, `'accent1-25%'` is darker |
| `transparency` | 0 is opaque, 100 is invisible |
| Slide size | `LAYOUT_WIDE` 13.33 x 7.5, `LAYOUT_16x9` (default) 10 x 5.625, `LAYOUT_4x3` 10 x 7.5 |

## Which method to use

| Content | Method |
| --- | --- |
| Text, lists, cards, labels | `addText(text or runs, options)`, with `shape` for text inside a shape |
| Numbers to compare | `addChart(type, data, options)`: `bar`, `line`, `area`, `pie`, `doughnut`, `scatter`, `bubble`, `radar`. For horizontal bars, add `barDir: 'bar'` |
| Exact values | `addTable(rows, options)`, with `autoPage: true` for long ones |
| Steps, flows, org charts | `addText()` with an `objectName`, and `addConnector({ from, to })` |
| Pictures | `addImage({ path or data, x, y, w, h, altText, sizing, shape })` |
| Icons and drawings | `addShape('custGeom', { svgPath: 'M12 2 L22 21 H2 Z', viewBox: [24, 24], x, y, w, h, fill or line })`: the path data of an SVG image becomes an editable shape |
| Things that belong together | `addGroup((group) => { … })` |
| What the speaker says | `addNotes(text)` |

## Make text fit

Boxes do not grow with their text, so estimate before you place something:

- A character is about `fontSize / 144` inches wide, so `w` inches hold about `w * 144 / fontSize` characters. At 18 pt, 5 inches hold about 40.
- A line is about `fontSize / 60` inches high. At 18 pt, 3 lines need 0.9 inches.
- Without a `margin`, a box has 7.2 points (0.1 inches) of padding on its left and right, and 3.6 points at the top and bottom. Use `margin: 0` to line text up with other objects.

`checkLayout()` reports text which needs more space than its box (`text-overflow`), anything which is partly outside of the slide (`off-slide`), and text below 10 points (`small-text`), plus shapes without text which are partly on top of content (`overlap`, a tip). If text does not fit, shorten it or use another slide, before making the text smaller. Keep body text at 14 pt or more. `fit: 'shrink'` lets PowerPoint shrink a title of unknown length, but is no excuse for a paragraph.

## Design

- Use the same margins everywhere, and line things up with them. On `LAYOUT_WIDE`, content fits between x 0.8 and 12.5, and y 1.6 and 6.7.
- Choose one accent color, use it for what matters, and grays for the rest.
- Use two fonts at most. Georgia, Arial, Verdana and Trebuchet MS are on most computers. A custom font has to be installed where the deck is opened. For a weight such as semibold, set `fontWeight: 600` with the font name (`Figtree` becomes `Figtree SemiBold`), and install that face.
- LibreOffice previews show a serif font for a font it cannot find, also when PowerPoint will have it. Judge the layout, not the letters, and leave about 10 percent of spare room in text boxes.
- Vary the layout: a chart with one sentence, a large number, two columns, a diagram. Not only bullets.
- Label values directly, rather than using a legend and an axis. `dataLabels: ['', 'Launch']` on a series replaces values with your own text.
- Define a second slide master with a dark background for the cover and the last slide.

## Common mistakes

- `breakLine: true` goes on the last run of a line. `'\n'` in a text works as well.
- Every chart series needs `values`. Put `labels` on each series, and use `null` for a missing value.
- A `pie` shows one series. Use a `doughnut` for several, with a ring for each.
- For a chart over time, use `Date` objects as `labels` and a `catLabelFormatCode` such as `'mmm yy'`. Points are then placed by their date.
- A chart `title` or `legendPos` is shown as soon as you set it.
- `scatter` and `bubble` charts have the X values as their first series, and one or more series with Y values after it.
- Connectors find objects by `objectName`, which has to be unique on a slide.
- Objects are drawn in the order you add them. Add backgrounds first.
- `addSlide({ title })` is enough. Adding the title with `addText()` as well shows it twice.
- Every image, chart and shape without text needs an `altText`, or `decorative: true`. For a diagram or illustration made of many shapes, set `pptx.decorativeShapes = true` first: shapes and connectors without text or `altText` are then decoration. Give `altText` to what carries meaning, and to every picture and chart. Screen readers skip what is on a slide master, so a logo there needs neither.
- In Node.js, `path` reads local files and fetches URLs. Do not pass paths which come from untrusted input: set `pptx.loadMedia` to decide what can be loaded.
- Links lead to web pages, e-mail and phone numbers. Other kinds, such as links to files, are left out with a warning unless `pptx.linkSchemes` allows them.

## All options

The type definitions document every option with examples. Search them instead of guessing a name:

```bash
grep -n -A 12 "interface ChartOptions" node_modules/pptforge/types/index.d.ts
grep -n -i "trendline" node_modules/pptforge/types/index.d.ts
```

The [README](https://github.com/gyan-sharma/pptforge#guide) explains slide masters, sections, transitions, media and exporting.
