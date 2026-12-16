# Changelog

What changed in each version of PPTForge. Versions follow [semantic versioning](https://semver.org).

## 1.3.2

### New

- The command line can be installed with Homebrew: `brew install gyan-sharma/tap/pptforge`. After that it is `pptforge build deck.mjs`, without `npx`.

### Website

- The size of the picture which social networks show is the real one, 1280 by 640.

## 1.3.1

### Fixed

- `npx pptforge build` gives a script all of its arguments. Before, flags such as `--out report.pptx` were taken by the command line itself.
- `npx pptforge preview` removes the pictures of an earlier run, so a deck with fewer slides does not list old ones. It also removes its temporary LibreOffice profile, and says so when the folder for `--fonts` does not exist.
- `npx pptforge brand-check` explains a missing folder, a `brand.json` which is not valid JSON, and one without `colors` or `logos`, instead of showing a stack trace. A colour which is not a hex value no longer gives a contrast of `NaN`.
- A vertical tab in text, which is the line break within a paragraph of text copied from Word or PowerPoint, is a line break. Before, it was removed and the words around it were joined.
- `defineLayout()` with the name of the layout in use changes the size of the slides. Before, the old size was kept until `layout` was set again.
- A table cell with `NaN` or `Infinity` is left empty, with a warning, instead of showing that text.
- A scatter or bubble series with more values than there are X values gives a warning, as the values after the last X value cannot be drawn.

### New

- `npx pptforge --help` and `npx pptforge --version`.

### Website

- Six more guides: quick start, text, tables, images and media, slide masters, and saving the file. Every guide is also a Markdown file (such as `tables.md`), which `llms.txt` links to.
- `sitemap.xml` has the date of each page, `robots.txt` names the crawlers of AI assistants, and an address which does not exist shows a page with links.

## 1.3.0

The first release of PPTForge.

- **Presentations from a script.** Text, shapes, images, video and audio, tables which continue on the next slide, slide masters, sections, speaker notes and transitions, in Node.js and the browser.
- **Native charts.** Bar, line, area, pie, doughnut, scatter, bubble, radar and combo charts with trendlines and a secondary axis. People can edit the data in PowerPoint.
- **Diagrams.** Connectors which stay attached to their objects, groups, and custom shapes drawn from SVG path data.
- **Checks.** `checkLayout()` finds text which does not fit, objects which overlap or leave the slide, and small text. `checkAccessibility()` finds missing descriptions, slides without a title, tables without a header and low contrast.
- **Brand folder.** `brand/` holds colours, fonts and logos, and turns them into a theme and slide masters. `npx pptforge init` copies it to a project, and `npx pptforge brand-check` tests it.
- **Command line.** `npx pptforge build` runs a deck script, and `preview` makes a picture of each slide.
- **For AI agents.** A skill in `skills/pptforge/`, `llms.txt`, and errors which say what to do instead.
- **Types.** Written by hand, with a description for every option.
