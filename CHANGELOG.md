# Changelog

What changed in each version of PPTForge. Versions follow [semantic versioning](https://semver.org).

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
