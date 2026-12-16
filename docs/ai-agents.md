# Create PowerPoint files with AI agents and LLMs

PPTForge lets a language model create real, editable PowerPoint files. The model writes plain JavaScript or JSON, and PPTForge turns it into a `.pptx`. This works with any model, because nothing in it depends on a specific one.

| Your situation | What to use |
| --- | --- |
| A coding agent on your computer, such as Claude Code, Codex, Cursor, GitHub Copilot or Gemini CLI | [The skill](#coding-agents) |
| A chat assistant which can run Node.js | [A prompt](#chat-assistants) |
| Your own app, in which a model creates presentations for users | [JSON from the model](#your-own-app) |

## Why this works well for models

- **Little to learn.** One object per slide, and methods such as `addText()`, `addChart()` and `addTable()`. Positions are in inches.
- **Errors explain themselves.** A wrong chart type or shape name is rejected with a message that says what is allowed, so a model can correct itself.
- **Guesses do not pass silently.** Models make up option names. An option which does not exist gets a warning with the one which was probably meant, and `PPTForge.onWarning` can turn warnings into errors.
- **Results can be checked.** `checkLayout()` finds text which does not fit and objects which are off the slide, and `checkAccessibility()` finds what is missing for screen readers. Both return a list with the slide, the object and how to fix it. LibreOffice turns the file into images the model can look at.
- **Every option is documented in the types**, which come with the package, so an agent can search them instead of guessing.
- **No service in between.** Files are created on your own computer or server, without an account or API key.

## Coding agents

[`skills/pptforge/SKILL.md`](../skills/pptforge/SKILL.md) has instructions, a tested template and the most common mistakes. It follows the open [Agent Skills](https://agentskills.io) format: a folder with Markdown, which any agent can read.

Copy the folder `skills/pptforge` to the place where your agent looks for skills. Its documentation says where that is. For Claude Code, it is `.claude/skills/` in your project:

```bash
npm install pptforge
mkdir -p .claude/skills && cp -r node_modules/pptforge/skills/pptforge .claude/skills/
```

For an agent without skills, add this to the `AGENTS.md` of your project. [Many tools](https://agents.md) read this file:

```markdown
## Presentations

Create PowerPoint files with the npm package `pptforge`.
Read node_modules/pptforge/skills/pptforge/SKILL.md before you start.
```

Then ask for what you need: *"Create a presentation of 6 slides from report.md for our management team. End with the decision we need."*

## Brand and command line

If the project has a `brand/` folder, it is the brand: the agent takes every colour, font and logo from `brand.json` through `brand.mjs`, and never types a hex value or redraws a logo. [`brand/README.md`](../brand/README.md) has the rules for agents. Set it up with:

```bash
npx pptforge init          # a brand folder with a dummy brand, to replace with your own
npx pptforge brand-check   # colours, logo files and contrast. Must end with "Brand is valid."
```

Agents can also run and look at their work without a project setup:

```bash
npx pptforge skill               # copies the skill to .claude/skills/pptforge
npx pptforge build deck.mjs      # runs a deck script, also where pptforge is not installed
npx pptforge preview deck.pptx   # one PNG for each slide, to look at
```

## Chat assistants

Assistants which can open links and run Node.js only need to know where to look:

```text
Create a PowerPoint presentation with the JavaScript library PPTForge.
First read https://raw.githubusercontent.com/gyan-sharma/pptforge/main/skills/pptforge/SKILL.md and follow it.

Topic:
Audience:
Number of slides:
Facts and numbers to use:
```

## Your own app

Do not run code written by a model on your server. Let the model return JSON instead, and create the slides yourself. Most model APIs can be told to follow a JSON schema.

Describe only the slides you want to support. For example:

```json
{
  "title": "Quarterly review",
  "slides": [
    {
      "title": "We grew faster than planned",
      "bullets": ["Revenue is 12% above plan", "Churn fell to 2.4%"],
      "notes": "Start with the result."
    },
    {
      "title": "June was our best month",
      "chart": {
        "type": "bar",
        "name": "Revenue ($k)",
        "labels": ["Apr", "May", "Jun"],
        "values": [61, 70, 82],
        "description": "Revenue grew from $61k to $82k"
      }
    }
  ]
}
```

A function turns this into a presentation. Colors, fonts and positions are yours, so every result looks right:

```js
import PPTForge from 'pptforge'

const CHARTS = ['bar', 'line', 'pie', 'doughnut']

export function createDeck ({ title, slides }) {
  const pptx = new PPTForge()
  pptx.layout = 'LAYOUT_WIDE'
  pptx.title = title
  pptx.defineSlideMaster({
    title: 'CONTENT',
    background: { color: 'F7F5FB' },
    objects: [{ placeholder: { options: { name: 'title', type: 'title', x: 0.8, y: 0.5, w: 11.7, h: 0.9, fontSize: 30, color: '1B1233', align: 'left', valign: 'middle', margin: 0 } } }],
  })

  for (const { title: heading, bullets = [], chart, notes } of slides) {
    const slide = pptx.addSlide({ masterName: 'CONTENT', title: heading })
    if (bullets.length > 0) {
      const runs = bullets.map((text) => ({ text, options: { bullet: true, breakLine: true } }))
      slide.addText(runs, { x: 0.8, y: 1.7, w: chart ? 4.5 : 11.7, h: 4.8, fontSize: 18, color: '1B1233', valign: 'top', margin: 0 })
    }
    if (chart) {
      const { type, name, labels, values, description } = chart
      if (!CHARTS.includes(type)) throw new Error(`Unknown chart type "${type}". Use one of: ${CHARTS.join(', ')}`)
      slide.addChart(type, [{ name, labels, values }], { x: bullets.length > 0 ? 5.8 : 0.8, y: 1.7, w: bullets.length > 0 ? 6.7 : 11.7, h: 4.8, title: name, altText: description })
    }
    if (notes) slide.addNotes(notes)
  }
  return pptx
}
```

Call `write()` on the result to get the file, or `writeFile()` to save it. Things to keep in mind:

- **Check the JSON** before you use it. A model can return something else than you asked for.
- **Limit lengths**, such as 6 bullets of 90 characters. Text does not shrink to fit its box. `pptx.checkLayout()` tells which text is too long, so you can ask the model for a shorter one.
- **Never use a `path` from the model** for images or media. PPTForge would read that file, or fetch that address, from your server. Use your own list of images, or set [`pptx.loadMedia`](../README.md#loading-files-safely) so that only your own folder can be read.
- **Links from the model** can only lead to web pages, e-mail addresses and phone numbers, unless you add other kinds to `pptx.linkSchemes`.
- **Give errors and warnings back to the model.** It can fix most of them when it sees the message. Collect the warnings of each presentation with `pptx.onWarning = (message) => warnings.push(message)`. On a server, use this instead of `PPTForge.onWarning`, which is shared by all requests.
- **Limit the work.** PPTForge limits the size of tables, charts and files, but not the number of slides or the time of an export. Limit the size of the JSON, and run the export with a time limit of your own.

## Getting better slides

- Give the model the facts. Without them it can make up numbers.
- Ask for an outline first, with one message per slide, and correct that before asking for the file.
- Let the model look at its slides. The skill explains how to turn them into images.
- Put your brand in the `brand` folder (`npx pptforge init`): colors, fonts, logos and contrast checks in `brand.json`. The skill tells agents to take every asset from there, and to put new ones there.
- Put your own brand colors, fonts and slide master into the template of the skill.
