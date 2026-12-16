# Your brand

This folder holds the colours, fonts and logos which your decks use. The files in it are **dummy**: a made-up company with a teal palette and a placeholder logo. Replace them with your own, and every deck built from this folder follows.

```
brand/
  brand.json     colours, fonts, logos, chart series order, and the text pairs to check
  brand.mjs      reads brand.json, and defines two slide masters (BRAND_CONTENT and BRAND_COVER)
  check.mjs      checks brand.json: hex colours, logo files, contrast of every text pair
  logos/         your logo files, as SVG or PNG
```

## Set it up

1. Copy this folder into your project, or ask for a clean copy: `npx pptforge init` (it never overwrites an existing `brand` folder).
2. Put your logos in `logos/` and point `logos` in `brand.json` at them. Set `logos.aspect` to the width divided by the height of the horizontal logo, or the logo is squashed.
3. Replace the values in `colors` and `fonts`.
4. Run `npx pptforge brand-check`. It fails when a colour is not a 6-digit hex value, a logo file is missing or does not have the `logos.aspect` which brand.json says (decks would squash it), a text pair in `textPairs` is below its contrast, or a chart series is below 3:1 on the background.
5. Build a deck: [`examples/brand-deck.mjs`](https://github.com/gyan-sharma/pptforge/blob/main/examples/brand-deck.mjs) shows every role in use. Copy it, run it with `npx pptforge build brand-deck.mjs`, open the file and look.

## Define and update your brand here, and nowhere else

Colours, fonts and logos are defined in `brand.json` and `logos/`. A deck never types a hex value or a logo path. When the brand changes, change it in this folder, run `npx pptforge brand-check`, and rebuild the decks. Decks that typed their own colours would each have to be found and edited.

### Colour roles

| Role | Use |
| --- | --- |
| `primary` | The one colour for what matters: key numbers, markers, the first chart series, links |
| `deep` | A dark version of the brand colour: cover background, table headers, dark panels |
| `secondary`, `tertiary` | Support the primary one. Second and third chart series, lines, arrows |
| `tint`, `surface` | Soft fills for cards, panels, alternate table rows |
| `ink` | Text and titles. Not pure black |
| `muted`, `line` | Secondary text and captions, borders and rules |
| `background`, `onDark` | Slide background, and text on `deep` or `primary` |
| `positive`, `negative`, `warning` | Status only, always with a word or an icon |

You may add roles. Every colour must be a 6-digit hex value without `#`.

### Fonts

Use fonts which are installed where the deck is opened. A weight such as semibold is the name of a font face, so set `fontFace: 'Figtree', fontWeight: 600` and install that face. If it is not installed, PowerPoint replaces it with another font.

### Contrast

`textPairs` lists which text colour is used on which background, with the contrast it needs (4.5 for normal text, 3 for large text). Add a pair whenever you start using a new combination. `brand-check` measures them, so a decision about colour never rests on how it looks on one screen.

## For AI agents

If this folder exists in the project, it is the brand. Before you make a deck:

1. Read `brand.json`. Its `rules` say how the brand is used.
2. Take every colour, font and logo from `brand.json` through `brand.mjs` (`loadBrand()`, `applyBrand()`, `brand.color('ink')`, `brand.series`, `brand.logo('onLight')`). Never type a hex value, and never invent or redraw a logo. If a colour or logo you need is missing, add it here first, run `npx pptforge brand-check`, then use it.
3. If the brand is still the dummy one (`name` is `Your Company`, the logo says `YOUR LOGO`), tell the user, and ask for their logo and colours before you make a deck for them.
4. When the user gives you brand assets or changes the brand, put them in this folder. Do not leave them in the deck script, a download folder or the chat.
5. Run `npx pptforge brand-check` after any change here. It must end with `Brand is valid.`
6. Check the deck with `checkLayout()` and `checkAccessibility()`, as the skill says.
