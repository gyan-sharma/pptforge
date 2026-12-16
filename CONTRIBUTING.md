# Contributing

Everyone is welcome to report problems, suggest features and propose changes. Please follow the [code of conduct](CODE_OF_CONDUCT.md), and report [security problems in private](SECURITY.md).

## Who decides what

| | Everyone | [@gyan-sharma](https://github.com/gyan-sharma), the maintainer |
| --- | :---: | :---: |
| Open issues, and comment | ✓ | ✓ |
| Fork the repository, and open pull requests | ✓ | ✓ |
| Review pull requests | ✓ | ✓ |
| Approve and merge pull requests | | ✓ |
| Change or delete branches and tags of this repository | | ✓ |
| Publish releases, on GitHub and npm | | ✓ |

The `main` branch is protected: a change needs a pull request, passing checks and the approval of the maintainer. A change can be declined, even if the code is good, when it does not fit the project. To avoid wasted work, open an issue first for anything larger than a fix.

## Proposing a change

1. [Fork the repository](https://github.com/gyan-sharma/pptforge/fork) and create a branch in your fork.
2. Make the change as described below, and push it to your fork.
3. Open a pull request. Explain why the change is needed, and how you tested it.
4. The checks of a pull request from outside start once the maintainer has approved them. Fix what they find.
5. The maintainer reviews it, and may ask for changes. After that it is merged as one commit with your name.

By opening a pull request, you agree that your contribution is published under the [MIT license](LICENSE) of this project.

Did an AI tool help you? That is fine, and [AGENTS.md](AGENTS.md) has instructions for it. You are responsible for the result: understand every line, test it yourself, and say so in the pull request.

## Reporting a bug

Open an issue with the smallest script that shows the problem, what you expected, and where you opened the file (for example PowerPoint for Mac 16.90 or Google Slides). If PowerPoint offers to repair a file, please say so and attach it.

## Making a change

1. Install Node.js 20 or later and run `npm install`.
2. Make your change in `src/`. If it adds or changes an option, update `types/index.d.ts` as well, give it a description, and run `npm run names`.
3. Add a test in `test/`. `exportDeck()` in `test/helpers.mjs` creates a file and checks that the package inside it is valid.
4. Use new options in `tools/decks/create.mjs` as well, so that CI validates them with the Open XML SDK of Microsoft.
5. Run `npm run check`.
6. Open the generated file in PowerPoint if your change affects what a slide looks like.
7. Add a line to [CHANGELOG.md](CHANGELOG.md) if people who use PPTForge will notice the change.

Commit the updated `dist/` and `types/` files with your change. They are part of the repository so that the package can be installed from GitHub and loaded from a CDN, and CI checks that they match the source.

## Good to know

- Option objects belong to the caller. Copy them before changing anything, so the same object can be used for several elements.
- Escape every user-supplied value that ends up in XML with `escapeXml()`. The `el()` and `textEl()` helpers in `src/utils/xml.ts` do so for attributes and text.
- Nothing may change while exporting. Relationships needed along the way go in the `XmlContext` of that export, so exporting twice gives the same file.
- PowerPoint is strict about element order and unique ids. An invalid file often opens fine in other apps, so read the [notes on the format](docs/pptx-format.md) when adding elements, and add their order to `ORDER` in `test/helpers.mjs`.
