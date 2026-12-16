# Security

Please [report security problems in private](https://github.com/gyan-sharma/pptforge/security/advisories/new), not as an issue. Include a small script that shows the problem, and what someone could do with it. Only the latest version gets fixes.

## Using PPTForge safely

PPTForge turns what you give it into a file. When that input comes from a user or a language model, three things need your attention:

- **Paths.** In Node.js, the `path` of an image, background or media file is read from disk or fetched by your server, with its access rights and from inside its network. PPTForge does not know which locations are yours to share. Never pass a path from outside without checking it, or set [`pptx.loadMedia`](README.md#loading-files-safely) so that only your own folder or host can be read. Also set it when you need to refuse redirects or internal addresses: the default loader follows redirects.
- **File names.** The `fileName` of `writeFile()` is a path on your disk. Do not build it from outside input without removing folders from it.
- **Code.** Do not run scripts written by a language model on your server outside of a sandbox. [Let it return JSON instead](docs/ai-agents.md#your-own-app).

## What PPTForge does

- Text, names, descriptions and links are escaped in the generated file. If you find a value which is not, that is a security problem.
- Links can only lead to `http`, `https`, `mailto` and `tel` addresses. Other kinds, such as `file:` and `javascript:`, are left out with a warning unless you add them to `pptx.linkSchemes`. PowerPoint opens what a link points at, so only allow what you need.
- A file which is loaded from a `path`, or returned by `pptx.loadMedia`, is only used when its content is recognized as an image (PNG, JPEG, GIF, SVG, WebP, BMP, TIFF, EMF or WMF), audio or video. Its name does not count. Text, web pages, JSON, databases, keys and anything else are refused, and their content is not repeated in the error. This makes it harder to read a secret through a `path`, but it is not a boundary: a file which really is an image, audio or video is embedded, and so is XML which is wrapped in an `<svg>` element.
- In Node.js, only regular files are read. A folder, pipe or device is refused before it is opened.
- Six files are loaded at the same time. A download stops after 30 seconds without data. A file can be 1 GB, and the files of one presentation 2 GB together. When one file cannot be used, the other downloads of that presentation stop.
- Sizes, counts and spans are checked, so that a small input cannot ask for a huge file or minutes of work: a table has at most 100,000 cells, a chart 255 series and a million values, a gradient 100 colors. Images are read with a limit on the work their content can ask for.
- A warning is one line. Line breaks and other control characters from the input are replaced by a space, so a name cannot add lines to your log.
- `pptx.onWarning` keeps the warnings of one presentation apart from those of others. Warnings repeat names and links from the input, so use it on a server instead of `PPTForge.onWarning`, which is shared by the whole process.
- Charts contain a workbook with their numbers. Text in it is stored as text, never as a formula.

## What it does not do

- It does not check what an image contains, and embeds SVG images as they are. PowerPoint does not run scripts in them, but other apps which open the file may treat them differently.
- It does not limit the number of slides or objects, the total time of an export, or the memory it uses. When input comes from outside, limit its size before you call PPTForge, and run the export with a time and memory limit of your own, for example in a worker.
- The default loader follows redirects, and does not look at where an address leads. An address which looks public can lead to one inside your network.
- The `link` of an online video has to be an `http` or `https` address. `pptx.linkSchemes` does not apply to it.
- Objects are read as they are given, including what they inherit. Parse input from outside with `JSON.parse`, and do not merge it into objects of your own with code which can change `Object.prototype`.
