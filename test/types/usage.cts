// Compiled by `npm run typecheck` to check the published type definitions (CommonJS)
import PPTForge = require('pptforge')

const pptx = new PPTForge()
const options: PPTForge.TextPropsOptions = { x: 1, y: 1 }
pptx.addSlide().addText('Hello', options)
