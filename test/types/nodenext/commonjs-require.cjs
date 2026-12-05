const PptxGenJS = require('pptxgenjs-plus')

const presentation = new PptxGenJS()
const slide = presentation.addSlide()
/** @type {PptxGenJS.TableCell} */
const cell = { text: 'hello' }
slide.addTable([[cell]])
