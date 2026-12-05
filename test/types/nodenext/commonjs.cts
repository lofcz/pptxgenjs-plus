import PptxGenJS = require('pptxgenjs-plus')
import type { AlignH, PresSlide, TableCell, TableProps } from 'pptxgenjs-plus'

const presentation = new PptxGenJS()
const slide: PresSlide = presentation.addSlide()
declare const requiredCell: PptxGenJS.TableCell
declare const namedCell: TableCell
declare const tableOpts: TableProps
declare const align: AlignH

void slide
void requiredCell
void namedCell
void tableOpts
void align
