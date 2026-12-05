import PptxGenJS, { type AlignH, type PresSlide, type TableCell, type TableProps } from 'pptxgenjs-plus'
import type PptxGenJSType from 'pptxgenjs-plus'

const presentation = new PptxGenJS()
const slide: PresSlide = presentation.addSlide()
declare const cell: PptxGenJS.TableCell
declare const cellFromTypeImport: PptxGenJSType.TableCell
declare const namedCell: TableCell
declare const tableOpts: TableProps
declare const align: AlignH

void slide
void cell
void cellFromTypeImport
void namedCell
void tableOpts
void align
