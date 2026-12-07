import type { Block } from '../model';
import type { DocxWarning } from '../warnings';
import { childElements, findDescendants, type XmlElement } from '../xml';
import { MAX_NESTING, type HwpxReaderContext, type ParagraphScope } from './context';

/** Drawing objects that may carry a text box (`hp:drawText`). */
const SHAPES = new Set([
  'hp:rect', 'hp:ellipse', 'hp:arc', 'hp:polygon', 'hp:curve', 'hp:line', 'hp:connectLine', 'hp:container',
]);

const DROPPED: Record<string, DocxWarning> = {
  'hp:equation': 'docx:equations-dropped',
  'hp:chart': 'docx:charts-dropped',
  'hp:ole': 'docx:objects-dropped',
  'hp:video': 'docx:objects-dropped',
  'hp:btn': 'docx:objects-dropped',
  'hp:radioBtn': 'docx:objects-dropped',
  'hp:checkBtn': 'docx:objects-dropped',
  'hp:comboBox': 'docx:objects-dropped',
  'hp:listBox': 'docx:objects-dropped',
  'hp:edit': 'docx:objects-dropped',
  'hp:scrollBar': 'docx:objects-dropped',
};

/**
 * Run-level objects other than text, tables and pictures. Equations, charts,
 * OLE and form objects are dropped with a warning; shapes are dropped too, but
 * text written in them is kept as paragraphs after the anchor paragraph.
 */
export function readObject(element: XmlElement, ctx: HwpxReaderContext, scope: ParagraphScope): Block[] {
  const dropped = DROPPED[element.name];
  if (dropped) {
    ctx.warnings.add(dropped);
    return [];
  }
  if (!SHAPES.has(element.name)) return [];
  const textBoxes = findDescendants(element, 'hp:drawText');
  if (textBoxes.length === 0) {
    ctx.warnings.add('docx:shapes-dropped');
    return [];
  }
  ctx.warnings.add('docx:text-boxes-flattened');
  if (element.name === 'hp:container') ctx.warnings.add('docx:shapes-dropped');
  if (scope.depth >= MAX_NESTING) {
    ctx.warnings.add('docx:nesting-too-deep');
    return [];
  }
  const inner: ParagraphScope = { depth: scope.depth + 1, body: false };
  return textBoxes.flatMap((box) => childElements(box, 'hp:subList')
    .flatMap((subList) => ctx.readParagraphs(subList, inner)));
}
