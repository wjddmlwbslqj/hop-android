import type { Block } from '../model';
import { el, type XmlElement } from '../xml';
import type { BlockScope, DocxWriterContext } from './context';
import { writeParagraph } from './paragraph';
import { writeTable } from './table';

export interface BlockListOptions {
  /** Drop a page break on the first block (a section break already starts a new page). */
  suppressLeadingBreak?: boolean;
}

/** Paragraphs and tables of one container, in order. */
export function writeBlockList(
  blocks: Block[], scope: BlockScope, ctx: DocxWriterContext, options: BlockListOptions = {},
): XmlElement[] {
  const breaksAllowed = scope.story === 'body' && !scope.inCell;
  const out: XmlElement[] = [];
  blocks.forEach((block, index) => {
    if (block.kind === 'table') {
      // Word joins tables that touch; HWP keeps them apart with their own paragraphs.
      if (out.length > 0 && out[out.length - 1].name === 'w:tbl') out.push(tableSeparator());
      out.push(writeTable(block, ctx, scope));
      return;
    }
    const leading = index === 0 && (options.suppressLeadingBreak ?? false);
    const pageBreakBefore = breaksAllowed && block.pageBreakBefore && !leading;
    out.push(writeParagraph(block, pageBreakBefore, ctx, scope));
  });
  return out;
}

/** Near-invisible paragraph that keeps two consecutive tables separate. */
function tableSeparator(): XmlElement {
  return el('w:p', {}, [el('w:pPr', {}, [
    el('w:spacing', { 'w:line': 20, 'w:lineRule': 'exact' }),
    el('w:rPr', {}, [el('w:sz', { 'w:val': 2 }), el('w:szCs', { 'w:val': 2 })]),
  ])]);
}

/** Puts `sectPr` into the paragraph mark of `paragraph` (it must be the last child of `w:pPr`). */
export function attachSectionProperties(paragraph: XmlElement, sectPr: XmlElement): void {
  const first = paragraph.children[0];
  if (typeof first === 'object' && first.name === 'w:pPr') first.children.push(sectPr);
  else paragraph.children.unshift(el('w:pPr', {}, [sectPr]));
}
