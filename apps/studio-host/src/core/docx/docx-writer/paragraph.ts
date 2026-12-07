import type { CharFormat, FieldInline, Inline, NoteInline, ParagraphBlock } from '../model';
import { el, type XmlElement, type XmlNode } from '../xml';
import type { BlockScope, DocxWriterContext } from './context';
import { drawingElement } from './drawing';
import { paragraphProperties } from './para-props';
import { runProperties } from './run-props';

const FIELD_INSTRUCTIONS: Record<FieldInline['field'], string> = { page: ' PAGE ', numPages: ' NUMPAGES ' };

/**
 * `w:p` for a model paragraph. `pageBreakBefore` is decided by the caller,
 * which knows whether a break is meaningful where the paragraph sits.
 */
export function writeParagraph(
  block: ParagraphBlock, pageBreakBefore: boolean, ctx: DocxWriterContext, scope: BlockScope,
): XmlElement {
  const numId = block.list ? ctx.numIds.get(block.list.listId) : undefined;
  const pPr = paragraphProperties({
    para: block.para,
    pageBreakBefore,
    numbering: block.list && numId !== undefined ? { numId, level: Math.min(8, Math.max(0, block.list.level)) } : null,
    outlineLevel: block.outlineLevel === null ? null : Math.min(8, Math.max(0, block.outlineLevel)),
    markRunProps: runProperties(block.markChar, ctx.baseChar),
  });
  const content = block.inlines.flatMap((inline) => inlineContent(inline, ctx, scope));
  return el('w:p', {}, [...(pPr ? [pPr] : []), ...content]);
}

function inlineContent(inline: Inline, ctx: DocxWriterContext, scope: BlockScope): XmlElement[] {
  switch (inline.kind) {
    case 'text': {
      const pieces = textContentElements(inline.text);
      return pieces.length > 0 ? [run(inline.char, pieces, ctx)] : [];
    }
    case 'tab': return [run(inline.char, [el('w:tab')], ctx)];
    case 'lineBreak': return [run(inline.char, [el('w:br')], ctx)];
    case 'image': {
      const drawing = drawingElement(inline, ctx, scope);
      return drawing ? [run(inline.char, [drawing], ctx)] : [];
    }
    case 'field': return [fieldElement(inline, ctx)];
    case 'note': return noteReference(inline, ctx, scope);
  }
}

export function run(char: CharFormat, content: XmlElement[], ctx: DocxWriterContext): XmlElement {
  const rPr = runProperties(char, ctx.baseChar);
  return el('w:r', {}, [...(rPr ? [rPr] : []), ...content]);
}

/** Splits text into `w:t`, `w:tab` and `w:br` so control characters never reach `w:t`. */
export function textContentElements(text: string): XmlElement[] {
  const out: XmlElement[] = [];
  for (const piece of text.split(/(\t|\r\n|\n|\r)/)) {
    if (piece === '') continue;
    if (piece === '\t') out.push(el('w:tab'));
    else if (/^[\r\n]+$/.test(piece)) out.push(el('w:br'));
    else out.push(textElement(piece));
  }
  return out;
}

function textElement(text: string): XmlElement {
  const preserve = /^\s|\s$|\s\s/.test(text);
  return el('w:t', preserve ? { 'xml:space': 'preserve' } : {}, [text]);
}

/** Live PAGE / NUMPAGES field with a cached result for consumers that do not update fields. */
function fieldElement(field: FieldInline, ctx: DocxWriterContext): XmlElement {
  const cached: XmlNode[] = [run(field.char, [textElement('1')], ctx)];
  return el('w:fldSimple', { 'w:instr': FIELD_INSTRUCTIONS[field.field] }, cached);
}

/** Foot/endnote reference run; notes only exist in the main body (HWP has none elsewhere either). */
function noteReference(note: NoteInline, ctx: DocxWriterContext, scope: BlockScope): XmlElement[] {
  if (scope.story !== 'body') return [];
  const id = ctx.notes.add(note.note, note.blocks);
  const reference = note.note === 'footnote' ? 'w:footnoteReference' : 'w:endnoteReference';
  const char: CharFormat = { ...note.char, verticalPosition: 'superscript' };
  return [run(char, [el(reference, { 'w:id': id })], ctx)];
}
