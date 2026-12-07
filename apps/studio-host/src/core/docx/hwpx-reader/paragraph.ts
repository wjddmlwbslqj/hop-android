import type { Block, CharFormat, Inline, ListDefinition, ListMembership, ParagraphBlock } from '../model';
import { attr, childElements, type XmlElement } from '../xml';
import type { HwpxReaderContext, ParagraphScope } from './context';
import type { ParaShape } from './para-shapes';
import { RunCollector } from './run-content';

/** Reads the `hp:p` children of a section or sub-list. */
export function readParagraphs(container: XmlElement, ctx: HwpxReaderContext, scope: ParagraphScope): Block[] {
  return childElements(container, 'hp:p').flatMap((p) => readParagraph(p, ctx, scope));
}

/**
 * One `hp:p` can become several blocks: floating tables anchored at it come
 * first, tables placed like characters split its text, and flattened text
 * boxes follow it.
 */
export function readParagraph(p: XmlElement, ctx: HwpxReaderContext, scope: ParagraphScope): Block[] {
  const shape = ctx.header.paras.get(attr(p, 'paraPrIDRef'));
  const collector = new RunCollector(ctx, scope, shape.format.align);
  for (const run of childElements(p, 'hp:run')) collector.readRun(run);
  const markChar = collector.markChar ?? ctx.header.chars.get(undefined);
  const hasTables = collector.floatingTables.length > 0 || collector.pieces.some((piece) => piece.kind === 'table');
  const ordered: Array<Block | Inline[]> = [...collector.floatingTables];
  for (const piece of collector.pieces) {
    if (piece.kind === 'table') ordered.push(piece.table);
    else if (piece.inlines.length > 0 || !hasTables) ordered.push(piece.inlines);
  }
  const textCount = ordered.filter(Array.isArray).length;
  const membership = listMembership(shape, ctx);
  let textIndex = 0;
  const blocks = ordered.map((entry): Block => {
    if (!Array.isArray(entry)) return entry;
    const block = paragraphBlock(shape, entry, markChar, textIndex, textCount);
    if (textIndex === 0) Object.assign(block, membership);
    textIndex += 1;
    return block;
  });
  if (scope.body && startsNewPage(p, shape, ctx)) markPageBreak(blocks, shape, markChar);
  return [...blocks, ...collector.trailing];
}

function paragraphBlock(shape: ParaShape, inlines: Inline[], markChar: CharFormat, index: number, count: number): ParagraphBlock {
  const { format } = shape;
  return {
    kind: 'paragraph',
    para: {
      ...format,
      tabStops: [...format.tabStops],
      spaceBefore: index === 0 ? format.spaceBefore : 0,
      spaceAfter: index === count - 1 ? format.spaceAfter : 0,
    },
    inlines,
    markChar,
    pageBreakBefore: false,
    list: null,
    outlineLevel: null,
  };
}

function startsNewPage(p: XmlElement, shape: ParaShape, ctx: HwpxReaderContext): boolean {
  if (attr(p, 'pageBreak') === '1' || shape.pageBreakBefore) return true;
  return attr(p, 'columnBreak') === '1' && ctx.columns <= 1;
}

/** A page break before a leading table needs a paragraph to carry it (the model's tables have no break flag). */
function markPageBreak(blocks: Block[], shape: ParaShape, markChar: CharFormat): void {
  const first = blocks[0];
  if (first?.kind === 'paragraph') {
    first.pageBreakBefore = true;
    return;
  }
  const carrier = paragraphBlock(shape, [], markChar, 0, 1);
  carrier.pageBreakBefore = true;
  carrier.para.spaceAfter = 0;
  blocks.unshift(carrier);
}

/** NUMBER/BULLET headings reference numbering/bullet shapes; OUTLINE uses the section's outline shape. */
function listMembership(shape: ParaShape, ctx: HwpxReaderContext): { list: ListMembership | null; outlineLevel: number | null } {
  const { type, idRef, level } = shape.heading;
  let definition: ListDefinition | null = null;
  if (type === 'NUMBER') definition = ctx.header.lists.numbering(idRef, 'number');
  else if (type === 'BULLET') definition = ctx.header.lists.bullet(idRef);
  else if (type === 'OUTLINE') definition = ctx.header.lists.numbering(ctx.outlineNumberingId, 'outline');
  const clamped = Math.min(level, 8);
  const outlineLevel = type === 'OUTLINE' ? clamped : null;
  if (!definition) return { list: null, outlineLevel };
  if (!ctx.lists.has(definition.id)) ctx.lists.set(definition.id, definition);
  return { list: { listId: definition.id, level: clamped }, outlineLevel };
}
