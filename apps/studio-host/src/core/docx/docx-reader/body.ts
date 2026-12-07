import type { Block, ParagraphBlock } from '../model';
import { childElements, firstChild, type XmlElement } from '../xml';
import type { BlockScope, ReaderContext } from './context';
import { readParagraph, type ParagraphResult } from './paragraph';
import { readTable } from './table';

/** Body-level children with content controls / custom XML wrappers unwrapped. */
export function blockChildren(container: XmlElement): XmlElement[] {
  const out: XmlElement[] = [];
  for (const child of childElements(container)) {
    if (child.name === 'w:sdt') out.push(...blockChildren(firstChild(child, 'w:sdtContent') ?? child));
    else if (child.name === 'w:customXml' || child.name === 'w:ins' || child.name === 'w:moveTo') out.push(...blockChildren(child));
    else out.push(child);
  }
  return out;
}

/** Accumulates blocks and applies Word's contextual spacing between same-style paragraphs. */
export class BlockSink {
  readonly blocks: Block[] = [];
  private previous: ParagraphResult | null = null;

  addParagraph(result: ParagraphResult, scope: BlockScope): void {
    const first = result.blocks[0];
    const last = this.previous?.blocks[this.previous.blocks.length - 1];
    if (first && last && this.previous && this.previous.styleKey === result.styleKey) {
      if (this.previous.contextualSpacing) last.para = { ...last.para, spaceAfter: 0 };
      if (result.contextualSpacing) first.para = { ...first.para, spaceBefore: 0 };
    }
    this.blocks.push(...result.blocks);
    this.previous = result.blocks.length > 0 ? result : this.previous;
    this.flushTrailing(scope);
  }

  addBlocks(blocks: Block[], scope: BlockScope): void {
    this.blocks.push(...blocks);
    this.previous = null;
    this.flushTrailing(scope);
  }

  private flushTrailing(scope: BlockScope): void {
    if (scope.trailing.length === 0) return;
    this.blocks.push(...scope.trailing.splice(0));
    this.previous = null;
  }
}

/** Reads paragraphs and tables of a container (cell, header, note, text box). */
export function readBlocks(container: XmlElement, ctx: ReaderContext, scope: BlockScope): Block[] {
  const sink = new BlockSink();
  for (const child of blockChildren(container)) readBlockInto(child, ctx, scope, sink);
  return sink.blocks;
}

export function readBlockInto(child: XmlElement, ctx: ReaderContext, scope: BlockScope, sink: BlockSink): void {
  if (child.name === 'w:p') sink.addParagraph(readParagraph(child, ctx, scope), scope);
  else if (child.name === 'w:tbl') sink.addBlocks(readTable(child, ctx, scope), scope);
  else if (child.name === 'w:altChunk') ctx.warnings.add('docx:shapes-dropped');
}

export function isParagraph(block: Block | undefined): block is ParagraphBlock {
  return block?.kind === 'paragraph';
}
