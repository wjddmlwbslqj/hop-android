import { DEFAULT_CHAR_FORMAT, DEFAULT_PARA_FORMAT, type Block, type Inline, type ParagraphBlock } from '../model';
import { el, type XmlElement, type XmlNode } from '../xml';
import type { BlockWriteOptions, WriterContext } from './context';
import { paragraphElement } from './elements';
import type { ParaHeading } from './para-pr';
import { buildPicture } from './picture';
import { writeTableParagraph } from './table';

const NO_HEADING: ParaHeading = { type: 'NONE', idRef: 0, level: 0 };

export function writeBlocks(blocks: Block[], ctx: WriterContext, options: BlockWriteOptions): XmlElement[] {
  const paragraphs = blocks.map((block) => (block.kind === 'table'
    ? writeTableParagraph(block, ctx)
    : writeParagraph(block, ctx, options)));
  return paragraphs.length > 0 ? paragraphs : [writeParagraph(emptyParagraph(), ctx, options)];
}

export function emptyParagraph(): ParagraphBlock {
  return {
    kind: 'paragraph',
    para: { ...DEFAULT_PARA_FORMAT },
    inlines: [],
    markChar: { ...DEFAULT_CHAR_FORMAT },
    pageBreakBefore: false,
    list: null,
    outlineLevel: null,
  };
}

export function writeParagraph(block: ParagraphBlock, ctx: WriterContext, options: BlockWriteOptions): XmlElement {
  const paraPrId = ctx.refs.paraPr(block.para, headingFor(block, ctx));
  const runs = buildRuns(block.inlines, ctx);
  if (runs.length === 0) {
    runs.push(el('hp:run', { charPrIDRef: ctx.refs.charPr(block.markChar) }, [el('hp:t', {}, [], true)]));
  }
  return paragraphElement(ctx, paraPrId, options.allowPageBreaks && block.pageBreakBefore, runs);
}

function headingFor(block: ParagraphBlock, ctx: WriterContext): ParaHeading {
  if (!block.list) return NO_HEADING;
  const list = ctx.lists.get(block.list.listId);
  const level = list?.levels[block.list.level];
  if (!list || !level) return NO_HEADING;
  if (level.kind === 'bullet') {
    return { type: 'BULLET', idRef: ctx.refs.bullet(level.template || '•'), level: block.list.level };
  }
  return { type: 'NUMBER', idRef: ctx.refs.numbering(list), level: block.list.level };
}

/** Groups inlines into `hp:run`s per character shape; text, tabs and breaks share one `hp:t`. */
function buildRuns(inlines: Inline[], ctx: WriterContext): XmlElement[] {
  const runs: XmlElement[] = [];
  let run: XmlElement | null = null;
  let runCharId = -1;
  let text: XmlElement | null = null;
  const textElement = (): XmlElement => {
    if (!text) {
      text = el('hp:t');
      run!.children.push(text);
    }
    return text;
  };
  for (const inline of inlines) {
    // Fields and notes are only produced by the HWPX reader (export direction).
    if (inline.kind === 'field' || inline.kind === 'note') continue;
    const charId = ctx.refs.charPr(inline.char);
    if (!run || charId !== runCharId) {
      run = el('hp:run', { charPrIDRef: charId });
      runs.push(run);
      runCharId = charId;
      text = null;
    }
    if (inline.kind === 'text') appendText(textElement(), inline.text);
    else if (inline.kind === 'tab') textElement().children.push(el('hp:tab', { width: 0, leader: 0, type: 1 }));
    else if (inline.kind === 'lineBreak') textElement().children.push(el('hp:lineBreak'));
    else {
      const picture = ctx.pictures.get(inline.imageId);
      if (!picture) continue;
      run.children.push(buildPicture(inline, picture, ctx.nextInstanceId()));
      text = null;
    }
  }
  return runs;
}

function appendText(target: XmlElement, value: string): void {
  const last: XmlNode | undefined = target.children[target.children.length - 1];
  if (typeof last === 'string') target.children[target.children.length - 1] = last + value;
  else target.children.push(value);
}
