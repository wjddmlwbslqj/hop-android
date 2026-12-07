import { DEFAULT_PARA_FORMAT, type Alignment, type Inline, type ParagraphBlock } from '../model';
import { attr, type XmlElement } from '../xml';
import type { HwpxReaderContext } from './context';

export interface PageNumberParagraph {
  position: 'top' | 'bottom';
  block: ParagraphBlock;
}

/**
 * HWP's page-number control (`hp:pageNum`) draws the number at a fixed page
 * position. Word has no such control, so it becomes a header/footer paragraph
 * holding a PAGE field, e.g. "- 1 -" for `sideChar="-"`.
 */
export function pageNumberParagraph(pageNum: XmlElement, ctx: HwpxReaderContext): PageNumberParagraph | null {
  const pos = attr(pageNum, 'pos') ?? 'BOTTOM_CENTER';
  if (pos === 'NONE') return null;
  const char = ctx.header.chars.get('0');
  const side = (attr(pageNum, 'sideChar') ?? '').trim();
  const inlines: Inline[] = [{ kind: 'field', field: 'page', char }];
  if (side) inlines.unshift({ kind: 'text', text: `${side} `, char });
  if (side) inlines.push({ kind: 'text', text: ` ${side}`, char });
  return {
    position: pos.includes('TOP') ? 'top' : 'bottom',
    block: {
      kind: 'paragraph',
      para: { ...DEFAULT_PARA_FORMAT, align: alignment(pos), tabStops: [] },
      inlines,
      markChar: char,
      pageBreakBefore: false,
      list: null,
      outlineLevel: null,
    },
  };
}

function alignment(pos: string): Alignment {
  if (pos.endsWith('LEFT') || pos.startsWith('INSIDE')) return 'left';
  if (pos.endsWith('RIGHT') || pos.startsWith('OUTSIDE')) return 'right';
  return 'center';
}
