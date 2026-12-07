import { el, type XmlElement } from '../xml';
import type { WriterContext } from './context';

export function paragraphElement(ctx: WriterContext, paraPrId: number, pageBreak: boolean, runs: XmlElement[]): XmlElement {
  return el('hp:p', {
    id: ctx.nextParagraphId(),
    paraPrIDRef: paraPrId,
    styleIDRef: 0,
    pageBreak: pageBreak ? 1 : 0,
    columnBreak: 0,
    merged: 0,
  }, runs);
}

export interface SubListOptions {
  vertAlign: 'TOP' | 'CENTER' | 'BOTTOM';
  textWidth?: number;
  textHeight?: number;
}

/** `<hp:subList>` holding cell/header/footer paragraphs. */
export function subListElement(paragraphs: XmlElement[], options: SubListOptions): XmlElement {
  return el('hp:subList', {
    id: '',
    textDirection: 'HORIZONTAL',
    lineWrap: 'BREAK',
    vertAlign: options.vertAlign,
    linkListIDRef: 0,
    linkListNextIDRef: 0,
    textWidth: options.textWidth ?? 0,
    textHeight: options.textHeight ?? 0,
    hasTextRef: 0,
    hasNumRef: 0,
  }, paragraphs);
}
