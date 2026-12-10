import { findOleStream, parseOleDirectory } from '../../core/ole2';
import type { ConversionNotice } from '../../core/format-conversion';
import type { PresentationDeck, SlideElement } from '../model/slide-model';
import { RT } from './ppt-legacy-records';

const SLIDE_LIST_INSTANCE = 0;
const NOTES_LIST_INSTANCE = 2;

function countNotice(name: string, count: number): ConversionNotice[] {
  return count > 0 ? [{ key: `hop.pptLegacy.${name}`, params: { count } }] : [];
}

const countElements = (deck: PresentationDeck, test: (el: SlideElement) => boolean) =>
  deck.slides.reduce((sum, slide) => sum + slide.elements.filter(test).length, 0);

const countSlides = (deck: PresentationDeck, test: (slide: PresentationDeck['slides'][number]) => boolean) =>
  deck.slides.filter(test).length;

/** What `writeLegacyPptBytes` cannot store for this deck; the list is shown before and after a .pptx -> .ppt save. */
export function pptExportLosses(deck: PresentationDeck): ConversionNotice[] {
  const hasText = countElements(deck, (el) => el.kind === 'text' || el.kind === 'shape') > 0;
  return [
    ...countNotice('lossPictures', countElements(deck, (el) => el.kind === 'image')),
    ...countNotice('lossTables', countElements(deck, (el) => el.kind === 'table')),
    ...countNotice('lossCharts', countElements(deck, (el) => el.kind === 'chart')),
    ...countNotice('lossShapes', countElements(deck, (el) => el.kind === 'shape')),
    ...countNotice('lossRotation', countElements(deck, (el) => el.rotation !== 0)),
    ...countNotice('lossNotes', countSlides(deck, (slide) => slide.notes.trim() !== '')),
    ...countNotice('lossBackgrounds', countSlides(deck, (slide) => Boolean(slide.bg || slide.bgGradient))),
    ...countNotice('lossTransitions', countSlides(deck, (slide) => slide.transition !== 'none')),
    ...countNotice('lossAnimations', countElements(deck, (el) => el.animation !== 'none')),
    ...(hasText ? [{ key: 'hop.pptLegacy.lossTextFormatting' }] : []),
    { key: 'hop.pptLegacy.lossTheme' },
  ];
}

interface LegacyListCounts {
  slides: number;
  notes: number;
}

function scanSlideLists(view: DataView, start: number, end: number, counts: LegacyListCounts): void {
  let cursor = start;
  while (cursor + 8 <= end) {
    const verInst = view.getUint16(cursor, true);
    const type = view.getUint16(cursor + 2, true);
    const bodyEnd = Math.min(end, cursor + 8 + view.getUint32(cursor + 4, true));
    if (type === RT.slideListWithText) {
      const persisted = countChildren(view, cursor + 8, bodyEnd, RT.slidePersistAtom);
      if (verInst >> 4 === SLIDE_LIST_INSTANCE) counts.slides = persisted;
      if (verInst >> 4 === NOTES_LIST_INSTANCE) counts.notes = persisted;
    } else if ((verInst & 0x0f) === 0x0f && type === RT.document) {
      scanSlideLists(view, cursor + 8, bodyEnd, counts);
    }
    cursor = bodyEnd;
  }
}

function countChildren(view: DataView, start: number, end: number, type: number): number {
  let count = 0;
  for (let cursor = start; cursor + 8 <= end; cursor += 8 + view.getUint32(cursor + 4, true)) {
    if (view.getUint16(cursor + 2, true) === type) count += 1;
  }
  return count;
}

/** What the text-only legacy reader left out when `bytes` (a .ppt) became `deck`; shown on a .ppt -> .pptx save. */
export function legacyImportLosses(bytes: Uint8Array, deck: PresentationDeck): ConversionNotice[] {
  const ctx = parseOleDirectory(bytes);
  const stream = ctx ? findOleStream(ctx, 'PowerPoint Document') : null;
  const counts: LegacyListCounts = { slides: 0, notes: 0 };
  if (stream) scanSlideLists(new DataView(stream.buffer, stream.byteOffset, stream.byteLength), 0, stream.byteLength, counts);
  const pictures = ctx ? findOleStream(ctx, 'Pictures') : null;
  return [
    { key: 'hop.pptLegacy.importTextOnly' },
    ...(pictures && pictures.byteLength > 0 ? [{ key: 'hop.pptLegacy.importPictures' }] : []),
    ...countNotice('importNotes', counts.notes),
    ...countNotice('importEmptySlides', Math.max(0, counts.slides - deck.slides.length)),
  ];
}
