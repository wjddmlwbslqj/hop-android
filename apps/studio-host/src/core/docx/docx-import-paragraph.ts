import { codePointLength } from '../text-units';
import type { DocxImage, DocxParagraph } from './docx-model';
import { buildCharFormatPayload, buildParaFormatPayload, type ImportFormatContext } from './docx-import-format';

/** Import bookkeeping that spans paragraphs of one container (the body, or one table cell). */
export interface ParaImportState {
  /**
   * The paragraph payload the previous paragraph of this container carries. A paragraph created next to it
   * inherits that shape, so an identical payload needs no `applyParaFormat` (which re-lays-out the section).
   * `null` when the new paragraph does not inherit from its predecessor (first one, after a table or page break).
   */
  inheritedParaKey: string | null;
}

/**
 * A DOCX picture of a run is inline. The engine inserts it as a floating object anchored to the paper corner, which
 * piles every picture of a document onto the top-left of the page; make it flow with the text like Word does.
 */
function makeInline(ctx: ImportFormatContext, insertResult: string, fallbackPara: number): number | null {
  const doc = ctx.doc;
  try {
    const placed = JSON.parse(insertResult) as { ok?: boolean; paraIdx?: number; controlIdx?: number };
    if (placed.ok === false || typeof placed.controlIdx !== 'number') return null;
    if (typeof doc.setPictureProperties === 'function') {
      doc.setPictureProperties(0, placed.paraIdx ?? fallbackPara, placed.controlIdx, JSON.stringify({ treatAsChar: true }));
    }
    return placed.controlIdx;
  } catch {
    // keep the floating picture: the document is still complete, only the placement is less tidy
    return null;
  }
}

/** Raw text position of control `controlIdx`: what the engine compares a later insert offset with. */
function rawControlPosition(ctx: ImportFormatContext, para: number, controlIdx: number | null): number | undefined {
  if (controlIdx === null || typeof ctx.doc.getControlTextPositions !== 'function') return undefined;
  try {
    const positions = JSON.parse(ctx.doc.getControlTextPositions(0, para)) as number[];
    return typeof positions[controlIdx] === 'number' ? positions[controlIdx] : undefined;
  } catch {
    return undefined;
  }
}

/**
 * Insert the pictures of a paragraph after its text, left to right. The engine inserts a control BEFORE the first
 * control whose raw position is greater than the offset, and a control it just added to an empty paragraph reports
 * a raw position one past the previous one: inserting every picture at the plain text offset therefore reverses
 * them. Passing at least the raw position of the previous picture appends each one after it.
 */
function placePictures(
  ctx: ImportFormatContext,
  para: number,
  pictures: Array<{ offset: number; image: DocxImage }>,
): void {
  let previousRaw = 0;
  for (const { offset, image } of pictures) {
    const at = Math.max(offset, previousRaw);
    const inserted = ctx.doc.insertPicture(
      0,
      para,
      at,
      '[]',
      image.bytes,
      image.widthHu,
      image.heightHu,
      image.natWidthPx,
      image.natHeightPx,
      image.ext,
      image.alt,
    );
    const controlIdx = makeInline(ctx, inserted, para);
    previousRaw = rawControlPosition(ctx, para, controlIdx) ?? at;
  }
}

export function populateParagraph(
  ctx: ImportFormatContext,
  paraIdx: number,
  paragraph: DocxParagraph,
  state: ParaImportState,
): void {
  const doc = ctx.doc;
  const shape = JSON.stringify(buildParaFormatPayload(ctx, paragraph.style));
  if (state.inheritedParaKey !== shape) doc.applyParaFormat(0, paraIdx, shape);
  state.inheritedParaKey = shape;

  const pictures: Array<{ offset: number; image: DocxImage }> = [];
  let cursor = 0;
  for (const run of paragraph.runs) {
    if (run.image) pictures.push({ offset: cursor, image: run.image });
    if (run.text.length === 0) continue;
    const length = codePointLength(run.text);
    doc.insertText(0, paraIdx, cursor, run.text);
    doc.applyCharFormat(0, paraIdx, cursor, cursor + length, JSON.stringify(buildCharFormatPayload(ctx, run.style)));
    cursor += length;
  }
  if (cursor === 0) {
    // an empty paragraph still has to start from its own character shape, not the previous paragraph's
    const base = paragraph.baseRun ?? {};
    doc.applyCharFormat(0, paraIdx, 0, 0, JSON.stringify(buildCharFormatPayload(ctx, base)));
  }
  placePictures(ctx, paraIdx, pictures);
}
