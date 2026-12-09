/**
 * Where a picture goes: resolve the editor cursor to a body paragraph and, for the own-paragraph
 * placement, carve an empty paragraph out of the text around it.
 *
 * Offset spaces of the engine (verified against the real WASM in doc-image-insert.wasm.test.ts):
 * the editor CURSOR is LOGICAL (arrow keys, hit-testing and the position `insertPicture` hands back all
 * count an inline control as one position), `splitParagraph` is logical too, while `insertPicture` takes a
 * TEXT offset. `logicalToTextOffset` converts. Treating the cursor as a text offset (the former behaviour)
 * made consecutive inserts split in front of the previous picture and land in reverse order (doc-01/jr-03).
 */

export interface InsertCursorPos {
  sectionIndex?: number;
  paragraphIndex?: number;
  charOffset?: number;
  /** present when the caret is inside a table cell or text box (the body paragraph holding it) */
  parentParaIndex?: number;
}

export interface AnchorReader {
  getSectionCount?(): number;
  getParagraphCount(sec: number): number;
  getParagraphLength(sec: number, para: number): number;
  /** text length plus one per inline control; absent on a text-only reader (then logical === text) */
  getLogicalLength?(sec: number, para: number): number;
  logicalToTextOffset?(sec: number, para: number, logicalOffset: number): number;
}

export type AnchorKind = 'cursor' | 'below-table' | 'document-end';

export interface InsertAnchor {
  sec: number;
  para: number;
  /** TEXT offset inside `para` (what `insertPicture` takes; meaningful for kind === 'cursor') */
  offset: number;
  /** LOGICAL offset inside `para` (the editor caret space; what `splitParagraph` takes) */
  logical: number;
  kind: AnchorKind;
}

function isIndex(value: unknown, limit: number): value is number {
  return typeof value === 'number' && Number.isInteger(value) && value >= 0 && value < limit;
}

function logicalLengthOf(reader: AnchorReader, sec: number, para: number, textLength: number): number {
  const logical = reader.getLogicalLength?.(sec, para);
  return typeof logical === 'number' && logical >= textLength ? logical : textLength;
}

function documentEnd(reader: AnchorReader): InsertAnchor | null {
  const sections = reader.getSectionCount?.() ?? 1;
  for (let sec = sections - 1; sec >= 0; sec -= 1) {
    const paragraphs = reader.getParagraphCount(sec);
    if (paragraphs > 0) {
      const para = paragraphs - 1;
      const offset = reader.getParagraphLength(sec, para);
      return { sec, para, offset, logical: logicalLengthOf(reader, sec, para, offset), kind: 'document-end' };
    }
  }
  return null;
}

/**
 * - caret in a body paragraph        -> that paragraph/offset ('cursor')
 * - caret in a table cell / text box -> the paragraph that owns the table ('below-table')
 * - no usable caret (or header/footer/footnote editing, which has its own coordinate space)
 *                                    -> end of the document ('document-end')
 */
export function resolveInsertAnchor(
  reader: AnchorReader,
  pos: InsertCursorPos | null | undefined,
  inSeparateCaretSpace: boolean,
): InsertAnchor | null {
  if (!pos || inSeparateCaretSpace) return documentEnd(reader);
  const sections = reader.getSectionCount?.() ?? 1;
  const sec = pos.sectionIndex;
  if (!isIndex(sec, sections)) return documentEnd(reader);
  const paragraphs = reader.getParagraphCount(sec);
  if (pos.parentParaIndex !== undefined) {
    return isIndex(pos.parentParaIndex, paragraphs)
      ? { sec, para: pos.parentParaIndex, offset: 0, logical: 0, kind: 'below-table' }
      : documentEnd(reader);
  }
  if (!isIndex(pos.paragraphIndex, paragraphs)) return documentEnd(reader);
  const length = reader.getParagraphLength(sec, pos.paragraphIndex);
  const logicalLength = logicalLengthOf(reader, sec, pos.paragraphIndex, length);
  const raw = typeof pos.charOffset === 'number' && Number.isFinite(pos.charOffset) ? Math.trunc(pos.charOffset) : logicalLength;
  const logical = Math.min(Math.max(0, raw), logicalLength);
  const converted = reader.logicalToTextOffset?.(sec, pos.paragraphIndex, logical);
  const offset = typeof converted === 'number' && Number.isFinite(converted) ? converted : logical;
  return { sec, para: pos.paragraphIndex, offset: Math.min(Math.max(0, offset), length), logical, kind: 'cursor' };
}

export interface ParagraphSplitter {
  getParagraphLength(sec: number, para: number): number;
  getLogicalLength?(sec: number, para: number): number;
  /** raw text position of every control of the paragraph, in control order (structural ones included) */
  getControlTextPositions?(sec: number, para: number): number[];
  splitParagraph(sec: number, para: number, logicalOffset: number): unknown;
}

export interface PictureTarget {
  para: number;
  /** TEXT offset handed to `insertPicture` */
  offset: number;
  /** LOGICAL caret offset of the insertion point (the picture is inserted at it) */
  logical: number;
}

/** Splits are only attempted on an engine that can do them; any failure aborts (the snapshot rolls back). */
function split(wasm: ParagraphSplitter, sec: number, para: number, logicalOffset: number): void {
  const raw = wasm.splitParagraph(sec, para, logicalOffset);
  const parsed = typeof raw === 'string' ? safeParse(raw) : raw;
  if (parsed && typeof parsed === 'object' && (parsed as { ok?: boolean }).ok === false) {
    throw new Error('splitParagraph rejected');
  }
}

function safeParse(text: string): unknown {
  try {
    return JSON.parse(text);
  } catch {
    return null;
  }
}

/**
 * `insertPicture` puts the control in front of the first control whose raw text position is greater than
 * the offset, and an EMPTY paragraph hands out raw positions 0, 1, 2 ... So a picture added behind other
 * inline pictures of an empty paragraph with offset 0 lands BETWEEN them. The offset therefore has to be at
 * least the raw position of the last control that sits before the caret.
 *
 * Controls before the caret = logical - text. Structural controls (section / column definition) are not part
 * of the logical model; they are the surplus of the control list over (logical length - text length).
 * The lifted offset may exceed the text length in an empty paragraph (raw positions 0, 1, 2 ...): the engine
 * accepts that, and it is the only way to append behind the pictures already there.
 */
function offsetBehindPreviousControls(
  wasm: ParagraphSplitter, sec: number, para: number, logical: number, textOffset: number,
): number {
  const before = logical - textOffset;
  if (before <= 0 || !wasm.getControlTextPositions) return textOffset;
  let positions: number[];
  try {
    positions = wasm.getControlTextPositions(sec, para);
  } catch {
    return textOffset;
  }
  const textLength = wasm.getParagraphLength(sec, para);
  const counted = (wasm.getLogicalLength?.(sec, para) ?? textLength) - textLength;
  const structural = Math.max(0, positions.length - counted);
  const last = positions[structural + before - 1];
  if (typeof last !== 'number' || !Number.isFinite(last)) return textOffset;
  return Math.max(textOffset, last);
}

/**
 * Makes sure the picture will be the only content of its paragraph:
 *   empty paragraph      -> use it
 *   caret at the start   -> split at 0, picture goes into the (now empty) original paragraph
 *   caret at the end     -> split at the end, picture goes into the new last paragraph
 *   caret in the middle  -> split twice at the caret, picture goes into the paragraph in between
 * Below a table the picture always gets a fresh paragraph after the owner paragraph.
 * The caret is LOGICAL: behind a picture-only paragraph it is "at the end", so the next picture follows it.
 */
export function prepareOwnParagraph(
  wasm: ParagraphSplitter,
  anchor: InsertAnchor,
  mode: 'own-paragraph' | 'inline',
): PictureTarget {
  const { sec, para } = anchor;
  const textLength = wasm.getParagraphLength(sec, para);
  const logicalLength = wasm.getLogicalLength?.(sec, para) ?? textLength;
  const own = (target: number): PictureTarget => ({ para: target, offset: 0, logical: 0 });

  if (anchor.kind === 'below-table') {
    split(wasm, sec, para, logicalLength);
    return own(para + 1);
  }
  if (mode === 'inline') {
    const logical = Math.min(logicalLength, Math.max(0, anchor.logical));
    return {
      para,
      offset: offsetBehindPreviousControls(wasm, sec, para, logical, anchor.offset),
      logical,
    };
  }
  if (logicalLength === 0) return own(para);

  const logical = Math.min(logicalLength, Math.max(0, anchor.logical));
  if (logical <= 0) {
    split(wasm, sec, para, 0);
    return own(para);
  }
  if (logical >= logicalLength) {
    split(wasm, sec, para, logicalLength);
    return own(para + 1);
  }
  split(wasm, sec, para, logical);
  split(wasm, sec, para, logical);
  return own(para + 1);
}
