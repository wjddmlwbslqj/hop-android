/**
 * Pure building blocks shared by the Hangul toolbar commands and the Word ribbon:
 *
 *  - which command id belongs to which quick style / margin preset,
 *  - the character-format payload of a quick style (ONE builder, no DOM, no engine),
 *  - the page definition produced by a margin preset,
 *  - which paragraphs a heading style has to cover.
 *
 * The engine side (reading paragraph lengths, executing the operation) lives in style-presets.ts.
 */
import type { CharProperties, DocumentPosition } from '@/upstream/core';
import type { WordMarginPreset, WordQuickStylePreset } from '../word-ribbon-config';

export type QuickStyleId = WordQuickStylePreset['id'];
export type MarginPresetId = WordMarginPreset['id'];

export const QUICK_STYLE_IDS: readonly QuickStyleId[] = ['normal', 'h1', 'h2', 'h3'];
export const MARGIN_PRESET_IDS: readonly MarginPresetId[] = ['normal', 'narrow', 'wide'];

export function quickStyleCommandId(id: QuickStyleId): string {
  return `format:style-${id}`;
}

export function marginPresetCommandId(id: MarginPresetId): string {
  return `page:margin-${id}`;
}

/**
 * Character format of a quick style. `fontId` is the id the document gave the font; without it the
 * font is requested by family name (the engine resolves it). Italic is always reset so that
 * "Normal" really returns the paragraph to a plain look.
 */
export function buildQuickStylePayload(
  preset: Pick<WordQuickStylePreset, 'fontFamily' | 'fontSizeHu' | 'bold' | 'textColor'>,
  fontId?: number | null,
): Partial<CharProperties> {
  const payload: Partial<CharProperties> = {
    fontSize: preset.fontSizeHu,
    bold: preset.bold,
    italic: false,
    textColor: preset.textColor,
  };
  if (typeof fontId === 'number' && Number.isInteger(fontId) && fontId >= 0) payload.fontId = fontId;
  else payload.fontFamily = preset.fontFamily;
  return payload;
}

/** Page definition after a margin preset: all four margins replaced, every other field kept. */
export function buildMarginPageDef(
  def: Record<string, unknown>,
  preset: Pick<WordMarginPreset, 'topBottomHu' | 'leftRightHu'>,
): Record<string, unknown> {
  return {
    ...def,
    marginTop: preset.topBottomHu,
    marginBottom: preset.topBottomHu,
    marginLeft: preset.leftRightHu,
    marginRight: preset.leftRightHu,
  };
}

// --- paragraph span planning -------------------------------------------------------------------

interface CellPathEntryLike {
  controlIndex: number;
  cellIndex: number;
  cellParaIndex: number;
}

/** The structural subset of the upstream DocumentPosition this module reads. */
export type SpanPosition = Pick<DocumentPosition, 'sectionIndex' | 'paragraphIndex' | 'charOffset'> & {
  parentParaIndex?: number;
  controlIndex?: number;
  cellIndex?: number;
  cellParaIndex?: number;
  cellPath?: CellPathEntryLike[];
};

export interface ParagraphLengthReader {
  bodyLength(section: number, paragraph: number): number;
  /** `pathJson` is the cell path of the paragraph (innermost entry carries its paragraph index). */
  cellLength(section: number, parentParagraph: number, pathJson: string): number;
}

export type SpanFallbackReason = 'invalid-position' | 'mixed-containers' | 'cross-section' | 'cross-cell';

export type SpanPlan =
  | { kind: 'span'; start: SpanPosition; end: SpanPosition; empty: boolean }
  | { kind: 'fallback'; reason: SpanFallbackReason };

const MAX_SCANNED_PARAGRAPHS = 4096;

const isIndex = (value: unknown): value is number =>
  typeof value === 'number' && Number.isSafeInteger(value) && value >= 0 && value <= 0xffff_ffff;

function isCell(pos: SpanPosition): boolean {
  return pos.parentParaIndex !== undefined;
}

/** The cell address the engine edits: the nested path when present, else the flat fields. */
function cellPathOf(pos: SpanPosition): CellPathEntryLike[] | null {
  const path = pos.cellPath?.length
    ? pos.cellPath
    : [{ controlIndex: pos.controlIndex as number, cellIndex: pos.cellIndex as number, cellParaIndex: pos.cellParaIndex as number }];
  if (!path.every((e) => e && isIndex(e.controlIndex) && isIndex(e.cellIndex) && isIndex(e.cellParaIndex))) return null;
  return path.map((e) => ({ ...e }));
}

function sameCell(a: CellPathEntryLike[], b: CellPathEntryLike[]): boolean {
  if (a.length !== b.length) return false;
  return a.every((e, i) => e.controlIndex === b[i].controlIndex && e.cellIndex === b[i].cellIndex
    && (i === a.length - 1 || e.cellParaIndex === b[i].cellParaIndex));
}

function withCellPara(pos: SpanPosition, path: CellPathEntryLike[], para: number, charOffset: number): SpanPosition {
  const next = path.map((e) => ({ ...e }));
  next[next.length - 1].cellParaIndex = para;
  const out: SpanPosition = { ...pos, charOffset };
  if (pos.cellPath?.length) out.cellPath = next;
  if (next.length === 1) out.cellParaIndex = para;
  return out;
}

/**
 * True only when every paragraph of the span is provably empty. A span too long to scan cheaply is
 * reported as non-empty: the range command skips empty paragraphs anyway, so the only cost of the
 * conservative answer is formatting a (huge) range instead of staging a pending format.
 */
function spanIsEmpty(first: number, last: number, lastLength: number, lengthOf: (para: number) => number): boolean {
  if (lastLength > 0) return false;
  if (last - first > MAX_SCANNED_PARAGRAPHS) return false;
  for (let p = first; p < last; p += 1) {
    if (lengthOf(p) > 0) return false;
  }
  return true;
}

function planBodySpan(a: SpanPosition, b: SpanPosition, reader: ParagraphLengthReader): SpanPlan {
  if (a.sectionIndex !== b.sectionIndex) return { kind: 'fallback', reason: 'cross-section' };
  if (!isIndex(a.sectionIndex) || !isIndex(a.paragraphIndex) || !isIndex(b.paragraphIndex)) {
    return { kind: 'fallback', reason: 'invalid-position' };
  }
  const first = Math.min(a.paragraphIndex, b.paragraphIndex);
  const last = Math.max(a.paragraphIndex, b.paragraphIndex);
  const sec = a.sectionIndex;
  const lastLength = reader.bodyLength(sec, last);
  return {
    kind: 'span',
    start: { sectionIndex: sec, paragraphIndex: first, charOffset: 0 },
    end: { sectionIndex: sec, paragraphIndex: last, charOffset: lastLength },
    empty: spanIsEmpty(first, last, lastLength, (p) => reader.bodyLength(sec, p)),
  };
}

function planCellSpan(a: SpanPosition, b: SpanPosition, reader: ParagraphLengthReader): SpanPlan {
  if (a.sectionIndex !== b.sectionIndex || a.parentParaIndex !== b.parentParaIndex) {
    return { kind: 'fallback', reason: 'cross-cell' };
  }
  if (!isIndex(a.sectionIndex) || !isIndex(a.parentParaIndex)) return { kind: 'fallback', reason: 'invalid-position' };
  const pathA = cellPathOf(a);
  const pathB = cellPathOf(b);
  if (!pathA || !pathB) return { kind: 'fallback', reason: 'invalid-position' };
  if (!sameCell(pathA, pathB)) return { kind: 'fallback', reason: 'cross-cell' };
  const paraA = pathA[pathA.length - 1].cellParaIndex;
  const paraB = pathB[pathB.length - 1].cellParaIndex;
  const first = Math.min(paraA, paraB);
  const last = Math.max(paraA, paraB);
  const lengthOf = (para: number): number => {
    const path = pathA.map((e) => ({ ...e }));
    path[path.length - 1].cellParaIndex = para;
    return reader.cellLength(a.sectionIndex, a.parentParaIndex as number, JSON.stringify(path));
  };
  const lastLength = lengthOf(last);
  return {
    kind: 'span',
    start: withCellPara(a, pathA, first, 0),
    end: withCellPara(a, pathA, last, lastLength),
    empty: spanIsEmpty(first, last, lastLength, lengthOf),
  };
}

/**
 * The whole paragraphs a paragraph-level style has to cover: the caret's paragraph, or every
 * paragraph the (non-empty) selection touches. Body text and a single table cell / text box are
 * supported; anything else (selection across cells or sections, malformed positions) asks the
 * caller to fall back to the plain character-format path.
 */
export function planParagraphSpan(
  caret: SpanPosition,
  selection: { start: SpanPosition; end: SpanPosition } | null,
  reader: ParagraphLengthReader,
): SpanPlan {
  const a = selection?.start ?? caret;
  const b = selection?.end ?? caret;
  if (isCell(a) !== isCell(b)) return { kind: 'fallback', reason: 'mixed-containers' };
  return isCell(a) ? planCellSpan(a, b, reader) : planBodySpan(a, b, reader);
}
