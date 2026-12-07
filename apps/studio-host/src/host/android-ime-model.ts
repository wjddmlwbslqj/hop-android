/**
 * Pure text logic for the Android native IME surface.
 *
 * The surface is a real textarea that mirrors the paragraph around the caret so Gboard and
 * Samsung Keyboard see surrounding text. The IME edits the textarea natively; these helpers turn
 * those native edits into document edits. Offsets named "scalar" count Unicode scalar values
 * (what the rhwp core counts); everything else is a UTF-16 offset (what textareas count).
 */

export interface TextDiff {
  /** UTF-16 offset in the previous text where the change starts. */
  from: number;
  removed: string;
  inserted: string;
}

export interface SurfaceSnapshot {
  value: string;
  /** UTF-16 selection offsets. */
  selStart: number;
  selEnd: number;
}

export interface MirrorWindow {
  /** Scalar offset of the first mirrored character in the paragraph. */
  start: number;
  /** Scalar count of paragraph characters left out after the mirrored text. */
  tailSkip: number;
}

export type ImeEditStep =
  | { kind: 'caret'; at: number }
  | { kind: 'select'; from: number; to: number }
  | { kind: 'text'; text: string }
  | { kind: 'enter' }
  | { kind: 'backspace' }
  | { kind: 'delete' };

export type BeforeInputAction = 'native' | 'enter' | 'backspace' | 'delete';

export interface ScalarRange {
  from: number;
  to: number;
}

export const MIRROR_RADIUS = 256;
const MIRROR_SLACK = 32;
const MIRROR_MAX_SPAN = MIRROR_RADIUS * 4;
const NEWLINE_ONLY = /^(?:\r\n|\r|\n)$/;
const WORD_CHAR = /[\p{L}\p{N}\p{M}_]/u;

function isHighSurrogate(code: number): boolean {
  return code >= 0xd800 && code <= 0xdbff;
}

function isLowSurrogate(code: number): boolean {
  return code >= 0xdc00 && code <= 0xdfff;
}

export function scalarLength(text: string): number {
  let count = 0;
  for (const _char of text) count += 1;
  return count;
}

export function utf16ToScalar(text: string, utf16Offset: number): number {
  const clamped = Math.max(0, Math.min(utf16Offset, text.length));
  return scalarLength(text.slice(0, clamped));
}

export function scalarToUtf16(text: string, scalarOffset: number): number {
  let scalars = 0;
  let index = 0;
  while (index < text.length && scalars < scalarOffset) {
    index += isHighSurrogate(text.charCodeAt(index)) && isLowSurrogate(text.charCodeAt(index + 1)) ? 2 : 1;
    scalars += 1;
  }
  return index;
}

export function normalizeNewlines(text: string): string {
  return text.includes('\r') ? text.replace(/\r\n?/g, '\n') : text;
}

/**
 * Common prefix/suffix diff. When the change is ambiguous (typing into a run of equal
 * characters), `preferredPos` decides where the change sits, so the document caret lands where
 * the textarea caret is. Surrogate pairs are never split.
 */
export function findDiff(prev: string, next: string, preferredPos: number): TextDiff | null {
  const minLen = Math.min(prev.length, next.length);
  let from = 0;
  while (from < minLen && prev.charCodeAt(from) === next.charCodeAt(from)) from += 1;
  if (from === minLen && prev.length === next.length) return null;
  let toPrev = prev.length;
  let toNext = next.length;
  while (toPrev > 0 && toNext > 0 && prev.charCodeAt(toPrev - 1) === next.charCodeAt(toNext - 1)) {
    toPrev -= 1;
    toNext -= 1;
  }
  if (toPrev < from && prev.length < next.length) {
    const move = preferredPos <= from && preferredPos >= toPrev ? from - preferredPos : 0;
    from -= move;
    toNext = from + (toNext - toPrev);
    toPrev = from;
  } else if (toNext < from) {
    const move = preferredPos <= from && preferredPos >= toNext ? from - preferredPos : 0;
    from -= move;
    toPrev = from + (toPrev - toNext);
    toNext = from;
  }
  if (from > 0 && isHighSurrogate(prev.charCodeAt(from - 1))) from -= 1;
  if (toPrev < prev.length && isLowSurrogate(prev.charCodeAt(toPrev))) {
    toPrev += 1;
    toNext += 1;
  }
  return { from, removed: prev.slice(from, toPrev), inserted: next.slice(from, toNext) };
}

/** Text between a fixed head and tail, or null when the IME rewrote outside that region. */
export function extractCompositionText(value: string, head: string, tail: string): string | null {
  if (value.length < head.length + tail.length) return null;
  if (!value.startsWith(head) || !value.endsWith(tail)) return null;
  return value.slice(head.length, value.length - tail.length);
}

function windowFits(paraLength: number, selStart: number, selEnd: number, current: MirrorWindow): boolean {
  const end = paraLength - current.tailSkip;
  if (current.start < 0 || current.tailSkip < 0 || current.start > end) return false;
  if (selStart < current.start || selEnd > end) return false;
  if (current.start > 0 && selStart - current.start < MIRROR_SLACK) return false;
  if (end < paraLength && end - selEnd < MIRROR_SLACK) return false;
  return end - current.start <= MIRROR_MAX_SPAN;
}

/**
 * Picks which part of a long paragraph to mirror. The current window is kept while the caret
 * stays inside it, so ordinary typing never rewrites the textarea (which restarts the IME).
 */
export function chooseMirrorWindow(
  paraLength: number,
  selStart: number,
  selEnd: number,
  current: MirrorWindow | null,
): MirrorWindow {
  if (current && windowFits(paraLength, selStart, selEnd, current)) return current;
  const start = Math.max(0, selStart - MIRROR_RADIUS);
  const end = Math.min(paraLength, selEnd + MIRROR_RADIUS);
  return { start, tailSkip: Math.max(0, paraLength - end) };
}

function planDeletion(prev: SurfaceSnapshot, diff: TextDiff, from: number, count: number): ImeEditStep[] {
  const collapsed = prev.selStart === prev.selEnd;
  if (collapsed && count === 1 && prev.selStart === diff.from + diff.removed.length) {
    return [{ kind: 'caret', at: from + 1 }, { kind: 'backspace' }];
  }
  if (collapsed && count === 1 && prev.selStart === diff.from) {
    return [{ kind: 'caret', at: from }, { kind: 'delete' }];
  }
  return [{ kind: 'select', from, to: from + count }, { kind: 'backspace' }];
}

/**
 * Turns a native textarea change into document steps, in scalar offsets relative to the
 * mirrored text. Newlines become paragraph splits; a textarea newline is never inserted as text.
 */
export function planSurfaceEdit(prev: SurfaceSnapshot, next: SurfaceSnapshot): ImeEditStep[] {
  const diff = findDiff(prev.value, next.value, Math.min(prev.selStart, next.selEnd));
  if (!diff) return [];
  const from = utf16ToScalar(prev.value, diff.from);
  const removedCount = scalarLength(diff.removed);
  const inserted = normalizeNewlines(diff.inserted);
  if (!inserted) return removedCount > 0 ? planDeletion(prev, diff, from, removedCount) : [];
  const steps: ImeEditStep[] = removedCount > 0
    ? [{ kind: 'select', from, to: from + removedCount }]
    : [{ kind: 'caret', at: from }];
  inserted.split('\n').forEach((segment, index) => {
    if (index > 0) steps.push({ kind: 'enter' });
    if (segment) steps.push({ kind: 'text', text: segment });
  });
  return steps;
}

/** Decides which `beforeinput` events the document must handle instead of the textarea. */
export function planBeforeInput(
  inputType: string,
  data: string | null,
  selection: { selStart: number; selEnd: number; length: number },
  composing: boolean,
): BeforeInputAction {
  if (inputType === 'insertParagraph' || inputType === 'insertLineBreak') return 'enter';
  if (inputType === 'insertText' && data !== null && NEWLINE_ONLY.test(data)) return 'enter';
  if (composing || selection.selStart !== selection.selEnd) return 'native';
  if (inputType.startsWith('delete') && inputType.endsWith('Backward') && selection.selStart === 0) {
    return 'backspace';
  }
  if (inputType.startsWith('delete') && inputType.endsWith('Forward') && selection.selEnd >= selection.length) {
    return 'delete';
  }
  return 'native';
}

/** Word around a scalar offset, for long-press selection. */
export function wordRangeAt(text: string, scalarOffset: number): ScalarRange | null {
  const chars = [...text];
  const isWord = (index: number) => index >= 0 && index < chars.length && WORD_CHAR.test(chars[index]);
  let anchor = scalarOffset;
  if (!isWord(anchor)) anchor -= 1;
  if (!isWord(anchor)) return null;
  let from = anchor;
  let to = anchor + 1;
  while (isWord(from - 1)) from -= 1;
  while (isWord(to)) to += 1;
  return { from, to };
}

export function sameSnapshot(a: SurfaceSnapshot | null, b: SurfaceSnapshot | null): boolean {
  if (!a || !b) return a === b;
  return a.value === b.value && a.selStart === b.selStart && a.selEnd === b.selEnd;
}

export interface SurfaceBox {
  left: number;
  top: number;
  width: number;
  height: number;
  fontSize: number;
}

/**
 * Places the surface on the document caret (in #scroll-content coordinates, like `.caret`).
 * It stays narrow so the textarea's own caret, which the IME and Chrome's scroll-into-view
 * follow, is never far from the document caret.
 */
export function computeSurfaceBox(
  rect: { x: number; y: number; height: number },
  zoom: number,
  pageLeft: number,
  pageTop: number,
): SurfaceBox {
  const scale = zoom > 0 ? zoom : 1;
  const height = Math.max(12, rect.height * scale);
  return {
    left: pageLeft + rect.x * scale,
    top: pageTop + rect.y * scale,
    width: Math.min(160, Math.max(24, height * 2)),
    height,
    fontSize: Math.max(8, Math.round(height * 0.8)),
  };
}
