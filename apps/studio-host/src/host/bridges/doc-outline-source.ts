/**
 * Document -> outline source: the thin, wasm-facing reader behind "Create slides from document".
 *
 * It walks the paragraphs of an open Hangul (hwp/hwpx) or Word (docx) document (all three live in the same
 * engine) and returns them in document order as headings (the same detection the headings panel uses,
 * `extractDocumentHeadings`) and non-empty body paragraphs with list / level flags when the engine exposes
 * them. No DOM, no i18n, no `@upstream` import, and nothing is ever logged (it handles document text).
 *
 * Large documents: the walk is chunked (`chunkSize` paragraphs per step) so the async driver can hand the
 * thread back to the UI between slices, and it is capped (paragraph count, total characters, characters per
 * paragraph, wall-clock budget). A cap never throws: the result says what was left out (`capped`).
 */
import { extractDocumentHeadings, type HeadingsWasmLike } from '../wordcraft/headings-core';
import { collapseWhitespace, stripGlyphMarker } from '../../presentation/model/slide-text';

/** The engine surface used here; every optional method may be missing on older engines. */
export interface DocOutlineWasmLike extends HeadingsWasmLike {
  getParaPropertiesAt?(sec: number, para: number): unknown;
}

export type DocOutlineEntry =
  | {
      kind: 'heading';
      level: 1 | 2 | 3;
      text: string;
      /** Found by the numbering / bold heuristics, not by font size. */
      auto: boolean;
    }
  | {
      kind: 'paragraph';
      text: string;
      /** The paragraph is a list item (engine list flag, or a leading bullet / dash glyph). */
      listed: boolean;
      /** List nesting, 0 = top. */
      level: number;
    };

export interface DocOutlineCaps {
  /** Reason the walk ended early; false for each cap that was not hit. */
  paragraphs: boolean;
  chars: boolean;
  time: boolean;
  /** At least one paragraph was shortened to `maxParagraphChars`. */
  paragraphText: boolean;
}

export interface DocOutlineSource {
  entries: DocOutlineEntry[];
  paragraphsTotal: number;
  paragraphsScanned: number;
  capped: DocOutlineCaps;
  cancelled: boolean;
}

export interface DocOutlineProgress {
  scanned: number;
  total: number;
}

export interface DocOutlineOptions {
  /** Paragraphs inspected at most (all sections together). Default 20000. */
  maxParagraphs?: number;
  /** Body characters kept at most. Default 400000. */
  maxChars?: number;
  /** Characters kept per paragraph. Default 3000. */
  maxParagraphChars?: number;
  /** Paragraphs per step. Default 250. */
  chunkSize?: number;
  /** Wall-clock budget of the whole walk in ms. Default 20000. */
  budgetMs?: number;
  now?: () => number;
}

export interface DocOutlineAsyncOptions extends DocOutlineOptions {
  /** Hands the thread back to the UI (default: a macrotask). Called at most every `sliceMs`. */
  yieldToUi?: () => Promise<void>;
  sliceMs?: number;
  isCancelled?: () => boolean;
  onProgress?: (progress: DocOutlineProgress) => void;
}

export const DEFAULT_MAX_PARAGRAPHS = 20000;
export const DEFAULT_MAX_CHARS = 400000;
export const DEFAULT_MAX_PARAGRAPH_CHARS = 3000;
const DEFAULT_CHUNK = 250;
const DEFAULT_BUDGET_MS = 20000;
const DEFAULT_SLICE_MS = 12;
const MAX_LIST_LEVEL = 8;
const LIST_HEAD_TYPES = new Set(['Bullet', 'Number', 'Outline']);
// C0 controls (tab and newline are plain whitespace), DEL and the object replacement char separate words;
// zero-width characters vanish.
// eslint-disable-next-line no-control-regex
const SPACE_LIKE_RE = /[\u0000-\u0008\u000b-\u001f\u007f\ufffc]/g;
const ZERO_WIDTH_RE = /[\u200b-\u200d\u2060\ufeff]/g;

const clampInt = (value: number | undefined, lo: number, hi: number, dflt: number): number =>
  value !== undefined && Number.isFinite(value) ? Math.max(lo, Math.min(hi, Math.trunc(value))) : dflt;

/** Removes control / invisible characters and collapses whitespace; never leaves a lone surrogate at the end. */
export function cleanParagraphText(raw: string): string {
  const text = collapseWhitespace(raw.replace(SPACE_LIKE_RE, ' ').replace(ZERO_WIDTH_RE, ''));
  const last = text.charCodeAt(text.length - 1);
  return last >= 0xd800 && last <= 0xdbff ? text.slice(0, -1) : text;
}

function parseJson(value: unknown): Record<string, unknown> {
  if (typeof value === 'string') {
    try {
      const parsed: unknown = JSON.parse(value);
      return typeof parsed === 'object' && parsed !== null ? (parsed as Record<string, unknown>) : {};
    } catch {
      return {};
    }
  }
  return typeof value === 'object' && value !== null ? (value as Record<string, unknown>) : {};
}

/** A one-section view of paragraphs `[start, start + count)`, shaped for `extractDocumentHeadings`. */
function windowView(raw: DocOutlineWasmLike, sec: number, start: number, count: number): HeadingsWasmLike {
  // One paragraph the engine cannot read must not hide the headings next to it.
  const safe = <T>(fallback: T, read: () => T): T => {
    try {
      return read();
    } catch {
      return fallback;
    }
  };
  return {
    pageCount: 1,
    getSectionCount: () => 1,
    getParagraphCount: () => count,
    getParagraphLength: (_s, p) => safe(0, () => raw.getParagraphLength(sec, start + p)),
    getTextRange: (_s, p, from, len) => safe('', () => raw.getTextRange(sec, start + p, from, len)),
    getCharPropertiesAt: raw.getCharPropertiesAt
      ? (_s, p, offset) => safe(undefined, () => raw.getCharPropertiesAt?.(sec, start + p, offset))
      : undefined,
    getParaPropertiesAt: raw.getParaPropertiesAt
      ? (_s, p) => safe(undefined, () => raw.getParaPropertiesAt?.(sec, start + p))
      : undefined,
  };
}

function listInfo(raw: DocOutlineWasmLike, sec: number, para: number, text: string): { listed: boolean; level: number } {
  let engineListed = false;
  let level = 0;
  try {
    const props = parseJson(raw.getParaPropertiesAt?.(sec, para));
    engineListed = typeof props.headType === 'string' && LIST_HEAD_TYPES.has(props.headType);
    const paraLevel = Number(props.paraLevel);
    if (engineListed && Number.isFinite(paraLevel)) level = clampInt(paraLevel, 0, MAX_LIST_LEVEL, 0);
  } catch {
    // Paragraphs the engine cannot describe are plain paragraphs.
  }
  const glyphListed = stripGlyphMarker(text) !== text;
  return { listed: engineListed || glyphListed, level: engineListed ? level : 0 };
}

export interface DocOutlineScanner {
  /** Reads the next chunk; false when the walk is finished. */
  step(): boolean;
  progress(): DocOutlineProgress;
  result(cancelled?: boolean): DocOutlineSource;
}

export function createDocOutlineScanner(wasm: DocOutlineWasmLike, options: DocOutlineOptions = {}): DocOutlineScanner {
  const raw = (wasm.doc ?? wasm) as DocOutlineWasmLike;
  const now = options.now ?? (() => Date.now());
  const maxParagraphs = clampInt(options.maxParagraphs, 1, 1_000_000, DEFAULT_MAX_PARAGRAPHS);
  const maxChars = clampInt(options.maxChars, 1, 50_000_000, DEFAULT_MAX_CHARS);
  const maxParagraphChars = clampInt(options.maxParagraphChars, 20, 100_000, DEFAULT_MAX_PARAGRAPH_CHARS);
  const chunkSize = clampInt(options.chunkSize, 1, 5000, DEFAULT_CHUNK);
  const deadline = now() + clampInt(options.budgetMs, 50, 600_000, DEFAULT_BUDGET_MS);

  const entries: DocOutlineEntry[] = [];
  const capped: DocOutlineCaps = { paragraphs: false, chars: false, time: false, paragraphText: false };
  let sections: number[] = [];
  let total = 0;
  let scanned = 0;
  let charsUsed = 0;
  let sec = 0;
  let next = 0;
  let finished = false;

  if ((wasm.pageCount || 0) > 0) {
    try {
      const count = Math.max(1, raw.getSectionCount?.() ?? 1);
      sections = Array.from({ length: count }, (_v, s) => Math.max(0, raw.getParagraphCount(s) || 0));
    } catch {
      sections = [];
    }
    total = sections.reduce((sum, n) => sum + n, 0);
  }

  function readBody(para: number): string {
    try {
      const length = raw.getParagraphLength(sec, para);
      if (length <= 0) return '';
      const take = Math.min(length, maxParagraphChars);
      if (take < length) capped.paragraphText = true;
      return cleanParagraphText(raw.getTextRange(sec, para, 0, take) ?? '');
    } catch {
      return '';
    }
  }

  function processChunk(start: number, size: number): boolean {
    const headings = new Map<number, ReturnType<typeof extractDocumentHeadings>[number]>();
    try {
      for (const h of extractDocumentHeadings(windowView(raw, sec, start, size), { autoDetect: true })) {
        headings.set(h.paragraphIndex, h);
      }
    } catch {
      // A chunk whose headings cannot be detected is read as body text.
    }
    for (let p = 0; p < size; p += 1) {
      const heading = headings.get(p);
      if (heading) {
        const text = collapseWhitespace(heading.text);
        if (text !== '') entries.push({ kind: 'heading', level: heading.level, text, auto: heading.autoDetected });
        continue;
      }
      const text = readBody(start + p);
      if (text === '') continue;
      if (charsUsed + text.length > maxChars) {
        capped.chars = true;
        return false;
      }
      charsUsed += text.length;
      entries.push({ kind: 'paragraph', text, ...listInfo(raw, sec, start + p, text) });
    }
    return true;
  }

  return {
    step() {
      if (finished) return false;
      while (sec < sections.length && next >= sections[sec]) {
        sec += 1;
        next = 0;
      }
      if (sec >= sections.length) {
        finished = true;
        return false;
      }
      if (scanned >= maxParagraphs) {
        capped.paragraphs = true;
        finished = true;
        return false;
      }
      if (now() > deadline) {
        capped.time = true;
        finished = true;
        return false;
      }
      const size = Math.min(chunkSize, sections[sec] - next, maxParagraphs - scanned);
      const ok = processChunk(next, size);
      scanned += size;
      next += size;
      if (!ok) {
        finished = true;
        return false;
      }
      return true;
    },
    progress: () => ({ scanned, total }),
    result: (cancelled = false) => ({
      entries,
      paragraphsTotal: total,
      paragraphsScanned: scanned,
      capped: { ...capped },
      cancelled,
    }),
  };
}

/** Synchronous walk (tests, small documents). */
export function collectDocOutlineSourceSync(wasm: DocOutlineWasmLike, options: DocOutlineOptions = {}): DocOutlineSource {
  const scanner = createDocOutlineScanner(wasm, options);
  while (scanner.step()) {
    // chunked internally; nothing to do between chunks
  }
  return scanner.result();
}

const macrotask = (): Promise<void> => new Promise((resolve) => setTimeout(resolve, 0));

/** Chunked walk that yields to the UI at most every `sliceMs` and can be cancelled. */
export async function collectDocOutlineSource(
  wasm: DocOutlineWasmLike,
  options: DocOutlineAsyncOptions = {},
): Promise<DocOutlineSource> {
  const scanner = createDocOutlineScanner(wasm, options);
  const now = options.now ?? (() => Date.now());
  const sliceMs = options.sliceMs ?? DEFAULT_SLICE_MS;
  const yieldToUi = options.yieldToUi ?? macrotask;
  let sliceStart = now();
  while (scanner.step()) {
    options.onProgress?.(scanner.progress());
    if (options.isCancelled?.()) return scanner.result(true);
    if (now() - sliceStart >= sliceMs) {
      await yieldToUi();
      sliceStart = now();
      if (options.isCancelled?.()) return scanner.result(true);
    }
  }
  return scanner.result();
}
