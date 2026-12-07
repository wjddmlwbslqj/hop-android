import { parseJson, type PageEngine } from './page-engine';

/** Why a page operation could not run. The UI maps each reason to a status message. */
export type PageOperationFailure =
  | 'out-of-range'
  | 'cross-section'
  | 'only-page'
  | 'split-object';

export class PageOperationError extends Error {
  constructor(readonly reason: PageOperationFailure) {
    super(`page operation rejected: ${reason}`);
    this.name = 'PageOperationError';
  }
}

/** A position in the section's root paragraph list. */
export interface ParagraphPosition {
  section: number;
  para: number;
}

export interface PageStart extends ParagraphPosition {
  /** Text offset inside `para` where the page starts (> 0 for a soft overflow boundary). */
  offset: number;
}

interface TextRun {
  secIdx?: number;
  paraIdx?: number;
  charStart?: number;
  parentParaIdx?: number;
  cellPath?: unknown;
}

export function pageCountOf(engine: PageEngine): number {
  return engine.pageCount();
}

export function assertPageIndex(engine: PageEngine, page: number): void {
  if (!Number.isInteger(page) || page < 0 || page >= engine.pageCount()) {
    throw new PageOperationError('out-of-range');
  }
}

function readPagePosition(engine: PageEngine, page: number): ParagraphPosition {
  const position = parseJson<{ ok?: boolean; sec?: number; para?: number }>(
    engine.getPositionOfPage(page),
  );
  if (!position.ok || typeof position.sec !== 'number' || typeof position.para !== 'number') {
    throw new PageOperationError('out-of-range');
  }
  return { section: position.sec, para: position.para };
}

export function sectionOfPage(engine: PageEngine, page: number): number {
  return readPagePosition(engine, page).section;
}

/** Paragraph where `page` starts, without normalizing the boundary. */
export function pageStartPosition(engine: PageEngine, page: number): ParagraphPosition {
  return readPagePosition(engine, page);
}

/** True when `page` exists and belongs to `section`. */
export function isPageInSection(engine: PageEngine, page: number, section: number): boolean {
  if (page < 0 || page >= engine.pageCount()) return false;
  return sectionOfPage(engine, page) === section;
}

function firstPageOfParagraph(engine: PageEngine, position: ParagraphPosition): number {
  const result = parseJson<{ ok?: boolean; page?: number }>(
    engine.getPageOfPosition(position.section, position.para),
  );
  return result.ok && typeof result.page === 'number' ? result.page : -1;
}

/**
 * Text offset where `page` continues a paragraph that started on an earlier page.
 * Header/footer runs (paraIdx = u32::MAX) are ignored. Returns null when the page
 * continues a non-text object such as a table split across pages, because no text
 * offset can separate it.
 */
function continuationOffset(engine: PageEngine, page: number, start: ParagraphPosition): number | null {
  const layout = parseJson<{ runs?: TextRun[] }>(engine.getPageTextLayout(page));
  let offset: number | null = null;
  for (const run of layout.runs ?? []) {
    if (run.parentParaIdx !== undefined || run.cellPath !== undefined) {
      if (run.secIdx === start.section && run.parentParaIdx === start.para) return null;
      continue;
    }
    if (run.secIdx !== start.section || run.paraIdx !== start.para) continue;
    if (typeof run.charStart !== 'number') continue;
    offset = offset === null ? run.charStart : Math.min(offset, run.charStart);
  }
  return offset;
}

function readPageStart(engine: PageEngine, page: number): PageStart {
  const position = readPagePosition(engine, page);
  if (firstPageOfParagraph(engine, position) === page) return { ...position, offset: 0 };
  const offset = continuationOffset(engine, page, position);
  if (offset === null || offset <= 0) throw new PageOperationError('split-object');
  return { ...position, offset };
}

/** First caret position of `page` (mid-paragraph for soft boundaries), or null if unknown. */
export function pageCaretStart(engine: PageEngine, page: number): PageStart | null {
  try {
    return readPageStart(engine, page);
  } catch {
    return null;
  }
}

function isEmptyParagraph(engine: PageEngine, position: ParagraphPosition): boolean {
  if (engine.getParagraphLength(position.section, position.para) !== 0) return false;
  const controls = parseJson<unknown[]>(
    engine.getControlTextPositions(position.section, position.para),
  );
  return Array.isArray(controls) && controls.length === 0;
}

interface HardenResult extends ParagraphPosition {
  /** Paragraphs added before the recorded positions that come after `splitPara`. */
  inserted: number;
  splitPara: number;
}

/**
 * 쪽 나누기 정규화: makes `page` start with its own paragraph that carries an explicit
 * page break, so the page becomes a whole-paragraph range.
 *
 * - Section starts are already hard.
 * - A soft overflow boundary inside a paragraph is split there with a page break.
 * - A boundary at a paragraph start is re-broken with `insertPageBreak(…, 0)`, which
 *   is idempotent for paragraphs that already carry a break. The empty paragraph the
 *   split leaves at the end of the previous page is removed (or merged back when it
 *   still owns controls) so no blank line or blank page is left behind.
 */
function hardenPageStart(engine: PageEngine, page: number): HardenResult {
  const start = readPageStart(engine, page);
  if (start.para === 0 && start.offset === 0) {
    return { section: start.section, para: 0, inserted: 0, splitPara: 0 };
  }
  engine.insertPageBreak(start.section, start.para, start.offset);
  if (start.offset > 0) {
    return { section: start.section, para: start.para + 1, inserted: 1, splitPara: start.para };
  }
  if (isEmptyParagraph(engine, start)) engine.deleteParagraph(start.section, start.para);
  else engine.mergeParagraph(start.section, start.para);
  return { section: start.section, para: start.para, inserted: 0, splitPara: start.para };
}

/**
 * Hardens several page starts and returns their final paragraph positions by page.
 * Later pages are hardened first; positions recorded earlier are shifted when an
 * earlier split inserts a paragraph in front of them.
 */
export function hardenPageStarts(
  engine: PageEngine,
  pages: readonly number[],
): Map<number, ParagraphPosition> {
  const ordered = [...new Set(pages)].sort((a, b) => b - a);
  const results = new Map<number, ParagraphPosition>();
  for (const page of ordered) {
    const hardened = hardenPageStart(engine, page);
    for (const position of results.values()) {
      if (position.section === hardened.section && position.para > hardened.splitPara) {
        position.para += hardened.inserted;
      }
    }
    results.set(page, { section: hardened.section, para: hardened.para });
  }
  return results;
}

export function requireHardStart(
  starts: Map<number, ParagraphPosition>,
  page: number,
): ParagraphPosition {
  const start = starts.get(page);
  if (!start) throw new PageOperationError('out-of-range');
  return start;
}

/** Global page index that shows the start of `position`. */
export function pageOfParagraph(engine: PageEngine, position: ParagraphPosition): number {
  const page = firstPageOfParagraph(engine, position);
  return page >= 0 ? page : Math.max(0, engine.pageCount() - 1);
}
