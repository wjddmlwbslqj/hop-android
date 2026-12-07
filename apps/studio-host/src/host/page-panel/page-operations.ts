/**
 * PowerPoint-style page operations over the rhwp paragraph model.
 *
 * A page is the paragraph range between two page starts of one section. Before an
 * operation, the boundaries it touches are normalized into explicit page breaks
 * (see `hardenPageStarts`), so each page becomes a whole-paragraph range. Paragraph 0
 * of a section carries the section definition controls; when the first page takes
 * part, the section head is detached first so those controls never move or repeat.
 *
 * Every function mutates the document directly and returns the paragraph that starts
 * the affected page. Callers run them inside one undoable snapshot operation, which
 * also rolls everything back when a `PageOperationError` is thrown midway.
 */
import type { PageEngine } from './page-engine';
import {
  assertPageIndex,
  hardenPageStarts,
  isPageInSection,
  PageOperationError,
  pageStartPosition,
  requireHardStart,
  sectionOfPage,
  type ParagraphPosition,
} from './page-boundaries';
import {
  copyParagraphBlock,
  deleteParagraphBlock,
  detachSectionHead,
  insertBlankPageParagraph,
  reattachSectionHead,
  type ParagraphRange,
} from './paragraph-blocks';

export { PageOperationError, type PageOperationFailure, type ParagraphPosition } from './page-boundaries';

interface PageSpan {
  section: number;
  range: ParagraphRange;
  hasNextInSection: boolean;
}

/** Hardens the start and end of `page` (plus `extraPages`) and returns its paragraph range. */
function resolvePageSpan(engine: PageEngine, page: number, extraPages: number[] = []): {
  span: PageSpan;
  starts: Map<number, ParagraphPosition>;
} {
  assertPageIndex(engine, page);
  const section = sectionOfPage(engine, page);
  const hasNextInSection = isPageInSection(engine, page + 1, section);
  const pages = hasNextInSection ? [page, page + 1, ...extraPages] : [page, ...extraPages];
  const starts = hardenPageStarts(engine, pages);
  const start = requireHardStart(starts, page).para;
  const end = hasNextInSection
    ? requireHardStart(starts, page + 1).para
    : engine.getParagraphCount(section);
  return { span: { section, range: { start, end }, hasNextInSection }, starts };
}

/** Inserts an empty page right after `page` (in the same section). */
export function addBlankPageAfter(engine: PageEngine, page: number): ParagraphPosition {
  assertPageIndex(engine, page);
  const section = sectionOfPage(engine, page);
  const at = isPageInSection(engine, page + 1, section)
    ? requireHardStart(hardenPageStarts(engine, [page + 1]), page + 1).para
    : engine.getParagraphCount(section);
  insertBlankPageParagraph(engine, section, at);
  return { section, para: at };
}

/** Inserts a copy of `page` right after it and returns the start of the copy. */
export function duplicatePage(engine: PageEngine, page: number): ParagraphPosition {
  const { span } = resolvePageSpan(engine, page);
  const { section } = span;
  let { start, end } = span.range;
  const detached = start === 0;
  if (detached) {
    detachSectionHead(engine, section);
    start += 1;
    end += 1;
  }
  const { inserted } = copyParagraphBlock(engine, section, { start, end }, end);
  if (!detached) return { section, para: inserted.start };
  reattachSectionHead(engine, section);
  return { section, para: inserted.start - 1 };
}

/** Deletes `page`. The only page of a section cannot be deleted. */
export function deletePage(engine: PageEngine, page: number): ParagraphPosition {
  assertPageIndex(engine, page);
  const section = sectionOfPage(engine, page);
  const hasPrevious = isPageInSection(engine, page - 1, section);
  if (!hasPrevious && !isPageInSection(engine, page + 1, section)) {
    throw new PageOperationError('only-page');
  }
  const { span } = resolvePageSpan(engine, page);
  const { start, end } = span.range;
  if (start === 0) {
    detachSectionHead(engine, section);
    deleteParagraphBlock(engine, section, { start: 1, end: end + 1 });
    reattachSectionHead(engine, section);
    return { section, para: 0 };
  }
  deleteParagraphBlock(engine, section, { start, end });
  // The next page now starts at `start`; after deleting a section's last page,
  // focus the last paragraph of the previous page instead.
  return { section, para: span.hasNextInSection ? start : start - 1 };
}

/**
 * Moves `from` so that it ends up at global page index `to`. Both pages must belong
 * to the same section; moving across sections is rejected.
 */
export function movePage(engine: PageEngine, from: number, to: number): ParagraphPosition {
  assertPageIndex(engine, from);
  assertPageIndex(engine, to);
  const section = sectionOfPage(engine, from);
  if (sectionOfPage(engine, to) !== section) throw new PageOperationError('cross-section');
  if (from === to) return pageStartPosition(engine, from);
  // Insert before the page that will follow the moved page, or at the section end.
  const before = to < from ? to : to + 1;
  const toSectionEnd = !isPageInSection(engine, before, section);
  const { span, starts } = resolvePageSpan(engine, from, toSectionEnd ? [] : [before]);
  const target = toSectionEnd ? engine.getParagraphCount(section) : requireHardStart(starts, before).para;
  return moveParagraphBlock(engine, section, span.range, target);
}

function moveParagraphBlock(
  engine: PageEngine,
  section: number,
  source: ParagraphRange,
  target: number,
): ParagraphPosition {
  const detached = source.start === 0 || target === 0;
  const shift = detached ? 1 : 0;
  if (detached) detachSectionHead(engine, section);
  const from = { start: source.start + shift, end: source.end + shift };
  const insertBefore = target + shift;
  const { inserted } = copyParagraphBlock(engine, section, from, insertBefore);
  const length = inserted.end - inserted.start;
  if (insertBefore <= from.start) {
    deleteParagraphBlock(engine, section, { start: from.start + length, end: from.end + length });
  } else {
    deleteParagraphBlock(engine, section, from);
  }
  const movedStart = insertBefore <= from.start ? inserted.start : inserted.start - (from.end - from.start);
  if (detached) reattachSectionHead(engine, section);
  return { section, para: movedStart - shift };
}
