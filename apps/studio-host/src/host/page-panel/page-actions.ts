/**
 * Runs a page operation as one undoable editor step and reveals the affected page.
 *
 * The operation goes through `InputHandler.executeOperation({ kind: 'snapshot' })`
 * exactly like upstream `page:break`: the snapshot command records one history entry,
 * rolls the whole operation back when it throws, and the `full` refresh emits the
 * document events that mark the document dirty and re-layout the canvas.
 */
import type { CommandServices } from '@/upstream/commands';
import type { DocumentPosition } from '@/upstream/core';
import { showToast } from '@/upstream/ui';
import { t } from '../../hop-i18n';
import { pageEngineOf } from './page-engine';
import {
  addBlankPageAfter,
  deletePage,
  duplicatePage,
  movePage,
  PageOperationError,
  type PageOperationFailure,
  type ParagraphPosition,
} from './page-operations';
import type { PageEngine } from './page-engine';

export type PageAction =
  | { kind: 'add-after'; page: number }
  | { kind: 'duplicate'; page: number }
  | { kind: 'delete'; page: number }
  | { kind: 'move'; from: number; to: number };

const REVEAL_FALLBACK_MS = 800;

function applyAction(engine: PageEngine, action: PageAction): ParagraphPosition {
  switch (action.kind) {
    case 'add-after': return addBlankPageAfter(engine, action.page);
    case 'duplicate': return duplicatePage(engine, action.page);
    case 'delete': return deletePage(engine, action.page);
    case 'move': return movePage(engine, action.from, action.to);
  }
}

function failureMessage(reason: PageOperationFailure | null): string {
  switch (reason) {
    case 'cross-section': return t('hop.page.error.crossSection');
    case 'only-page': return t('hop.page.error.onlyPage');
    case 'split-object': return t('hop.page.error.splitObject');
    case 'out-of-range': return t('hop.page.error.outOfRange');
    default: return t('hop.page.error.failed');
  }
}

function failureReason(error: unknown): PageOperationFailure | null {
  if (error instanceof PageOperationError) return error.reason;
  const cause = (error as { cause?: unknown } | null)?.cause;
  return cause instanceof PageOperationError ? cause.reason : null;
}

export function reportPageActionFailure(reason: PageOperationFailure | null): void {
  showToast({ message: failureMessage(reason), durationMs: 4000 });
}

/** Scrolls to `page` once the canvas has re-laid out the mutated document. */
function revealPageAfterLayout(services: CommandServices, page: number): void {
  let done = false;
  const reveal = (): void => {
    if (done) return;
    done = true;
    unsubscribe();
    window.clearTimeout(fallback);
    services.gotoPage(page);
  };
  const unsubscribe = services.eventBus.on('document-layout-refreshed', reveal);
  const fallback = window.setTimeout(reveal, REVEAL_FALLBACK_MS);
}

/** Executes `action`; returns the global page index to show, or null when nothing changed. */
export function runPageAction(services: CommandServices, action: PageAction): number | null {
  const inputHandler = services.getInputHandler();
  if (!inputHandler || services.wasm.pageCount === 0) return null;
  let focus: ParagraphPosition | null = null;
  try {
    inputHandler.executeOperation({
      kind: 'snapshot',
      operationType: `hopPage:${action.kind}`,
      operation: (wasm): DocumentPosition => {
        const engine = pageEngineOf(wasm);
        if (!engine) throw new Error('page operations are not supported by this document engine');
        focus = applyAction(engine, action);
        return { sectionIndex: focus.section, paragraphIndex: focus.para, charOffset: 0 };
      },
      meta: { actionId: `page:${action.kind}`, domain: 'page', refresh: 'full', dirtyScope: 'document' },
    });
  } catch (error) {
    const reason = failureReason(error);
    if (!reason) console.warn('[page-panel] page operation failed:', error);
    reportPageActionFailure(reason);
    return null;
  }
  const settled = focus as ParagraphPosition | null;
  if (!settled) return null;
  const page = services.wasm.getPageOfPosition(settled.section, settled.para);
  const targetPage = page.ok && typeof page.page === 'number' ? page.page : 0;
  revealPageAfterLayout(services, targetPage);
  return targetPage;
}

/** Global page index that holds the caret, used by menu commands without an explicit page. */
export function caretPageIndex(services: CommandServices): number | null {
  const inputHandler = services.getInputHandler();
  if (!inputHandler || services.wasm.pageCount === 0) return null;
  const position = inputHandler.getPosition() as DocumentPosition;
  const inCell = position.parentParaIndex !== undefined;
  const para = inCell ? position.parentParaIndex! : position.paragraphIndex;
  try {
    return services.wasm.getCursorRect(position.sectionIndex, para, inCell ? 0 : position.charOffset).pageIndex;
  } catch {
    const page = services.wasm.getPageOfPosition(position.sectionIndex, para);
    return page.ok && typeof page.page === 'number' ? page.page : null;
  }
}
