import { t } from '../../hop-i18n';
import { applyReplacePlan } from '../engine/cell-edit';
import type { RangeCoord } from '../engine/cell-ref';
import type { FindMatch, FindResult } from '../engine/find-replace';
import {
  DEFAULT_FIND_SETTINGS,
  counterFor,
  hitKeysForSheet,
  pickMatch,
  planReplaceAll,
  planReplaceCurrent,
  searchWorkbook,
  summarizePlan,
  toFindOptions,
  toPosition,
  type FindScope,
  type FindSettings,
} from '../engine/find-session';
import type { EditActions } from './sheet-edit-actions';
import { buildFindBarDom } from './sheet-find-bar-dom';
import type { SheetHostContext } from './sheet-host-context';
import { pluralKey } from '../../hop-i18n/plural';

export interface FindBarController {
  element: HTMLElement;
  open(options?: { replace?: boolean }): void;
  close(): void;
  isOpen(): boolean;
  /** Next / previous match with wrap-around. */
  step(dir: 1 | -1): void;
  /** Recompute matches (lazy unless forced) and the "n / m" counter. Called by the host sync. */
  refresh(force?: boolean): void;
  /** `row:col` keys of the matches on a sheet for the grid highlight; null while the bar is closed. */
  getHitKeys(sheetIndex: number): ReadonlySet<string> | null;
  destroy(): void;
}

const QUERY_DEBOUNCE_MS = 150;
const EMPTY_RESULT: FindResult = { matches: [], truncated: false };

function isImeKey(e: KeyboardEvent): boolean {
  return e.isComposing || e.keyCode === 229;
}

export function createFindBar(ctx: SheetHostContext, edit: EditActions): FindBarController {
  const dom = buildFindBarDom();
  const settings: FindSettings = { ...DEFAULT_FIND_SETTINGS };
  let frozen: { sheet: number; range: RangeCoord } | null = null;
  let result: FindResult = EMPTY_RESULT;
  let resultKey = '';
  let hitCache: { sheet: number; keys: Set<string> } | null = null;
  let timer: ReturnType<typeof setTimeout> | undefined;

  const isOpen = () => !dom.element.hidden;
  const query = () => dom.findInput.value;
  const scope = (): FindScope => {
    const sheetIndex = ctx.state.workbook.activeSheetIndex;
    return { sheetIndex, selection: frozen && frozen.sheet === sheetIndex ? frozen.range : null };
  };
  const activePos = () => toPosition(ctx.state.workbook.activeSheetIndex, ctx.state.active.row, ctx.state.active.col);
  const repaintGrid = () => ctx.parts.grid?.render();

  const syncChips = () => {
    for (const [key, chip] of Object.entries(dom.chips) as Array<[keyof FindSettings, HTMLButtonElement]>) {
      chip.classList.toggle('is-on', settings[key]);
      chip.setAttribute('aria-pressed', String(settings[key]));
    }
  };

  const renderCounter = () => {
    const q = query();
    dom.element.classList.toggle('is-empty', q !== '' && result.matches.length === 0);
    if (q === '') {
      dom.counter.textContent = '';
      return;
    }
    const counter = counterFor(result, activePos());
    if (counter.total === 0) {
      dom.counter.textContent = t('hop.findReplaceSheet.noMatches');
      return;
    }
    const total = counter.more ? `${counter.total}+` : String(counter.total);
    dom.counter.textContent = counter.current > 0
      ? t('hop.findReplaceSheet.counter', { current: counter.current, total })
      : t(pluralKey('hop.findReplaceSheet.counterIdle', counter.more ? 2 : counter.total), { total });
  };

  const stateKey = () =>
    [ctx.state.version, ctx.state.workbook.activeSheetIndex, query(), JSON.stringify(settings), JSON.stringify(frozen)].join('\u0001');

  const refresh = (force = false) => {
    if (!isOpen() || query() === '') {
      result = EMPTY_RESULT;
      resultKey = '';
      hitCache = null;
      renderCounter();
      return;
    }
    const key = stateKey();
    if (force || key !== resultKey) {
      result = searchWorkbook(ctx.state.workbook, query(), settings, scope());
      resultKey = key;
      hitCache = null;
    }
    renderCounter();
  };

  const goTo = (match: FindMatch) => {
    if (ctx.state.editing) edit.commitActiveEdit(0, 0);
    ctx.state.workbook.activeSheetIndex = match.sheet;
    ctx.state.active = { row: match.row, col: match.col };
    ctx.state.anchor = { ...ctx.state.active };
    ctx.state.selectedChartId = null;
    ctx.sync(true);
  };

  /** Move to the next/previous match; `inclusive` accepts a match on the active cell (new query). */
  const move = (dir: 1 | -1, inclusive: boolean, announceMiss: boolean) => {
    refresh();
    const match = pickMatch(result.matches, activePos(), dir, inclusive);
    if (!match) {
      if (announceMiss && query() !== '') ctx.toast(t('hop.findReplaceSheet.notFound'));
      repaintGrid();
      return;
    }
    goTo(match);
  };

  const flushQuery = () => {
    if (timer !== undefined) clearTimeout(timer);
    timer = undefined;
    move(1, true, false);
  };
  const scheduleQuery = () => {
    if (timer !== undefined) clearTimeout(timer);
    timer = setTimeout(flushQuery, QUERY_DEBOUNCE_MS);
  };

  const replaceCurrent = () => {
    if (query() === '') return;
    refresh();
    const wb = ctx.state.workbook;
    const plan = planReplaceCurrent(wb, result.matches, activePos(), query(), dom.replaceInput.value, toFindOptions(settings, scope()));
    if (!plan) {
      move(1, true, true);
      return;
    }
    if (plan.edits.length === 0) {
      ctx.toast(t(pluralKey('hop.findReplaceSheet.skippedDisplay', 1), { count: 1 }));
      move(1, false, false);
      return;
    }
    ctx.commitHistory();
    applyReplacePlan(wb, plan);
    ctx.sync(false);
    move(1, false, false);
  };

  const replaceAllMatches = () => {
    if (query() === '') return;
    const wb = ctx.state.workbook;
    const plan = planReplaceAll(wb, query(), dom.replaceInput.value, settings, scope());
    const summary = summarizePlan(plan);
    if (summary.cells === 0) {
      ctx.toast(summary.skipped > 0
        ? t(pluralKey('hop.findReplaceSheet.skippedDisplay', summary.skipped), { count: summary.skipped })
        : t('hop.findReplaceSheet.notFound'));
      return;
    }
    ctx.commitHistory(); // exactly one undo step for the whole replace-all
    applyReplacePlan(wb, plan);
    ctx.sync(false);
    const version = ctx.state.version;
    const parts = [t('hop.findReplaceSheet.replacedSummary', { cells: summary.cells, count: summary.occurrences })];
    if (summary.skipped > 0) parts.push(t(pluralKey('hop.findReplaceSheet.skippedDisplay', summary.skipped), { count: summary.skipped }));
    ctx.toast(parts.join(' '), {
      label: t('command.edit.undo.label'),
      // Only undo while nothing else has changed since, otherwise "Undo" would revert something else.
      onClick: () => {
        if (ctx.state.version === version) edit.undo();
      },
    });
  };

  const setReplaceVisible = (visible: boolean) => {
    dom.replaceRow.hidden = !visible;
    dom.element.classList.toggle('has-replace', visible);
    dom.toggleReplace.textContent = visible ? '▾' : '▸';
    dom.toggleReplace.setAttribute('aria-expanded', String(visible));
  };

  const close = () => {
    if (!isOpen()) return;
    if (timer !== undefined) clearTimeout(timer);
    timer = undefined;
    dom.element.hidden = true;
    refresh();
    repaintGrid();
    ctx.parts.grid?.scrollEl.focus({ preventScroll: true });
  };

  const open = (options?: { replace?: boolean }) => {
    if (!isOpen()) {
      const range = ctx.currentRange();
      const multi = range.startRow !== range.endRow || range.startCol !== range.endCol;
      frozen = multi ? { sheet: ctx.state.workbook.activeSheetIndex, range } : null;
      settings.selectionOnly = multi;
      dom.element.hidden = false;
    }
    if (options?.replace !== undefined) setReplaceVisible(options.replace);
    syncChips();
    refresh(true);
    repaintGrid();
    dom.findInput.focus();
    dom.findInput.select();
  };

  const toggleOption = (key: keyof FindSettings) => {
    settings[key] = !settings[key];
    if (key === 'selectionOnly') {
      const range = ctx.currentRange();
      frozen = settings.selectionOnly ? frozen ?? { sheet: ctx.state.workbook.activeSheetIndex, range } : null;
    }
    syncChips();
    flushQuery();
  };

  dom.findInput.addEventListener('input', (e) => {
    if ((e as InputEvent).isComposing) return;
    scheduleQuery();
  });
  dom.findInput.addEventListener('compositionend', scheduleQuery);
  dom.findInput.addEventListener('keydown', (e) => {
    if (isImeKey(e)) return;
    if (e.key === 'Enter') {
      e.preventDefault();
      e.stopPropagation();
      if (timer !== undefined) flushQuery();
      else move(e.shiftKey ? -1 : 1, false, true);
    } else if (e.key === 'Escape') {
      e.preventDefault();
      e.stopPropagation();
      close();
    }
  });
  dom.replaceInput.addEventListener('keydown', (e) => {
    if (isImeKey(e)) return;
    if (e.key === 'Enter') {
      e.preventDefault();
      e.stopPropagation();
      replaceCurrent();
    } else if (e.key === 'Escape') {
      e.preventDefault();
      e.stopPropagation();
      close();
    }
  });
  dom.prev.addEventListener('click', () => move(-1, false, true));
  dom.next.addEventListener('click', () => move(1, false, true));
  dom.close.addEventListener('click', close);
  dom.replace.addEventListener('click', replaceCurrent);
  dom.replaceAll.addEventListener('click', replaceAllMatches);
  dom.toggleReplace.addEventListener('click', () => setReplaceVisible(dom.replaceRow.hidden === true));
  for (const [key, chip] of Object.entries(dom.chips) as Array<[keyof FindSettings, HTMLButtonElement]>) {
    chip.addEventListener('click', () => toggleOption(key));
  }
  syncChips();

  return {
    element: dom.element,
    open,
    close,
    isOpen,
    step: (dir) => move(dir, false, true),
    refresh,
    getHitKeys(sheetIndex) {
      if (!isOpen() || result.matches.length === 0) return null;
      if (hitCache?.sheet !== sheetIndex) hitCache = { sheet: sheetIndex, keys: hitKeysForSheet(result.matches, sheetIndex) };
      return hitCache.keys;
    },
    destroy() {
      if (timer !== undefined) clearTimeout(timer);
      dom.element.remove();
    },
  };
}
