import { getLocale, t } from '../../hop-i18n';
import { statsCacheFor } from '../stats/stats-cache';
import type { SelectionAggregate } from '../stats/workbook-stats';
import type { EditActions } from './sheet-edit-actions';
import type { SheetHostContext } from './sheet-host-context';
import { limitsNoticeFor } from './sheet-limits-notice';
import { createSheetRenamer } from './sheet-rename';

export interface SheetStatusController {
  /** Sheet tabs row + "add sheet" button. */
  sheetBar: HTMLElement;
  /** State text, selection aggregates, cards button and zoom slider. */
  statusBar: HTMLElement;
  syncTabs(): void;
  syncStatus(): void;
}

const NUMBER_FORMAT = { maximumFractionDigits: 6 } as const;

function summaryPart(label: string, value: string, opts: { first?: boolean; extra?: boolean } = {}): HTMLSpanElement {
  const part = document.createElement('span');
  part.className = `hop-sh-status-part${opts.extra ? ' is-extra' : ''}`;
  // The separator lives inside the part, so hiding a part (phones) never leaves a stray dot behind.
  part.textContent = `${opts.first ? '' : ' · '}${label}: ${value}`;
  return part;
}

/**
 * The live selection summary: sum, average and count always, minimum and maximum on wide screens
 * (`is-extra` parts are hidden on phones). Filter-hidden rows are not counted, like the stats popup.
 */
export function selectionSummary(stats: SelectionAggregate): HTMLSpanElement[] {
  const format = (value: number) => value.toLocaleString(undefined, NUMBER_FORMAT);
  if (stats.numericCount > 0 && stats.avg !== null && stats.min !== null && stats.max !== null) {
    return [
      summaryPart(t('hop.sheet.sum'), format(stats.sum), { first: true }),
      summaryPart(t('hop.sheet.avg'), format(stats.avg)),
      summaryPart(t('hop.sheetView.statusMin'), format(stats.min), { extra: true }),
      summaryPart(t('hop.sheetView.statusMax'), format(stats.max), { extra: true }),
      summaryPart(t('hop.sheet.count'), String(stats.count)),
    ];
  }
  return stats.count > 0 ? [summaryPart(t('hop.sheet.count'), String(stats.count), { first: true })] : [];
}

function resetSelection(ctx: SheetHostContext): void {
  ctx.state.active = { row: 0, col: 0 };
  ctx.state.anchor = { row: 0, col: 0 };
  ctx.state.selectedChartId = null;
}

export function createSheetStatusBar(ctx: SheetHostContext, edit: EditActions): SheetStatusController {
  const { state } = ctx;

  const sheetBar = document.createElement('div');
  sheetBar.className = 'hop-sh-sheet-bar';
  const tabsRow = document.createElement('div');
  tabsRow.className = 'hop-sh-sheet-tabs';
  const addBtn = document.createElement('button');
  addBtn.type = 'button';
  addBtn.className = 'hop-sh-sheet-add';
  addBtn.textContent = '+';
  addBtn.title = t('hop.sheet.addSheet');
  addBtn.addEventListener('click', () => edit.addSheet());
  sheetBar.append(tabsRow, addBtn);

  const statusBar = document.createElement('div');
  statusBar.className = 'hop-sh-status';
  const stateSpan = document.createElement('span');
  stateSpan.className = 'hop-sh-status-state';
  // Says so when content lies past the cells the grid can show (kept in the file, never dropped silently).
  const limitSpan = document.createElement('span');
  limitSpan.className = 'hop-sh-status-limit';
  limitSpan.setAttribute('role', 'status');
  limitSpan.hidden = true;
  let announcedLimit = '';
  const aggSpan = document.createElement('span');
  aggSpan.id = 'hop-sh-status-agg';
  aggSpan.className = 'hop-sh-status-agg';
  const right = document.createElement('div');
  right.className = 'hop-sh-status-right';

  const cardsBtn = document.createElement('button');
  cardsBtn.type = 'button';
  cardsBtn.className = 'hop-sh-status-btn';
  cardsBtn.textContent = `🪪 ${t('hop.sheet.cardsView')}`;
  cardsBtn.addEventListener('click', () => ctx.parts.cards?.toggle());

  // The selection summary and a button open the statistics popup (the full workbook counters, live).
  const statsBtn = document.createElement('button');
  statsBtn.type = 'button';
  statsBtn.className = 'hop-sh-status-btn hop-sh-status-stats';
  statsBtn.dataset.shAction = 'stats-status';
  statsBtn.setAttribute('aria-label', t('hop.sheetInsights.statsStatusTip'));
  statsBtn.title = t('hop.sheetInsights.statsStatusTip');
  const statsLabel = document.createElement('span');
  statsLabel.className = 'hop-sh-status-stats-label';
  statsLabel.textContent = ` ${t('hop.sheetInsights.statsRibbon')}`;
  statsBtn.append('📊', statsLabel);
  statsBtn.addEventListener('click', () => ctx.parts.insights?.controller.openStats());
  const openStatsFromSummary = () => ctx.parts.insights?.controller.openStats();
  aggSpan.addEventListener('click', openStatsFromSummary);
  aggSpan.addEventListener('keydown', (event) => {
    if (event.key !== 'Enter' && event.key !== ' ') return;
    event.preventDefault();
    openStatsFromSummary();
  });

  const zoomSlider = document.createElement('input');
  zoomSlider.type = 'range';
  zoomSlider.min = '0.7';
  zoomSlider.max = '1.5';
  zoomSlider.step = '0.1';
  zoomSlider.value = '1';
  const zoomLabel = document.createElement('span');
  zoomLabel.textContent = '100%';
  zoomSlider.addEventListener('input', () => {
    state.zoom = Number(zoomSlider.value) || 1;
    zoomLabel.textContent = `${Math.round(state.zoom * 100)}%`;
    ctx.parts.grid?.render();
  });
  right.append(statsBtn, cardsBtn, zoomSlider, zoomLabel);
  statusBar.append(stateSpan, limitSpan, aggSpan, right);

  // In-app name box (no window.prompt: Android WebViews swallow it) with inline validation messages.
  const renamer = createSheetRenamer(ctx, tabsRow, () => controller.syncTabs());

  const controller: SheetStatusController = {
    sheetBar,
    statusBar,
    syncTabs() {
      // A name box that is open owns the row: rebuilding it would drop the text and the focus.
      if (renamer.isActive()) return;
      tabsRow.replaceChildren();
      state.workbook.sheets.forEach((sheet, idx) => {
        const tab = document.createElement('button');
        tab.type = 'button';
        tab.className = `hop-sh-sheet-tab${idx === state.workbook.activeSheetIndex ? ' is-active' : ''}`;
        tab.dataset.sheetIndex = String(idx);
        tab.textContent = sheet.name;
        tab.addEventListener('click', () => {
          if (state.editing) edit.commitActiveEdit(0, 0);
          state.workbook.activeSheetIndex = idx;
          resetSelection(ctx);
          ctx.sync(true);
        });
        tab.addEventListener('dblclick', () => renamer.begin(idx));
        tabsRow.appendChild(tab);
      });
    },
    syncStatus() {
      stateSpan.textContent = state.editing ? t('hop.sheet.editing') : `${state.workbook.title} · ${ctx.sheet().name}`;
      const statsCache = statsCacheFor(state);
      const selection = statsCache.selection(state.workbook, ctx.currentRange(), state.workbook.activeSheetIndex, state.version);
      aggSpan.replaceChildren(...selectionSummary(selection));
      const used = statsCache.index(ctx.sheet(), state.version).used;
      const notice = limitsNoticeFor(used, t, getLocale());
      limitSpan.hidden = notice.text === '';
      limitSpan.textContent = notice.text ? `⚠ ${notice.text}` : '';
      if (notice.signature !== announcedLimit) {
        announcedLimit = notice.signature;
        if (notice.text) ctx.toast(notice.text);
      }
      // Only a summary that exists is a control: an empty one must not be a focus stop.
      const hasSummary = aggSpan.childElementCount > 0;
      aggSpan.classList.toggle('is-clickable', hasSummary);
      if (hasSummary) {
        aggSpan.setAttribute('role', 'button');
        aggSpan.tabIndex = 0;
        aggSpan.title = t('hop.sheetInsights.statsStatusTip');
      } else {
        aggSpan.removeAttribute('role');
        aggSpan.removeAttribute('tabindex');
        aggSpan.removeAttribute('title');
      }
    },
  };
  return controller;
}
