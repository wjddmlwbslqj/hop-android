/**
 * Sheet statistics popup. The same modal shell and visual pattern as the slide statistics dialog
 * (`presentation/ui/slide-modal.ts`, `hop-sst-*` classes): workbook counters, the selection block (count / sum /
 * average / min / max, hidden rows) and a per-sheet table. Every number comes from `getStats()` through the view
 * model (`host/bridges/sheet-stats-view.ts`); this file only builds DOM, with `textContent` only (sheet names are
 * user data). While open it follows edits and selection changes (debounced) so the numbers never go stale.
 */
import { getLocale, t } from '../../hop-i18n';
import type { SheetStatsRow } from '../../host/bridges/sheet-stats-rows';
import { buildSheetStatsView, type SheetStatsSheetRow, type SheetStatsView } from '../../host/bridges/sheet-stats-view';
import { openSlideModal, type SlideModal } from '../../presentation/ui/slide-modal';
import type { SheetChangeKind, SheetStats } from './sheet-host-types';

export interface SheetStatsDialogDeps {
  getStats: () => SheetStats;
}

export interface SheetStatsDialog {
  open(): void;
  close(): void;
  isOpen(): boolean;
  /** the sheet changed (edit, selection, load): re-render soon when the popup is open */
  onSheetChange(kind: SheetChangeKind): void;
  destroy(): void;
}

const LIVE_KINDS: ReadonlySet<SheetChangeKind> = new Set(['edit', 'selection', 'load']);
const REFRESH_DELAY_MS = 200;

function el<K extends keyof HTMLElementTagNameMap>(tag: K, className?: string, text?: string): HTMLElementTagNameMap[K] {
  const node = document.createElement(tag);
  if (className) node.className = className;
  if (text !== undefined) node.textContent = text;
  return node;
}

function section(title: string, ...content: HTMLElement[]): HTMLElement {
  const wrap = el('section', 'hop-sst-section');
  wrap.append(el('h4', 'hop-sst-heading', title), ...content);
  return wrap;
}

function definitionList(rows: SheetStatsRow[], group: string): HTMLElement {
  const dl = el('dl', 'hop-sst-grid');
  dl.dataset.shstGroup = group;
  rows.forEach((row, index) => {
    const dt = el('dt', undefined, row.label);
    const dd = el('dd', undefined, row.value);
    dd.dataset.shstRow = String(index);
    dl.append(dt, dd);
  });
  return dl;
}

function sheetsTable(rows: SheetStatsSheetRow[]): HTMLElement {
  const wrap = el('div', 'hop-sst-scroll');
  const table = el('table', 'hop-sst-table hop-shst-sheets');
  const head = el('tr');
  [
    [t('hop.sheetInsights.statsColSheet'), ''],
    [t('hop.sheetInsights.statsColUsed'), 'hop-sst-num'],
    [t('hop.sheetInsights.statsColFormulas'), 'hop-sst-num'],
    [t('hop.sheetInsights.statsColCharts'), 'hop-sst-num'],
  ].forEach(([label, className]) => {
    const th = el('th', className || undefined, label);
    th.scope = 'col';
    head.append(th);
  });
  const thead = el('thead');
  thead.append(head);
  const tbody = el('tbody');
  rows.forEach((row, index) => {
    const tr = el('tr', row.active ? 'is-active' : undefined);
    tr.dataset.shstSheet = String(index);
    const name = el('th', 'hop-shst-sheet-name', row.name);
    name.scope = 'row';
    name.title = row.name;
    if (row.active) name.setAttribute('aria-current', 'true');
    tr.append(name, el('td', 'hop-sst-num', row.used), el('td', 'hop-sst-num', row.formulas), el('td', 'hop-sst-num', row.charts));
    tbody.append(tr);
  });
  table.append(thead, tbody);
  wrap.append(table);
  return wrap;
}

export function buildSheetStatsContent(view: SheetStatsView): HTMLElement[] {
  const blocks = [
    section(t('hop.sheetInsights.statsWorkbook'), definitionList(view.workbook, 'workbook')),
    section(view.selectionHeading, definitionList(view.selection, 'selection'), el('p', 'hop-sst-note', view.activeSheet)),
  ];
  if (view.sheets.length > 0) blocks.push(section(t('hop.sheetInsights.statsSheets'), sheetsTable(view.sheets)));
  return blocks;
}

export function createSheetStatsDialog(deps: SheetStatsDialogDeps): SheetStatsDialog {
  let modal: SlideModal | null = null;
  let content: HTMLElement | null = null;
  let timer: number | null = null;

  const clearTimer = () => {
    if (timer !== null) window.clearTimeout(timer);
    timer = null;
  };

  const render = () => {
    if (!modal || !content) return;
    const scrollTop = modal.body.scrollTop;
    content.replaceChildren(...buildSheetStatsContent(buildSheetStatsView(deps.getStats(), t, getLocale())));
    modal.body.scrollTop = scrollTop;
  };

  const close = () => {
    clearTimer();
    modal?.close();
  };

  return {
    open() {
      if (modal?.isOpen()) {
        render();
        return;
      }
      const opened = openSlideModal({
        id: 'hop-sheet-stats-dialog',
        className: 'hop-sst-dialog hop-shst-dialog',
        title: t('hop.sheetView.statsTitle'),
        closeLabel: t('hop.common.close'),
        onClose: () => {
          clearTimer();
          modal = null;
          content = null;
        },
      });
      modal = opened;
      content = el('div', 'hop-sst-content');
      opened.body.append(content);
      const ok = el('button', 'hop-sl-dialog-primary', t('hop.common.close'));
      ok.type = 'button';
      ok.addEventListener('click', close);
      opened.footer.append(ok);
      render();
      ok.focus({ preventScroll: true });
    },
    close,
    isOpen: () => modal?.isOpen() ?? false,
    onSheetChange(kind) {
      if (!modal?.isOpen() || !LIVE_KINDS.has(kind)) return;
      clearTimer();
      timer = window.setTimeout(() => {
        timer = null;
        render();
      }, REFRESH_DELAY_MS);
    },
    destroy: close,
  };
}
