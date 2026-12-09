/**
 * Slide statistics popup (same visual pattern as the word-count dialog): overview, objects by kind, text counts,
 * and a per-slide table with the estimated talk time. Every number comes from `computeDeckStats` through the
 * view model; this file only builds DOM. While open it follows edits (debounced) so the numbers never go stale.
 */
import { getLocale, t } from '../../hop-i18n';
import { buildStatsViewModel, type StatsRow, type StatsSlideRow, type StatsTextRow, type StatsViewModel } from '../model/slide-stats-view';
import type { DeckStats } from '../model/slide-stats';
import type { SlideHostChangeReason } from './slide-host-state';
import { openSlideModal, type SlideModal } from './slide-modal';

export interface SlideStatsDialogDeps {
  getStats: () => DeckStats;
  /** jump to a slide (the dialog closes first); false when the slide no longer exists */
  goToSlide: (slideId: string) => boolean;
}

export interface SlideStatsDialog {
  open(): void;
  close(): void;
  isOpen(): boolean;
  onHostChange(reason: SlideHostChangeReason): void;
  destroy(): void;
}

const LIVE_REASONS: ReadonlySet<SlideHostChangeReason> = new Set(['edit', 'deck', 'slide']);
const REFRESH_DELAY_MS = 250;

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

function definitionList(rows: StatsRow[]): HTMLElement {
  const dl = el('dl', 'hop-sst-grid');
  for (const row of rows) {
    const dt = el('dt', undefined, row.label);
    const dd = el('dd', undefined, row.value);
    dd.dataset.sstKey = row.key;
    dl.append(dt, dd);
  }
  return dl;
}

function cell(tag: 'td' | 'th', text: string, className?: string): HTMLTableCellElement {
  return el(tag, className, text);
}

function textTable(rows: StatsTextRow[]): HTMLElement {
  const wrap = el('div', 'hop-sst-scroll');
  const table = el('table', 'hop-sst-table hop-sst-text-table');
  const head = el('tr');
  const labels = ['', t('hop.slideStats.colWords'), t('hop.slideStats.colChars'), t('hop.slideStats.colCharsNoSpaces')];
  labels.forEach((label, i) => {
    const th = cell('th', label, i === 0 ? undefined : 'hop-sst-num');
    th.scope = 'col';
    head.append(th);
  });
  const thead = el('thead');
  thead.append(head);
  table.append(thead);
  const tbody = el('tbody');
  for (const row of rows) {
    const tr = el('tr');
    tr.dataset.sstKey = row.key;
    const th = cell('th', row.label);
    th.scope = 'row';
    tr.append(th, cell('td', row.words, 'hop-sst-num'), cell('td', row.chars, 'hop-sst-num'), cell('td', row.charsNoSpaces, 'hop-sst-num'));
    tbody.append(tr);
  }
  table.append(tbody);
  wrap.append(table);
  return wrap;
}

function slideRowEl(row: StatsSlideRow, go: (slideId: string) => void): HTMLTableRowElement {
  const tr = el('tr');
  tr.dataset.slideId = row.slideId;
  tr.dataset.slideIndex = String(row.index1);
  const num = cell('th', String(row.index1), 'hop-sst-num');
  num.scope = 'row';
  const titleCell = el('td', 'hop-sst-title');
  const button = el('button', `hop-sst-go${row.untitled ? ' is-untitled' : ''}`, row.title);
  button.type = 'button';
  button.title = t('hop.slideStats.goToSlide', { n: row.index1 });
  button.setAttribute('aria-label', `${t('hop.slideStats.goToSlide', { n: row.index1 })}: ${row.title}`);
  button.addEventListener('click', () => go(row.slideId));
  titleCell.append(button);
  if (row.flagLabels.length > 0) {
    const flags = el('span', 'hop-sst-flags');
    row.flags.forEach((flag, i) => {
      const chip = el('span', `hop-sst-flag is-${flag}`, row.flagLabels[i]);
      flags.append(chip);
    });
    titleCell.append(flags);
  }
  tr.append(
    num,
    titleCell,
    cell('td', row.objects, 'hop-sst-num is-optional'),
    cell('td', row.words, 'hop-sst-num is-optional'),
    cell('td', row.notesChars, 'hop-sst-num is-optional'),
    cell('td', row.talk, 'hop-sst-num hop-sst-time'),
  );
  return tr;
}

function slidesTable(rows: StatsSlideRow[], go: (slideId: string) => void): HTMLElement {
  const wrap = el('div', 'hop-sst-scroll');
  const table = el('table', 'hop-sst-table hop-sst-slide-table');
  const thead = el('thead');
  const head = el('tr');
  const columns: Array<[string, string]> = [
    ['#', 'hop-sst-num'],
    [t('hop.slideStats.colTitle'), ''],
    [t('hop.slideStats.colObjects'), 'hop-sst-num is-optional'],
    [t('hop.slideStats.colWords'), 'hop-sst-num is-optional'],
    [t('hop.slideStats.colNotesChars'), 'hop-sst-num is-optional'],
    [t('hop.slideStats.colTime'), 'hop-sst-num'],
  ];
  for (const [label, className] of columns) {
    const th = cell('th', label, className);
    th.scope = 'col';
    head.append(th);
  }
  thead.append(head);
  const tbody = el('tbody');
  for (const row of rows) tbody.append(slideRowEl(row, go));
  table.append(thead, tbody);
  wrap.append(table);
  return wrap;
}

export function buildStatsContent(view: StatsViewModel, go: (slideId: string) => void): HTMLElement[] {
  return [
    section(t('hop.slideStats.sectionOverview'), definitionList(view.overview)),
    section(t('hop.slideStats.sectionObjects'), definitionList(view.objects)),
    section(t('hop.slideStats.sectionText'), textTable(view.text)),
    section(t('hop.slideStats.sectionSlides'), slidesTable(view.slides, go), el('p', 'hop-sst-note', t('hop.slideStats.talkTimeNote'))),
  ];
}

export function createSlideStatsDialog(deps: SlideStatsDialogDeps): SlideStatsDialog {
  let modal: SlideModal | null = null;
  let content: HTMLElement | null = null;
  let timer: number | null = null;

  const clearTimer = () => {
    if (timer !== null) window.clearTimeout(timer);
    timer = null;
  };

  const go = (slideId: string) => {
    close();
    deps.goToSlide(slideId);
  };

  const render = () => {
    if (!modal || !content) return;
    const scrollTop = modal.body.scrollTop;
    const view = buildStatsViewModel(deps.getStats(), t, getLocale());
    content.replaceChildren(...buildStatsContent(view, go));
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
        id: 'hop-slide-stats-dialog',
        className: 'hop-sst-dialog',
        title: t('hop.slideStats.title'),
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
    onHostChange(reason) {
      if (!modal?.isOpen() || !LIVE_REASONS.has(reason)) return;
      clearTimer();
      timer = window.setTimeout(() => {
        timer = null;
        render();
      }, REFRESH_DELAY_MS);
    },
    destroy: close,
  };
}
