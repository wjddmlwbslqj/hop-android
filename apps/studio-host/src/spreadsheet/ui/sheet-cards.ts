import { formatCellValue } from '../engine/number-format';
import { getCell, type Worksheet } from '../engine/workbook-model';
import { t } from '../../hop-i18n';
import { buildCardsModel, cardNumber, type CardsModel } from './sheet-cards-model';

export interface CardsViewOptions {
  onCommitCell: (row: number, col: number, raw: string) => void;
  onClose: () => void;
  /** Logical table size (side sheet): blank rows/columns of a new table still get cards. */
  bounds?: { rows: number; cols: number };
  /** First data row. Default 1 (row 0 is the header); 0 for a table without header row. */
  firstDataRow?: number;
  /**
   * Default true: the caller re-renders after `onCommitCell` (sheet workspace, legacy).
   * false: the caller does NOT re-render, so the focused field and the soft keyboard stay; the view then lets
   * Enter jump to the next field (keyboard "next") instead.
   */
  rerenderOnCommit?: boolean;
}

function headerLabels(sheet: Worksheet, model: CardsModel, hasHeaderRow: boolean): string[] {
  const labels: string[] = [];
  for (let c = 0; c <= model.maxCol; c += 1) {
    const header = hasHeaderRow ? getCell(sheet, 0, c) : undefined;
    const text = header ? formatCellValue(header.value, header.style?.numFmt).text : '';
    labels.push(text || t('hop.sideSheet.colHeading', { n: String(c + 1) }));
  }
  return labels;
}

function renderBar(
  container: HTMLElement,
  sheet: Worksheet,
  openRow: number | null,
  model: CardsModel,
  onSelectRow: (row: number | null) => void,
  opts: CardsViewOptions,
): void {
  const headerBar = document.createElement('div');
  headerBar.className = 'hop-sh-cards-bar';
  const backBtn = document.createElement('button');
  backBtn.type = 'button';
  backBtn.className = 'hop-sh-cards-btn';
  backBtn.textContent = openRow !== null ? `← ${t('hop.sheet.cardsList')}` : `← ${t('hop.sheet.backToGrid')}`;
  backBtn.addEventListener('click', () => {
    if (openRow !== null) onSelectRow(null);
    else opts.onClose();
  });

  const title = document.createElement('span');
  title.className = 'hop-sh-cards-title';
  title.textContent =
    openRow !== null
      ? `${sheet.name} · #${cardNumber(openRow, model.firstDataRow)}`
      : `${sheet.name} · ${t('hop.sheet.cardsView')}`;
  headerBar.append(backBtn, title);

  if (openRow !== null) {
    const navWrap = document.createElement('div');
    navWrap.className = 'hop-sh-cards-nav';
    const prev = document.createElement('button');
    prev.type = 'button';
    prev.className = 'hop-sh-cards-btn';
    prev.textContent = '▲';
    prev.setAttribute('aria-label', '▲');
    prev.disabled = openRow <= model.firstDataRow;
    prev.addEventListener('click', () => onSelectRow(Math.max(model.firstDataRow, openRow - 1)));
    const next = document.createElement('button');
    next.type = 'button';
    next.className = 'hop-sh-cards-btn';
    next.textContent = '▼';
    next.setAttribute('aria-label', '▼');
    next.disabled = openRow >= model.maxRow;
    next.addEventListener('click', () => onSelectRow(Math.min(model.maxRow, openRow + 1)));
    navWrap.append(prev, next);
    headerBar.appendChild(navWrap);
  }
  container.appendChild(headerBar);
}

function renderDetail(
  container: HTMLElement,
  sheet: Worksheet,
  openRow: number,
  model: CardsModel,
  headers: string[],
  opts: CardsViewOptions,
): void {
  const form = document.createElement('div');
  form.className = 'hop-sh-cards-detail';
  const keepFocus = opts.rerenderOnCommit === false;
  const inputs: HTMLInputElement[] = [];
  for (let c = 0; c <= model.maxCol; c += 1) {
    const rowEl = document.createElement('label');
    rowEl.className = 'hop-sh-card-field';
    const lbl = document.createElement('span');
    lbl.className = 'hop-sh-card-field-label';
    lbl.textContent = headers[c];
    const input = document.createElement('input');
    input.type = 'text';
    input.className = 'hop-sh-card-field-input';
    input.value = getCell(sheet, openRow, c)?.raw ?? '';
    input.dataset.col = String(c);
    if (keepFocus) input.enterKeyHint = c < model.maxCol ? 'next' : 'done';
    input.addEventListener('change', () => opts.onCommitCell(openRow, c, input.value));
    input.addEventListener('keydown', (event) => {
      if (!keepFocus || event.key !== 'Enter') return;
      event.preventDefault();
      const following = inputs[c + 1];
      if (following) following.focus();
      else input.blur();
    });
    inputs.push(input);
    rowEl.append(lbl, input);
    form.appendChild(rowEl);
  }
  container.appendChild(form);
}

function renderList(
  container: HTMLElement,
  sheet: Worksheet,
  model: CardsModel,
  headers: string[],
  onSelectRow: (row: number | null) => void,
): void {
  const list = document.createElement('div');
  list.className = 'hop-sh-cards-list';
  for (const r of model.rows) {
    const card = document.createElement('button');
    card.type = 'button';
    card.className = 'hop-sh-card';
    card.dataset.row = String(r);

    const firstCell = getCell(sheet, r, 0);
    const heading = firstCell ? formatCellValue(firstCell.value, firstCell.style?.numFmt).text : '';
    const cardTitle = document.createElement('div');
    cardTitle.className = 'hop-sh-card-heading';
    cardTitle.textContent = heading || `#${cardNumber(r, model.firstDataRow)}`;
    card.appendChild(cardTitle);

    const limit = Math.min(model.maxCol, 3);
    for (let c = 1; c <= limit; c += 1) {
      const cell = getCell(sheet, r, c);
      const kv = document.createElement('div');
      kv.className = 'hop-sh-card-kv';
      kv.textContent = `${headers[c]}: ${cell ? formatCellValue(cell.value, cell.style?.numFmt).text : ''}`;
      card.appendChild(kv);
    }
    card.addEventListener('click', () => onSelectRow(r));
    list.appendChild(card);
  }
  container.appendChild(list);
}

export function renderCardsView(
  container: HTMLElement,
  sheet: Worksheet,
  openRow: number | null,
  onSelectRow: (row: number | null) => void,
  opts: CardsViewOptions,
): void {
  container.replaceChildren();
  const model = buildCardsModel(sheet, { bounds: opts.bounds, firstDataRow: opts.firstDataRow });
  const headers = headerLabels(sheet, model, model.firstDataRow > 0);
  renderBar(container, sheet, openRow, model, onSelectRow, opts);
  if (openRow !== null) renderDetail(container, sheet, openRow, model, headers, opts);
  else renderList(container, sheet, model, headers, onSelectRow);
}
