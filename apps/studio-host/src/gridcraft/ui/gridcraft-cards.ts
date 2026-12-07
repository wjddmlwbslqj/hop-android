import { formatCellValue } from '../engine/number-format';
import { getCell, parseCellKey, type Worksheet } from '../engine/workbook-model';
import { t } from '../../hop-i18n';

export interface CardsViewOptions {
  onCommitCell: (row: number, col: number, raw: string) => void;
  onClose: () => void;
}

export function renderCardsView(
  container: HTMLElement,
  sheet: Worksheet,
  openRow: number | null,
  onSelectRow: (row: number | null) => void,
  opts: CardsViewOptions,
): void {
  container.replaceChildren();

  let maxRow = 0;
  let maxCol = 0;
  for (const key of Object.keys(sheet.cells)) {
    const pos = parseCellKey(key);
    if (!pos) continue;
    if (pos.row > maxRow) maxRow = pos.row;
    if (pos.col > maxCol) maxCol = pos.col;
  }

  const headerBar = document.createElement('div');
  headerBar.className = 'hop-gc-cards-bar';
  const backBtn = document.createElement('button');
  backBtn.type = 'button';
  backBtn.className = 'hop-gc-cards-btn';
  backBtn.textContent = openRow !== null ? `← ${t('hop.gridcraft.cardsList')}` : `← ${t('hop.gridcraft.backToGrid')}`;
  backBtn.addEventListener('click', () => {
    if (openRow !== null) onSelectRow(null);
    else opts.onClose();
  });

  const title = document.createElement('span');
  title.className = 'hop-gc-cards-title';
  title.textContent = openRow !== null
    ? `${sheet.name} · #${openRow}`
    : `${sheet.name} · ${t('hop.gridcraft.cardsView')}`;

  headerBar.append(backBtn, title);

  if (openRow !== null) {
    const navWrap = document.createElement('div');
    navWrap.className = 'hop-gc-cards-nav';
    const prev = document.createElement('button');
    prev.type = 'button';
    prev.className = 'hop-gc-cards-btn';
    prev.textContent = '▲';
    prev.disabled = openRow <= 1;
    prev.addEventListener('click', () => onSelectRow(Math.max(1, openRow - 1)));
    const next = document.createElement('button');
    next.type = 'button';
    next.className = 'hop-gc-cards-btn';
    next.textContent = '▼';
    next.disabled = openRow >= maxRow;
    next.addEventListener('click', () => onSelectRow(Math.min(maxRow, openRow + 1)));
    navWrap.append(prev, next);
    headerBar.appendChild(navWrap);
  }
  container.appendChild(headerBar);

  const headers: string[] = [];
  for (let c = 0; c <= maxCol; c += 1) {
    const h = getCell(sheet, 0, c);
    headers.push(h ? formatCellValue(h.value, h.style?.numFmt).text : `Col ${c + 1}`);
  }

  if (openRow !== null) {
    const form = document.createElement('div');
    form.className = 'hop-gc-cards-detail';
    for (let c = 0; c <= maxCol; c += 1) {
      const rowEl = document.createElement('label');
      rowEl.className = 'hop-gc-card-field';
      const lbl = document.createElement('span');
      lbl.className = 'hop-gc-card-field-label';
      lbl.textContent = headers[c] || `Col ${c + 1}`;
      const cell = getCell(sheet, openRow, c);
      const input = document.createElement('input');
      input.type = 'text';
      input.className = 'hop-gc-card-field-input';
      input.value = cell?.raw ?? '';
      input.addEventListener('change', () => opts.onCommitCell(openRow, c, input.value));
      rowEl.append(lbl, input);
      form.appendChild(rowEl);
    }
    container.appendChild(form);
    return;
  }

  const list = document.createElement('div');
  list.className = 'hop-gc-cards-list';
  for (let r = 1; r <= maxRow; r += 1) {
    let hasContent = false;
    for (let c = 0; c <= maxCol; c += 1) {
      if (getCell(sheet, r, c)) {
        hasContent = true;
        break;
      }
    }
    if (!hasContent) continue;

    const card = document.createElement('button');
    card.type = 'button';
    card.className = 'hop-gc-card';
    card.dataset.row = String(r);

    const firstCell = getCell(sheet, r, 0);
    const cardTitle = document.createElement('div');
    cardTitle.className = 'hop-gc-card-heading';
    cardTitle.textContent = firstCell ? formatCellValue(firstCell.value, firstCell.style?.numFmt).text : `#${r}`;
    card.appendChild(cardTitle);

    const limit = Math.min(maxCol, 3);
    for (let c = 1; c <= limit; c += 1) {
      const cell = getCell(sheet, r, c);
      const val = cell ? formatCellValue(cell.value, cell.style?.numFmt).text : '';
      const kv = document.createElement('div');
      kv.className = 'hop-gc-card-kv';
      kv.textContent = `${headers[c]}: ${val}`;
      card.appendChild(kv);
    }
    card.addEventListener('click', () => onSelectRow(r));
    list.appendChild(card);
  }
  container.appendChild(list);
}
