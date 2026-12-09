/**
 * In-place editing of ONE table cell on the slide canvas (F2, Shift+double-click). A plain double-click opens the table
 * in the side sheet instead (see slide-canvas.ts).
 */

/** Swap the cell content for a text input; `commit` runs once on blur (Enter commits, Escape restores the old text). */
export function beginCellEdit(cell: HTMLElement, text: string, commit: (value: string) => void): void {
  const input = document.createElement('input');
  input.type = 'text';
  input.className = 'hop-sl-cell-input';
  input.value = text;
  cell.innerHTML = '';
  cell.appendChild(input);
  input.focus();
  input.select();
  input.addEventListener('blur', () => commit(input.value), { once: true });
  input.addEventListener('keydown', (event) => {
    // A Hangul/IME composition ends with its own Enter: that one belongs to the IME, not to the cell.
    if (event.isComposing || event.keyCode === 229) return;
    if (event.key === 'Enter') input.blur();
    if (event.key === 'Escape') {
      input.value = text;
      input.blur();
    }
  });
}

export interface TableCellRef {
  elId: string;
  row: number;
  col: number;
}

/** The table cell a pointer event landed on, or null when it was not on a table cell. */
export function tableCellAt(target: EventTarget | null): TableCellRef | null {
  if (!(target instanceof Element)) return null;
  const cell = target.closest<HTMLTableCellElement>('td, th');
  const node = cell?.closest<HTMLElement>('[data-sl-el-id]');
  const row = cell?.parentElement;
  if (!cell || !node?.dataset.slElId || !(row instanceof HTMLTableRowElement)) return null;
  return { elId: node.dataset.slElId, row: row.rowIndex, col: cell.cellIndex };
}
