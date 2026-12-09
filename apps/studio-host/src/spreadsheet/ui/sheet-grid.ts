import { formatCellRef, formatRangeRef, normalizeRange, parseRangeRef, type RangeCoord } from '../engine/cell-ref';
import { computeHiddenFilterRows, evaluateConditionalFormat, getColumnFilterValues } from '../engine/data-ops';
import { extractFormulaRefs } from '../engine/formula-parser';
import { resolveBorderColor, resolveCellColors } from '../engine/cell-colors';
import { formatCellValue } from '../engine/number-format';
import {
  cellKey,
  DEFAULT_COL_WIDTH,
  DEFAULT_ROW_HEIGHT,
  findMergeAt,
  getCell,
  GRID_MAX_COLS,
  GRID_MAX_ROWS,
  type Worksheet,
} from '../engine/workbook-model';
import { scrollToReveal } from '../speech/sheet-speech-highlight';
import { renderChartsLayer, type ChartsLayerCallbacks } from './sheet-charts';
import { t } from '../../hop-i18n';
import { isTellMeShortcut } from '../../host/wordcraft/tell-me-request';

import { isImeKey, typeToEditStart } from './sheet-type-to-edit';

export const HEADER_COL_W = 46;
export const HEADER_ROW_H = 24;

export interface GridViewportCallbacks {
  getSheet(): Worksheet;
  getSheetName(): string;
  getShowFormulas(): boolean;
  getZoom(): number;
  getActiveCell(): { row: number; col: number };
  getSelection(): RangeCoord;
  isEditing(): boolean;
  getEditText(): string;
  getGridBounds?: () => { rows: number; cols: number };
  idPrefix?: string;
  showCharts?: boolean;
  onSelect(active: { row: number; col: number }, anchor: { row: number; col: number }): void;
  onStartEdit(row: number, col: number, initialText?: string): void;
  onEditInput(text: string): void;
  onCommitEdit(moveRowDelta: number, moveColDelta: number): void;
  onCancelEdit(): void;
  onAutoFill(source: RangeCoord, target: RangeCoord): void;
  onResizeCol(col: number, width: number): void;
  onResizeRow(row: number, height: number): void;
  onFilterColumnChange(col: number, allowed: string[] | null): void;
  onKeyCommand(e: KeyboardEvent): boolean;
  onMutateChart: ChartsLayerCallbacks['onMutateChart'];
  onDeleteChart: ChartsLayerCallbacks['onDeleteChart'];
  /** Chart card extras (rendered spec, selection, send buttons); omitted by panes without charts. */
  chartHooks?: Omit<ChartsLayerCallbacks, 'onMutateChart' | 'onDeleteChart'>;
  /** `row:col` keys of find matches on the shown sheet (highlighted with `is-find-hit`). */
  getFindHits?: () => ReadonlySet<string> | null;
  /** The cell is being read aloud right now (highlighted with `is-speaking`). */
  isSpeakingCell?: (row: number, col: number) => boolean;
  /** The grid sits on the dark surface: authored dark text and slate borders are lifted to stay visible. */
  isDarkMode?: () => boolean;
}

export class SheetGrid {
  readonly scrollEl: HTMLDivElement;
  private readonly spacerEl: HTMLDivElement;
  private readonly stickyLayerEl: HTMLDivElement;
  private readonly cellsLayerEl: HTMLDivElement;
  private readonly colHeadersEl: HTMLDivElement;
  private readonly rowHeadersEl: HTMLDivElement;
  private readonly cornerEl: HTMLDivElement;
  private readonly overlayLayerEl: HTMLDivElement;
  private readonly chartsLayerEl: HTMLDivElement;
  private readonly selBoxEl: HTMLDivElement;
  private readonly fillHandleEl: HTMLDivElement;
  private readonly editorEl: HTMLInputElement;
  private filterPopupEl: HTMLDivElement | null = null;

  private hiddenRows = new Set<number>();
  private renderedOnce = false;
  private dragAnchor: { row: number; col: number } | null = null;
  private fillingSource: RangeCoord | null = null;
  /** The editor was opened by an IME key and has received no text yet: closing it must not clear the cell. */
  private imeStartPending = false;
  private readonly handleWindowPointerUp: (e: PointerEvent) => void;

  constructor(private readonly cb: GridViewportCallbacks) {
    const prefix = cb.idPrefix ?? 'hop-sh';

    this.scrollEl = document.createElement('div');
    this.scrollEl.id = `${prefix}-grid-scroll`;
    this.scrollEl.className = 'hop-sh-grid-scroll';
    this.scrollEl.tabIndex = 0;

    this.spacerEl = document.createElement('div');
    this.spacerEl.className = 'hop-sh-spacer';

    this.cellsLayerEl = document.createElement('div');
    this.cellsLayerEl.className = 'hop-sh-cells-layer';

    this.chartsLayerEl = document.createElement('div');
    this.chartsLayerEl.id = `${prefix}-charts-layer`;
    this.chartsLayerEl.className = 'hop-sh-charts-layer';

    this.overlayLayerEl = document.createElement('div');
    this.overlayLayerEl.className = 'hop-sh-overlay-layer';

    this.selBoxEl = document.createElement('div');
    this.selBoxEl.className = 'hop-sh-selection-box';

    this.fillHandleEl = document.createElement('div');
    this.fillHandleEl.id = `${prefix}-fill-handle`;
    this.fillHandleEl.className = 'hop-sh-fill-handle';

    this.editorEl = document.createElement('input');
    this.editorEl.type = 'text';
    this.editorEl.id = `${prefix}-cell-editor`;
    this.editorEl.className = 'hop-sh-cell-editor';
    this.editorEl.hidden = true;

    this.overlayLayerEl.append(this.selBoxEl, this.fillHandleEl, this.editorEl);

    this.stickyLayerEl = document.createElement('div');
    this.stickyLayerEl.className = 'hop-sh-sticky-headers';
    this.cornerEl = document.createElement('div');
    this.cornerEl.className = 'hop-sh-corner';
    this.colHeadersEl = document.createElement('div');
    this.colHeadersEl.className = 'hop-sh-col-headers';
    this.rowHeadersEl = document.createElement('div');
    this.rowHeadersEl.className = 'hop-sh-row-headers';
    this.stickyLayerEl.append(this.cornerEl, this.colHeadersEl, this.rowHeadersEl);

    this.spacerEl.append(this.cellsLayerEl, this.chartsLayerEl, this.overlayLayerEl);
    this.scrollEl.append(this.stickyLayerEl, this.spacerEl);

    this.handleWindowPointerUp = (e: PointerEvent) => {
      if (this.fillingSource) {
        const src = this.fillingSource;
        this.fillingSource = null;
        const hit = this.pointToCell(e.clientX, e.clientY);
        if (hit) {
          const target = normalizeRange(
            { row: Math.min(src.startRow, hit.row), col: Math.min(src.startCol, hit.col) },
            { row: Math.max(src.endRow, hit.row), col: Math.max(src.endCol, hit.col) },
          );
          this.cb.onAutoFill(src, target);
        }
        return;
      }
      this.dragAnchor = null;
    };

    this.bindEvents();
  }

  private maxRows(): number {
    return Math.max(1, Math.min(GRID_MAX_ROWS, this.cb.getGridBounds?.().rows ?? GRID_MAX_ROWS));
  }

  private maxCols(): number {
    return Math.max(1, Math.min(GRID_MAX_COLS, this.cb.getGridBounds?.().cols ?? GRID_MAX_COLS));
  }

  private colWidth(col: number): number {
    return this.cb.getSheet().colWidths[col] ?? DEFAULT_COL_WIDTH;
  }

  private rowHeight(row: number): number {
    if (this.hiddenRows.has(row)) return 0;
    return this.cb.getSheet().rowHeights[row] ?? DEFAULT_ROW_HEIGHT;
  }

  private colLeft(col: number): number {
    let x = HEADER_COL_W;
    for (let c = 0; c < col; c += 1) x += this.colWidth(c);
    return x;
  }

  private rowTop(row: number): number {
    let y = HEADER_ROW_H;
    for (let r = 0; r < row; r += 1) y += this.rowHeight(r);
    return y;
  }

  /** Painted left of a column: a frozen column follows the horizontal scroll so it stays at the left edge. */
  private cellLeft(col: number): number {
    const frozen = col < (this.cb.getSheet().freeze?.col ?? 0);
    return this.colLeft(col) + (frozen ? this.scrollEl.scrollLeft / this.cb.getZoom() : 0);
  }

  /** Painted top of a row: frozen rows keep their real (custom) heights and follow the vertical scroll. */
  private cellTop(row: number): number {
    const frozen = row < (this.cb.getSheet().freeze?.row ?? 0);
    return this.rowTop(row) + (frozen ? this.scrollEl.scrollTop / this.cb.getZoom() : 0);
  }

  private totalWidth(): number {
    let w = HEADER_COL_W;
    const cols = this.maxCols();
    for (let c = 0; c < cols; c += 1) w += this.colWidth(c);
    return w;
  }

  private totalHeight(): number {
    let h = HEADER_ROW_H;
    const rows = this.maxRows();
    for (let r = 0; r < rows; r += 1) h += this.rowHeight(r);
    return h;
  }

  private pointToCell(clientX: number, clientY: number): { row: number; col: number } | null {
    const rect = this.scrollEl.getBoundingClientRect();
    const zoom = this.cb.getZoom();
    const x = (clientX - rect.left) / zoom + this.scrollEl.scrollLeft;
    const y = (clientY - rect.top) / zoom + this.scrollEl.scrollTop;
    if (x < HEADER_COL_W || y < HEADER_ROW_H) return null;

    const cols = this.maxCols();
    const rows = this.maxRows();
    let accX = HEADER_COL_W;
    let col = cols - 1;
    for (let c = 0; c < cols; c += 1) {
      const cw = this.colWidth(c);
      if (x < accX + cw) {
        col = c;
        break;
      }
      accX += cw;
    }

    let accY = HEADER_ROW_H;
    let row = rows - 1;
    for (let r = 0; r < rows; r += 1) {
      const rh = this.rowHeight(r);
      if (rh > 0 && y < accY + rh) {
        row = r;
        break;
      }
      accY += rh;
    }
    return { row, col };
  }

  private colLetter(col: number): string {
    let n = col + 1;
    let out = '';
    while (n > 0) {
      const rem = (n - 1) % 26;
      out = String.fromCharCode(65 + rem) + out;
      n = Math.floor((n - 1) / 26);
    }
    return out;
  }

  private closeFilterPopup(): void {
    if (this.filterPopupEl) {
      this.filterPopupEl.remove();
      this.filterPopupEl = null;
    }
  }

  private openFilterMenu(col: number, anchor: HTMLElement): void {
    this.closeFilterPopup();
    const sheet = this.cb.getSheet();
    const values = getColumnFilterValues(sheet, col);
    const activeAllowed = sheet.filter?.columns[col];
    const checked = new Set(activeAllowed ?? values);

    const popup = document.createElement('div');
    popup.className = 'hop-sh-filter-popup';
    const rect = anchor.getBoundingClientRect();
    const hostRect = this.scrollEl.getBoundingClientRect();
    popup.style.left = `${Math.max(4, rect.left - hostRect.left - 120)}px`;
    popup.style.top = `${Math.max(24, rect.bottom - hostRect.top + 4)}px`;

    const title = document.createElement('div');
    title.className = 'hop-sh-fp-title';
    title.textContent = `${this.colLetter(col)} ${t('hop.sheet.filter')}`;
    popup.appendChild(title);

    const list = document.createElement('div');
    list.className = 'hop-sh-fp-list';
    for (const val of values) {
      const lbl = document.createElement('label');
      lbl.className = 'hop-sh-fp-item';
      const cb = document.createElement('input');
      cb.type = 'checkbox';
      cb.checked = checked.has(val);
      cb.addEventListener('change', () => {
        if (cb.checked) checked.add(val);
        else checked.delete(val);
      });
      const span = document.createElement('span');
      span.textContent = val || t('hop.sheet.blank');
      lbl.append(cb, span);
      list.appendChild(lbl);
    }
    popup.appendChild(list);

    const actions = document.createElement('div');
    actions.className = 'hop-sh-fp-actions';
    const clearBtn = document.createElement('button');
    clearBtn.type = 'button';
    clearBtn.textContent = t('hop.sheet.filterClear');
    clearBtn.addEventListener('click', () => {
      this.closeFilterPopup();
      this.cb.onFilterColumnChange(col, null);
    });
    const okBtn = document.createElement('button');
    okBtn.type = 'button';
    okBtn.className = 'is-primary';
    okBtn.textContent = t('hop.common.ok');
    okBtn.addEventListener('click', () => {
      const next = checked.size === values.length ? null : [...checked];
      this.closeFilterPopup();
      this.cb.onFilterColumnChange(col, next);
    });
    actions.append(clearBtn, okBtn);
    popup.appendChild(actions);

    this.scrollEl.appendChild(popup);
    this.filterPopupEl = popup;
  }

  private bindEvents(): void {
    this.scrollEl.addEventListener('scroll', () => this.render());

    this.cellsLayerEl.addEventListener('pointerdown', (e) => {
      this.closeFilterPopup();
      const targetCell = (e.target as HTMLElement).closest<HTMLElement>('.hop-sh-cell');
      if (!targetCell) return;
      const row = Number(targetCell.dataset.row);
      const col = Number(targetCell.dataset.col);
      if (!Number.isFinite(row) || !Number.isFinite(col)) return;

      if (this.cb.isEditing()) {
        const draft = this.cb.getEditText();
        if (draft.startsWith('=') && /[=(\[,+\-*/^&<>:]$/.test(draft)) {
          e.preventDefault();
          const refText = formatCellRef(row, col);
          this.cb.onEditInput(`${draft}${refText}`);
          this.syncEditorValue();
          return;
        }
        this.finishEdit(0, 0);
      }

      if (e.shiftKey) {
        const cur = this.cb.getActiveCell();
        this.cb.onSelect({ row, col }, cur);
      } else {
        this.dragAnchor = { row, col };
        this.cb.onSelect({ row, col }, { row, col });
      }
      this.scrollEl.focus({ preventScroll: true });
    });

    this.cellsLayerEl.addEventListener('pointermove', (e) => {
      if (this.fillingSource) {
        const hit = this.pointToCell(e.clientX, e.clientY);
        if (hit) {
          const r = normalizeRange(
            { row: this.fillingSource.startRow, col: this.fillingSource.startCol },
            { row: Math.max(this.fillingSource.endRow, hit.row), col: Math.max(this.fillingSource.endCol, hit.col) },
          );
          this.updateSelectionBox(r);
        }
        return;
      }
      if (!this.dragAnchor || !(e.buttons & 1)) return;
      const hit = this.pointToCell(e.clientX, e.clientY);
      if (hit) {
        this.cb.onSelect(hit, this.dragAnchor);
      }
    });

    window.addEventListener('pointerup', this.handleWindowPointerUp);

    this.cellsLayerEl.addEventListener('dblclick', (e) => {
      const targetCell = (e.target as HTMLElement).closest<HTMLElement>('.hop-sh-cell');
      if (!targetCell) return;
      const row = Number(targetCell.dataset.row);
      const col = Number(targetCell.dataset.col);
      if (Number.isFinite(row) && Number.isFinite(col)) {
        this.cb.onStartEdit(row, col);
      }
    });

    this.fillHandleEl.addEventListener('pointerdown', (e) => {
      e.preventDefault();
      e.stopPropagation();
      this.fillingSource = { ...this.cb.getSelection() };
    });

    this.editorEl.addEventListener('input', () => {
      this.imeStartPending = false;
      this.cb.onEditInput(this.editorEl.value);
    });
    this.editorEl.addEventListener('compositionstart', () => {
      this.imeStartPending = false;
    });
    this.editorEl.addEventListener('keydown', (e) => {
      // Ctrl+K (Tell Me) is no text-editing key: it reaches the global shortcut listener, every other key stays here
      if (!isTellMeShortcut(e)) e.stopPropagation();
      // Enter/Tab/Escape that confirm or cancel an IME composition (Hangul, kana, pinyin) belong to the IME.
      if (isImeKey(e)) return;
      if (e.key === 'Enter') {
        e.preventDefault();
        this.finishEdit(e.shiftKey ? -1 : 1, 0);
        this.scrollEl.focus({ preventScroll: true });
      } else if (e.key === 'Tab') {
        e.preventDefault();
        this.finishEdit(0, e.shiftKey ? -1 : 1);
        this.scrollEl.focus({ preventScroll: true });
      } else if (e.key === 'Escape') {
        e.preventDefault();
        this.cb.onCancelEdit();
        this.scrollEl.focus({ preventScroll: true });
      }
    });

    this.scrollEl.addEventListener('keydown', (e) => {
      if (this.cb.isEditing() || e.target === this.editorEl) return;
      if (this.cb.onKeyCommand(e)) {
        e.preventDefault();
        return;
      }
      const typed = typeToEditStart(e);
      if (typed === null) return;
      // A printable key starts the edit with that character; an IME key (Hangul, Android hardware keyboard)
      // opens an empty editor WITHOUT preventDefault so the composition that started lands in the editor.
      if (typed !== '') e.preventDefault();
      const active = this.cb.getActiveCell();
      this.cb.onStartEdit(active.row, active.col, typed);
      this.imeStartPending = typed === '';
    });
  }

  /** Commits the editor, unless an IME key opened it and no text ever arrived (then the cell stays as it was). */
  private finishEdit(moveRow: number, moveCol: number): void {
    const pending = this.imeStartPending;
    this.imeStartPending = false;
    if (pending && this.editorEl.value === '') this.cb.onCancelEdit();
    else this.cb.onCommitEdit(moveRow, moveCol);
  }

  private updateSelectionBox(range: RangeCoord): void {
    const left = this.cellLeft(range.startCol);
    const top = this.cellTop(range.startRow);
    let right = left;
    for (let c = range.startCol; c <= range.endCol; c += 1) right += this.colWidth(c);
    let bottom = top;
    for (let r = range.startRow; r <= range.endRow; r += 1) bottom += this.rowHeight(r);

    const width = Math.max(0, right - left);
    const height = Math.max(0, bottom - top);
    this.selBoxEl.style.left = `${left}px`;
    this.selBoxEl.style.top = `${top}px`;
    this.selBoxEl.style.width = `${width}px`;
    this.selBoxEl.style.height = `${height}px`;
    this.fillHandleEl.style.left = `${left + width - 4}px`;
    this.fillHandleEl.style.top = `${top + height - 4}px`;
  }

  syncEditorValue(): void {
    if (!this.cb.isEditing()) return;
    this.editorEl.value = this.cb.getEditText();
    this.renderRefHighlights(this.cb.getEditText());
  }

  focusEditor(): void {
    this.editorEl.focus();
  }

  scrollActiveIntoView(): void {
    const active = this.cb.getActiveCell();
    const x = this.colLeft(active.col);
    const y = this.rowTop(active.row);
    const w = this.colWidth(active.col);
    const h = this.rowHeight(active.row);
    const vw = this.scrollEl.clientWidth;
    const vh = this.scrollEl.clientHeight;
    if (x < this.scrollEl.scrollLeft + HEADER_COL_W) {
      this.scrollEl.scrollLeft = Math.max(0, x - HEADER_COL_W);
    } else if (x + w > this.scrollEl.scrollLeft + vw) {
      this.scrollEl.scrollLeft = x + w - vw + 16;
    }
    if (y < this.scrollEl.scrollTop + HEADER_ROW_H) {
      this.scrollEl.scrollTop = Math.max(0, y - HEADER_ROW_H);
    } else if (y + h > this.scrollEl.scrollTop + vh) {
      this.scrollEl.scrollTop = y + h - vh + 16;
    }
  }

  /**
   * Brings a cell into view without touching the selection (the read-aloud highlight follows its row). A frozen row
   * is always on screen, so it never scrolls vertically.
   */
  scrollCellIntoView(row: number, col: number): void {
    const zoom = this.cb.getZoom();
    const frozenRow = row < (this.cb.getSheet().freeze?.row ?? 0);
    const next = scrollToReveal(
      { x: this.colLeft(col) * zoom, y: this.rowTop(row) * zoom, w: this.colWidth(col) * zoom, h: this.rowHeight(row) * zoom },
      { left: this.scrollEl.scrollLeft, top: this.scrollEl.scrollTop, width: this.scrollEl.clientWidth, height: this.scrollEl.clientHeight },
      { headerW: HEADER_COL_W * zoom, headerH: HEADER_ROW_H * zoom, frozenRow },
    );
    this.scrollEl.scrollLeft = next.left;
    this.scrollEl.scrollTop = next.top;
  }

  private renderRefHighlights(formulaText: string): void {
    this.overlayLayerEl.querySelectorAll('.hop-sh-ref-box').forEach((el) => el.remove());
    if (!formulaText.startsWith('=')) return;
    const spans = extractFormulaRefs(formulaText);
    const activeSheetName = this.cb.getSheetName().toLowerCase();
    const rows = this.maxRows();
    const cols = this.maxCols();

    for (const span of spans) {
      if (span.sheet && span.sheet.toLowerCase() !== activeSheetName) continue;
      const parsed = parseRangeRef(span.range);
      if (!parsed) continue;
      const startRow = Math.min(rows - 1, Math.max(0, parsed.startRow));
      const endRow = Math.min(rows - 1, Math.max(startRow, parsed.endRow));
      const startCol = Math.min(cols - 1, Math.max(0, parsed.startCol));
      const endCol = Math.min(cols - 1, Math.max(startCol, parsed.endCol));
      const box = document.createElement('div');
      box.className = 'hop-sh-ref-box';
      const x = this.colLeft(startCol);
      const y = this.rowTop(startRow);
      let w = 0;
      for (let c = startCol; c <= endCol; c += 1) w += this.colWidth(c);
      let h = 0;
      for (let r = startRow; r <= endRow; r += 1) h += this.rowHeight(r);
      box.style.left = `${x}px`;
      box.style.top = `${y}px`;
      box.style.width = `${w}px`;
      box.style.height = `${h}px`;
      box.style.borderColor = span.color;
      this.overlayLayerEl.insertBefore(box, this.selBoxEl);
    }
  }

  render(): void {
    const sheet = this.cb.getSheet();
    const rowsLimit = this.maxRows();
    const colsLimit = this.maxCols();
    this.hiddenRows = computeHiddenFilterRows(sheet);
    const zoom = this.cb.getZoom();
    const totalW = this.totalWidth();
    const totalH = this.totalHeight();
    this.spacerEl.style.width = `${totalW}px`;
    this.spacerEl.style.height = `${totalH}px`;
    this.spacerEl.style.transform = zoom !== 1 ? `scale(${zoom})` : '';
    this.spacerEl.style.transformOrigin = 'top left';

    const scrollLeft = this.scrollEl.scrollLeft / zoom;
    const scrollTop = this.scrollEl.scrollTop / zoom;
    const viewW = (this.scrollEl.clientWidth || 960) / zoom;
    const viewH = (this.scrollEl.clientHeight || 520) / zoom;

    this.stickyLayerEl.style.transform = zoom !== 1 ? `scale(${zoom})` : '';
    this.stickyLayerEl.style.transformOrigin = 'top left';

    const visibleCols: number[] = [];
    const freezeCols = sheet.freeze?.col ?? 0;
    let x = HEADER_COL_W;
    for (let c = 0; c < colsLimit; c += 1) {
      const w = this.colWidth(c);
      if (c < freezeCols || (x + w >= scrollLeft - 120 && x <= scrollLeft + viewW + 180)) visibleCols.push(c);
      x += w;
    }

    const freezeRows = sheet.freeze?.row ?? 0;
    const visibleRows: number[] = [];
    const seenRows = new Set<number>();
    let y = HEADER_ROW_H;
    for (let r = 0; r < rowsLimit; r += 1) {
      const h = this.rowHeight(r);
      if (h > 0 && (r < freezeRows || (y + h >= scrollTop - 80 && y <= scrollTop + viewH + 140))) {
        if (!seenRows.has(r)) {
          seenRows.add(r);
          visibleRows.push(r);
        }
      }
      y += h;
    }

    this.colHeadersEl.style.left = `${-scrollLeft}px`;
    this.colHeadersEl.replaceChildren();
    const sel = this.cb.getSelection();
    for (const c of visibleCols) {
      const cw = this.colWidth(c);
      const colLeft = this.cellLeft(c);
      const hdr = document.createElement('div');
      hdr.className = `hop-sh-col-hdr${c >= sel.startCol && c <= sel.endCol ? ' is-selected' : ''}${c < freezeCols ? ' is-frozen' : ''}`;
      hdr.style.left = `${colLeft}px`;
      hdr.style.width = `${cw}px`;
      hdr.textContent = this.colLetter(c);
      hdr.addEventListener('click', (e) => {
        if ((e.target as HTMLElement).closest('.hop-sh-col-resizer')) return;
        this.cb.onSelect({ row: 0, col: c }, { row: Math.min(49, rowsLimit - 1), col: c });
      });

      const resizer = document.createElement('div');
      resizer.className = 'hop-sh-col-resizer';
      resizer.addEventListener('pointerdown', (e) => {
        e.preventDefault();
        e.stopPropagation();
        const startX = e.clientX;
        const origW = cw;
        const onMove = (ev: PointerEvent) => {
          hdr.style.width = `${Math.max(40, Math.round(origW + (ev.clientX - startX) / zoom))}px`;
        };
        const onUp = (ev: PointerEvent) => {
          window.removeEventListener('pointermove', onMove);
          window.removeEventListener('pointerup', onUp);
          this.cb.onResizeCol(c, Math.max(40, Math.round(origW + (ev.clientX - startX) / zoom)));
        };
        window.addEventListener('pointermove', onMove);
        window.addEventListener('pointerup', onUp);
      });
      resizer.addEventListener('dblclick', (e) => {
        e.stopPropagation();
        this.cb.onResizeCol(c, Math.max(72, Math.min(260, cw + 32)));
      });
      hdr.appendChild(resizer);
      this.colHeadersEl.appendChild(hdr);
    }

    this.rowHeadersEl.style.top = `${-scrollTop}px`;
    this.rowHeadersEl.replaceChildren();
    for (const r of visibleRows) {
      const rh = this.rowHeight(r);
      const rowTop = this.cellTop(r);
      const hdr = document.createElement('div');
      hdr.className = `hop-sh-row-hdr${r >= sel.startRow && r <= sel.endRow ? ' is-selected' : ''}${r < freezeRows ? ' is-frozen' : ''}`;
      hdr.style.top = `${rowTop}px`;
      hdr.style.height = `${rh}px`;
      hdr.textContent = String(r + 1);
      hdr.addEventListener('click', (e) => {
        if ((e.target as HTMLElement).closest('.hop-sh-row-resizer')) return;
        this.cb.onSelect({ row: r, col: 0 }, { row: r, col: Math.min(15, colsLimit - 1) });
      });

      const resizer = document.createElement('div');
      resizer.className = 'hop-sh-row-resizer';
      resizer.addEventListener('pointerdown', (e) => {
        e.preventDefault();
        e.stopPropagation();
        const startY = e.clientY;
        const origH = rh;
        const onUp = (ev: PointerEvent) => {
          window.removeEventListener('pointerup', onUp);
          this.cb.onResizeRow(r, Math.max(18, Math.round(origH + (ev.clientY - startY) / zoom)));
        };
        window.addEventListener('pointerup', onUp);
      });
      hdr.appendChild(resizer);
      this.rowHeadersEl.appendChild(hdr);
    }

    const frag = document.createDocumentFragment();
    const showFormulas = this.cb.getShowFormulas();
    const showGrid = sheet.showGridlines !== false;
    const filter = sheet.filter;
    const findHits = this.cb.getFindHits?.() ?? null;
    const isSpeaking = this.cb.isSpeakingCell;
    const dark = this.cb.isDarkMode?.() ?? false;

    for (const r of visibleRows) {
      const rh = this.rowHeight(r);
      const isFrozenRow = r < freezeRows;
      const rowTop = this.cellTop(r);

      for (const c of visibleCols) {
        const merge = findMergeAt(sheet, r, c);
        if (merge && (merge.startRow !== r || merge.startCol !== c)) continue;

        let cw = 0;
        let ch = 0;
        if (merge) {
          for (let mc = merge.startCol; mc <= Math.min(colsLimit - 1, merge.endCol); mc += 1) cw += this.colWidth(mc);
          for (let mr = merge.startRow; mr <= Math.min(rowsLimit - 1, merge.endRow); mr += 1) ch += this.rowHeight(mr);
        } else {
          cw = this.colWidth(c);
          ch = rh;
        }

        const cellEl = document.createElement('div');
        const hit = findHits?.has(cellKey(r, c)) ? ' is-find-hit' : '';
        const speaking = isSpeaking?.(r, c) ? ' is-speaking' : '';
        const frozenCol = c < freezeCols ? ' is-frozen-col' : '';
        cellEl.className = `hop-sh-cell${showGrid ? '' : ' no-grid'}${isFrozenRow ? ' is-frozen' : ''}${frozenCol}${hit}${speaking}`;
        cellEl.dataset.row = String(r);
        cellEl.dataset.col = String(c);
        cellEl.dataset.ref = formatCellRef(r, c);
        cellEl.style.left = `${this.cellLeft(c)}px`;
        cellEl.style.top = `${rowTop}px`;
        cellEl.style.width = `${cw}px`;
        cellEl.style.height = `${ch}px`;

        const data = getCell(sheet, r, c);
        const cf = evaluateConditionalFormat(sheet, r, c);
        const style = data?.style;

        const formatted = data
          ? showFormulas && data.raw.startsWith('=')
            ? { text: data.raw, colorHint: undefined }
            : formatCellValue(data.value, style?.numFmt)
          : null;
        const colors = resolveCellColors({
          bg: cf.bg ?? style?.bg,
          color: cf.color ?? style?.color,
          hint: formatted?.colorHint,
          dark,
        });
        if (colors.bg) cellEl.style.backgroundColor = colors.bg;
        if (colors.color) cellEl.style.color = colors.color;
        if (style?.bold) cellEl.style.fontWeight = '700';
        if (style?.italic) cellEl.style.fontStyle = 'italic';
        if (style?.underline || style?.strikethrough) {
          cellEl.style.textDecoration = [
            style.underline ? 'underline' : '',
            style.strikethrough ? 'line-through' : '',
          ]
            .filter(Boolean)
            .join(' ');
        }
        if (style?.fontSizePt) cellEl.style.fontSize = `${style.fontSizePt}pt`;
        if (style?.wrap) cellEl.classList.add('is-wrap');
        if (style?.borders) {
          const fmtB = (side: { style: 'thin' | 'medium' | 'double'; color?: string } | undefined) => {
            if (!side) return '';
            const w = side.style === 'double' ? '3px double' : side.style === 'medium' ? '2px solid' : '1px solid';
            return `${w} ${resolveBorderColor(side.color, '#334155', dark)}`;
          };
          if (style.borders.top) cellEl.style.borderTop = fmtB(style.borders.top);
          if (style.borders.right) cellEl.style.borderRight = fmtB(style.borders.right);
          if (style.borders.bottom) cellEl.style.borderBottom = fmtB(style.borders.bottom);
          if (style.borders.left) cellEl.style.borderLeft = fmtB(style.borders.left);
        }

        if (cf.dataBarPct !== undefined) {
          const bar = document.createElement('div');
          bar.className = 'hop-sh-databar';
          bar.style.width = `${cf.dataBarPct}%`;
          bar.style.backgroundColor = cf.dataBarColor ?? 'rgba(16, 124, 65, 0.22)';
          cellEl.appendChild(bar);
        }

        if (data && formatted) {
          const align = style?.hAlign ?? (typeof data.value === 'number' ? 'right' : typeof data.value === 'boolean' ? 'center' : 'left');
          cellEl.style.justifyContent = align === 'right' ? 'flex-end' : align === 'center' ? 'center' : 'flex-start';
          cellEl.style.textAlign = align;
          const span = document.createElement('span');
          span.className = 'hop-sh-cell-text';
          span.textContent = formatted.text;
          cellEl.appendChild(span);

          if (data.note) {
            cellEl.title = data.note;
            const dot = document.createElement('span');
            dot.className = 'hop-sh-note-dot';
            cellEl.appendChild(dot);
          }
        }

        if (filter && r === filter.range.startRow && c >= filter.range.startCol && c <= filter.range.endCol) {
          const fBtn = document.createElement('button');
          fBtn.type = 'button';
          fBtn.className = `hop-sh-filter-btn${filter.columns[c] ? ' is-filtered' : ''}`;
          fBtn.textContent = '▾';
          fBtn.title = t('hop.sheet.filter');
          fBtn.addEventListener('pointerdown', (e) => e.stopPropagation());
          fBtn.addEventListener('click', (e) => {
            e.stopPropagation();
            this.openFilterMenu(c, fBtn);
          });
          cellEl.appendChild(fBtn);
        }

        frag.appendChild(cellEl);
      }
    }

    this.cellsLayerEl.replaceChildren(frag);
    this.updateSelectionBox(sel);

    const editing = this.cb.isEditing();
    this.editorEl.hidden = !editing;
    if (editing) {
      const act = this.cb.getActiveCell();
      const merge = findMergeAt(sheet, act.row, act.col);
      const er = merge ? merge.startRow : act.row;
      const ec = merge ? merge.startCol : act.col;
      this.editorEl.style.left = `${this.cellLeft(ec)}px`;
      this.editorEl.style.top = `${this.cellTop(er)}px`;
      this.editorEl.style.width = `${Math.max(this.colWidth(ec), 140)}px`;
      this.editorEl.style.height = `${this.rowHeight(er)}px`;
      this.editorEl.value = this.cb.getEditText();
      this.renderRefHighlights(this.cb.getEditText());
    } else {
      const activeCell = getCell(sheet, this.cb.getActiveCell().row, this.cb.getActiveCell().col);
      this.renderRefHighlights(activeCell?.raw ?? '');
    }

    if (this.cb.showCharts !== false) {
      renderChartsLayer(this.chartsLayerEl, sheet, {
        ...this.cb.chartHooks,
        onMutateChart: this.cb.onMutateChart,
        onDeleteChart: this.cb.onDeleteChart,
      });
    } else {
      this.chartsLayerEl.replaceChildren();
    }

    this.renderedOnce = true;
    void formatRangeRef;
    void this.renderedOnce;
  }

  destroy(): void {
    window.removeEventListener('pointerup', this.handleWindowPointerUp);
    this.closeFilterPopup();
    this.scrollEl.remove();
  }
}
