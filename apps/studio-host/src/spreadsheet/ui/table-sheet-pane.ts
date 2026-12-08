import type { EventBus } from '@/upstream/core';
import { showToast } from '@/upstream/ui';
import { detectDesktopPlatform } from '../../core/platform';
import { t } from '../../hop-i18n';
import { OPEN_TABLE_SHEET_EVENT } from '../../command/commands/table';
import { recalculateWorkbook } from '../engine/calc-engine';
import { colIndexToName, formatCellRef, formatRangeRef, normalizeRange, parseRangeRef, type RangeCoord } from '../engine/cell-ref';
import { autoFillRange } from '../engine/data-ops';
import { formatCellValue, parseUserInput } from '../engine/number-format';
import {
  cellKey,
  clearRange,
  createEmptySheet,
  createWorkbook,
  getCell,
  mergeRange,
  parseCellKey,
  setCellStyle,
  unmergeRange,
  WorkbookHistory,
  type CellStyle,
  type Workbook,
  type Worksheet,
} from '../engine/workbook-model';
import { buildSheetTableSnapshot, type SheetTableSnapshot } from '../table-insert';
import { SheetGrid } from './sheet-grid';
import { createSheetKeypad } from './sheet-keypad';

const MAX_TABLE_ROWS = 30;
const MAX_TABLE_COLS = 15;
const PICKER_ROWS = 8;
const PICKER_COLS = 8;

export interface TableSheetPaneOptions {
  eventBus: EventBus;
  editorRow?: HTMLElement | null;
  studioRoot?: HTMLElement | null;
  onInsertTable: (snapshot: SheetTableSnapshot) => Promise<void> | void;
}

export interface TableSheetPaneController {
  element: HTMLElement;
  open(): void;
  close(): void;
  isOpen(): boolean;
  destroy(): void;
}

function clampDim(val: number, max: number): number {
  if (!Number.isFinite(val)) return 1;
  return Math.max(1, Math.min(max, Math.trunc(val)));
}

function createInitialTableWorkbook(
  rows: number,
  cols: number,
  opts: { headerRow: boolean; totalRow: boolean },
): Workbook {
  const sheet = createEmptySheet(t('hop.tableSheet.title'), 'table-sheet');
  sheet.showGridlines = true;
  const colW = cols <= 3 ? 105 : cols <= 5 ? 92 : 80;
  for (let c = 0; c < cols; c += 1) {
    sheet.colWidths[c] = colW;
  }

  if (opts.headerRow) {
    for (let c = 0; c < cols; c += 1) {
      sheet.cells[cellKey(0, c)] = {
        raw: '',
        value: '',
        style: {
          bold: true,
          bg: '#E8F5E9',
          color: '#0F5132',
          hAlign: 'center',
        },
      };
    }
  }

  if (opts.totalRow && rows >= 2) {
    const rTotal = rows - 1;
    const startRow1 = opts.headerRow && rows >= 3 ? 2 : 1;
    const endRow1 = Math.max(startRow1, rTotal);
    const totalStyle: CellStyle = { bold: true, bg: '#F1F5F9' };
    sheet.cells[cellKey(rTotal, 0)] = {
      raw: t('hop.tableSheet.totalLabel'),
      value: t('hop.tableSheet.totalLabel'),
      style: totalStyle,
    };
    for (let c = 1; c < cols; c += 1) {
      const colName = colIndexToName(c);
      sheet.cells[cellKey(rTotal, c)] = {
        raw: `=SUM(${colName}${startRow1}:${colName}${endRow1})`,
        value: null,
        style: { ...totalStyle, hAlign: 'right' },
      };
    }
  }

  const wb = createWorkbook('table-builder.xlsx', [sheet]);
  recalculateWorkbook(wb);
  return wb;
}

export function mountTableSheetPane(options: TableSheetPaneOptions): TableSheetPaneController {
  const editorRow = options.editorRow ?? (typeof document !== 'undefined' ? document.getElementById('hop-editor-row') : null);
  const studioRoot = options.studioRoot ?? (typeof document !== 'undefined' ? document.getElementById('studio-root') : null);

  let isOpen = false;
  let phase: 'setup' | 'editor' = 'setup';
  let bounds = { rows: 4, cols: 3 };
  let headerRow = true;
  let totalRow = false;

  let workbook: Workbook = createInitialTableWorkbook(bounds.rows, bounds.cols, { headerRow, totalRow });
  const history = new WorkbookHistory(60);
  let active = { row: 0, col: 0 };
  let anchor = { row: 0, col: 0 };
  let editing = false;
  let editText = '';

  const pane = document.createElement('aside');
  pane.id = 'hop-table-sheet-pane';
  pane.className = 'hop-ts-pane';
  pane.hidden = true;
  pane.dataset.tsPhase = 'setup';
  pane.setAttribute('aria-label', t('hop.tableSheet.title'));

  // Desktop left-edge splitter handle
  const resizer = document.createElement('div');
  resizer.className = 'hop-ts-resizer';
  resizer.addEventListener('pointerdown', (e) => {
    if (window.innerWidth <= 760) return;
    e.preventDefault();
    const startX = e.clientX;
    const origW = pane.getBoundingClientRect().width || 460;
    const onMove = (ev: PointerEvent) => {
      const next = Math.max(300, Math.min(window.innerWidth * 0.72, origW + (startX - ev.clientX)));
      pane.style.width = `${Math.round(next)}px`;
    };
    const onUp = () => {
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onUp);
    };
    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', onUp);
  });

  // Header
  const header = document.createElement('div');
  header.className = 'hop-ts-header';
  const titleWrap = document.createElement('div');
  titleWrap.className = 'hop-ts-title-wrap';
  const titleEl = document.createElement('span');
  titleEl.className = 'hop-ts-title';
  titleEl.textContent = `📊 ${t('hop.tableSheet.title')}`;
  const dimBadge = document.createElement('span');
  dimBadge.id = 'hop-ts-dim-badge';
  dimBadge.className = 'hop-ts-dim-badge';
  titleWrap.append(titleEl, dimBadge);

  const headerActions = document.createElement('div');
  headerActions.className = 'hop-ts-header-actions';

  const backSetupBtn = document.createElement('button');
  backSetupBtn.id = 'hop-ts-back-setup-btn';
  backSetupBtn.type = 'button';
  backSetupBtn.className = 'hop-ts-btn';
  backSetupBtn.textContent = t('hop.tableSheet.changeSize');

  const insertBtn = document.createElement('button');
  insertBtn.id = 'hop-ts-insert-btn';
  insertBtn.type = 'button';
  insertBtn.className = 'hop-ts-btn is-primary';
  insertBtn.textContent = `✓ ${t('hop.tableSheet.insertIntoDoc')}`;

  const closeBtn = document.createElement('button');
  closeBtn.type = 'button';
  closeBtn.className = 'hop-ts-close';
  closeBtn.textContent = '×';
  closeBtn.setAttribute('aria-label', t('hop.common.close'));
  closeBtn.addEventListener('click', () => close());

  headerActions.append(backSetupBtn, insertBtn, closeBtn);
  header.append(titleWrap, headerActions);

  // ── Phase 1: Initial Setup Body ──
  const setupWrap = document.createElement('div');
  setupWrap.className = 'hop-ts-setup';

  const setupHeading = document.createElement('h3');
  setupHeading.className = 'hop-ts-setup-heading';
  setupHeading.textContent = t('hop.tableSheet.setupTitle');
  const setupSub = document.createElement('p');
  setupSub.className = 'hop-ts-setup-sub';
  setupSub.textContent = t('hop.tableSheet.setupSubtitle');

  const sizePreview = document.createElement('div');
  sizePreview.className = 'hop-ts-size-badge';

  const pickerGrid = document.createElement('div');
  pickerGrid.className = 'hop-ts-picker-grid';
  const pickerCells: HTMLButtonElement[][] = [];
  for (let r = 1; r <= PICKER_ROWS; r += 1) {
    const rowBtns: HTMLButtonElement[] = [];
    for (let c = 1; c <= PICKER_COLS; c += 1) {
      const cellBtn = document.createElement('button');
      cellBtn.type = 'button';
      cellBtn.className = 'hop-ts-picker-cell';
      cellBtn.dataset.r = String(r);
      cellBtn.dataset.c = String(c);
      cellBtn.setAttribute('aria-label', `${r}x${c}`);
      cellBtn.addEventListener('pointerenter', () => highlightPicker(r, c));
      cellBtn.addEventListener('click', () => {
        bounds = { rows: r, cols: c };
        syncSetupUi();
      });
      pickerGrid.appendChild(cellBtn);
      rowBtns.push(cellBtn);
    }
    pickerCells.push(rowBtns);
  }
  pickerGrid.addEventListener('pointerleave', () => highlightPicker(bounds.rows, bounds.cols));

  const dimControls = document.createElement('div');
  dimControls.className = 'hop-ts-dim-controls';

  const mkDimField = (id: string, label: string, max: number, getVal: () => number, setVal: (n: number) => void) => {
    const wrap = document.createElement('label');
    wrap.className = 'hop-ts-dim-field';
    const lbl = document.createElement('span');
    lbl.textContent = label;
    const ctrl = document.createElement('div');
    ctrl.className = 'hop-ts-stepper';
    const dec = document.createElement('button');
    dec.type = 'button';
    dec.textContent = '−';
    const input = document.createElement('input');
    input.id = id;
    input.type = 'number';
    input.min = '1';
    input.max = String(max);
    input.value = String(getVal());
    const inc = document.createElement('button');
    inc.type = 'button';
    inc.textContent = '+';

    dec.addEventListener('click', () => {
      setVal(clampDim(getVal() - 1, max));
      syncSetupUi();
    });
    inc.addEventListener('click', () => {
      setVal(clampDim(getVal() + 1, max));
      syncSetupUi();
    });
    input.addEventListener('change', () => {
      setVal(clampDim(Number(input.value), max));
      syncSetupUi();
    });
    ctrl.append(dec, input, inc);
    wrap.append(lbl, ctrl);
    return { wrap, input };
  };

  const rowsField = mkDimField('hop-ts-rows', t('hop.tableSheet.rows'), MAX_TABLE_ROWS, () => bounds.rows, (n) => { bounds.rows = n; });
  const colsField = mkDimField('hop-ts-cols', t('hop.tableSheet.cols'), MAX_TABLE_COLS, () => bounds.cols, (n) => { bounds.cols = n; });
  dimControls.append(rowsField.wrap, colsField.wrap);

  const optionsWrap = document.createElement('div');
  optionsWrap.className = 'hop-ts-options';

  const mkCheck = (id: string, label: string, checked: boolean, onChange: (v: boolean) => void) => {
    const lbl = document.createElement('label');
    lbl.className = 'hop-ts-check';
    const cb = document.createElement('input');
    cb.id = id;
    cb.type = 'checkbox';
    cb.checked = checked;
    cb.addEventListener('change', () => onChange(cb.checked));
    const span = document.createElement('span');
    span.textContent = label;
    lbl.append(cb, span);
    return { lbl, cb };
  };

  const hdrCheck = mkCheck('hop-ts-header-row', t('hop.tableSheet.headerRow'), headerRow, (v) => { headerRow = v; });
  const totalCheck = mkCheck('hop-ts-total-row', t('hop.tableSheet.totalRow'), totalRow, (v) => { totalRow = v; });
  optionsWrap.append(hdrCheck.lbl, totalCheck.lbl);

  const setupFooter = document.createElement('div');
  setupFooter.className = 'hop-ts-setup-footer';

  const quickBlankBtn = document.createElement('button');
  quickBlankBtn.id = 'hop-ts-quick-blank-btn';
  quickBlankBtn.type = 'button';
  quickBlankBtn.className = 'hop-ts-btn';
  quickBlankBtn.textContent = t('hop.tableSheet.insertBlank');

  const startBtn = document.createElement('button');
  startBtn.id = 'hop-ts-start-btn';
  startBtn.type = 'button';
  startBtn.className = 'hop-ts-btn is-primary';
  startBtn.textContent = `▶ ${t('hop.tableSheet.startEditing')}`;

  setupFooter.append(quickBlankBtn, startBtn);
  setupWrap.append(setupHeading, setupSub, sizePreview, pickerGrid, dimControls, optionsWrap, setupFooter);

  // ── Phase 2: Bounded Side Sheet Editor ──
  const editorWrap = document.createElement('div');
  editorWrap.className = 'hop-ts-editor';

  const toolbar = document.createElement('div');
  toolbar.className = 'hop-ts-toolbar';

  const mkTbBtn = (label: string, title: string, onClick: () => void, actionId?: string) => {
    const b = document.createElement('button');
    b.type = 'button';
    b.className = 'hop-sh-rbtn';
    if (actionId) b.dataset.tsAction = actionId;
    b.textContent = label;
    b.title = title;
    b.addEventListener('mousedown', (e) => e.preventDefault());
    b.addEventListener('click', onClick);
    return b;
  };

  const bgPick = document.createElement('input');
  bgPick.id = 'hop-ts-bg-color';
  bgPick.type = 'color';
  bgPick.className = 'hop-sh-color';
  bgPick.value = '#e8f5e9';
  bgPick.title = t('hop.sheet.fillColor');

  const fgPick = document.createElement('input');
  fgPick.id = 'hop-ts-fg-color';
  fgPick.type = 'color';
  fgPick.className = 'hop-sh-color';
  fgPick.value = '#111827';
  fgPick.title = t('hop.sheet.textColor');

  const keypadToggleBtn = mkTbBtn('🔢', t('hop.sheet.keypad'), () => {
    const shown = keypad.toggle();
    keypadToggleBtn.classList.toggle('is-active', shown);
  }, 'keypad');
  keypadToggleBtn.id = 'hop-ts-keypad-toggle';

  const sheet = (): Worksheet => workbook.sheets[0];
  const clampCoord = (pos: { row: number; col: number }) => ({
    row: Math.max(0, Math.min(bounds.rows - 1, pos.row)),
    col: Math.max(0, Math.min(bounds.cols - 1, pos.col)),
  });
  const currentRange = (): RangeCoord => normalizeRange(clampCoord(active), clampCoord(anchor));
  const commitHistory = () => history.push(workbook);

  const pruneOutOfBounds = () => {
    const s = sheet();
    for (const k of Object.keys(s.cells)) {
      const pos = parseCellKey(k);
      if (pos && (pos.row >= bounds.rows || pos.col >= bounds.cols)) {
        delete s.cells[k];
      }
    }
    s.merges = s.merges
      .map((m) => normalizeRange({ row: m.startRow, col: m.startCol }, { row: m.endRow, col: m.endCol }))
      .filter((m) => m.startRow < bounds.rows && m.startCol < bounds.cols)
      .map((m) => ({
        startRow: m.startRow,
        startCol: m.startCol,
        endRow: Math.min(bounds.rows - 1, m.endRow),
        endCol: Math.min(bounds.cols - 1, m.endCol),
      }))
      .filter((m) => m.endRow > m.startRow || m.endCol > m.startCol);
    active = clampCoord(active);
    anchor = clampCoord(anchor);
  };

  const applyToSelection = (fn: (s: Worksheet, r: number, c: number) => void) => {
    commitHistory();
    const s = sheet();
    const rng = currentRange();
    for (let r = rng.startRow; r <= rng.endRow; r += 1) {
      for (let c = rng.startCol; c <= rng.endCol; c += 1) {
        fn(s, r, c);
      }
    }
    syncEditor();
  };

  const handleAutoSum = () => {
    const s = sheet();
    const rng = currentRange();
    let targetRow = active.row;
    let targetCol = active.col;
    let sumRange = '';

    if (rng.startRow === rng.endRow && rng.startCol === rng.endCol) {
      let rAbove = active.row - 1;
      while (rAbove >= 0 && typeof getCell(s, rAbove, active.col)?.value === 'number') rAbove -= 1;
      if (rAbove < active.row - 1) {
        sumRange = formatRangeRef(rAbove + 1, active.col, active.row - 1, active.col);
      } else {
        let cLeft = active.col - 1;
        while (cLeft >= 0 && typeof getCell(s, active.row, cLeft)?.value === 'number') cLeft -= 1;
        if (cLeft < active.col - 1) {
          sumRange = formatRangeRef(active.row, cLeft + 1, active.row, active.col - 1);
        }
      }
    } else if (rng.endRow + 1 < bounds.rows) {
      targetRow = rng.endRow + 1;
      targetCol = rng.startCol;
      sumRange = formatRangeRef(rng.startRow, rng.startCol, rng.endRow, rng.endCol);
    }

    if (!sumRange) {
      editing = true;
      editText = '=SUM(';
      syncEditor();
      formulaInput.focus();
      return;
    }

    commitHistory();
    s.cells[cellKey(targetRow, targetCol)] = {
      raw: `=SUM(${sumRange})`,
      value: null,
      style: { bold: true, hAlign: 'right' },
    };
    active = clampCoord({ row: targetRow, col: targetCol });
    anchor = { ...active };
    syncEditor();
  };

  const adjustBounds = (dRows: number, dCols: number) => {
    if (editing) commitEdit(0, 0);
    commitHistory();
    bounds = {
      rows: clampDim(bounds.rows + dRows, MAX_TABLE_ROWS),
      cols: clampDim(bounds.cols + dCols, MAX_TABLE_COLS),
    };
    pruneOutOfBounds();
    syncEditor();
  };

  const boldBtn = mkTbBtn('B', t('command.format.bold.label'), () => {
    const cur = Boolean(getCell(sheet(), active.row, active.col)?.style?.bold);
    applyToSelection((s, r, c) => setCellStyle(s, r, c, { bold: !cur }));
  }, 'bold');
  const italicBtn = mkTbBtn('I', t('command.format.italic.label'), () => {
    const cur = Boolean(getCell(sheet(), active.row, active.col)?.style?.italic);
    applyToSelection((s, r, c) => setCellStyle(s, r, c, { italic: !cur }));
  }, 'italic');

  bgPick.addEventListener('change', () => applyToSelection((s, r, c) => setCellStyle(s, r, c, { bg: bgPick.value })));
  fgPick.addEventListener('change', () => applyToSelection((s, r, c) => setCellStyle(s, r, c, { color: fgPick.value })));

  toolbar.append(
    mkTbBtn('↶', t('command.edit.undo.label'), () => {
      const prev = history.undo(workbook);
      if (prev) { workbook = prev; pruneOutOfBounds(); syncEditor(); }
    }, 'undo'),
    mkTbBtn('↷', t('command.edit.redo.label'), () => {
      const next = history.redo(workbook);
      if (next) { workbook = next; pruneOutOfBounds(); syncEditor(); }
    }, 'redo'),
    boldBtn,
    italicBtn,
    bgPick,
    fgPick,
    mkTbBtn('⫷', t('command.format.alignLeft.label'), () => applyToSelection((s, r, c) => setCellStyle(s, r, c, { hAlign: 'left' }))),
    mkTbBtn('☰', t('command.format.alignCenter.label'), () => applyToSelection((s, r, c) => setCellStyle(s, r, c, { hAlign: 'center' }))),
    mkTbBtn('⫸', t('command.format.alignRight.label'), () => applyToSelection((s, r, c) => setCellStyle(s, r, c, { hAlign: 'right' }))),
    mkTbBtn('₩', t('hop.sheet.fmtCurrency'), () => applyToSelection((s, r, c) => setCellStyle(s, r, c, { numFmt: '₩#,##0' }))),
    mkTbBtn('%', t('hop.sheet.fmtPercent'), () => applyToSelection((s, r, c) => setCellStyle(s, r, c, { numFmt: '0.0%' }))),
    mkTbBtn(',0', t('hop.sheet.fmtComma'), () => applyToSelection((s, r, c) => setCellStyle(s, r, c, { numFmt: '#,##0' }))),
    mkTbBtn('Σ', 'SUM', handleAutoSum, 'autosum'),
    mkTbBtn(t('hop.sheet.merge'), t('hop.sheet.merge'), () => {
      commitHistory();
      const s = sheet();
      const rng = currentRange();
      if (rng.startRow === rng.endRow && rng.startCol === rng.endCol) unmergeRange(s, rng);
      else mergeRange(s, rng);
      syncEditor();
    }, 'merge'),
    mkTbBtn(t('hop.tableSheet.addRow'), t('hop.tableSheet.addRow'), () => adjustBounds(1, 0), 'add-row'),
    mkTbBtn(t('hop.tableSheet.removeRow'), t('hop.tableSheet.removeRow'), () => adjustBounds(-1, 0), 'del-row'),
    mkTbBtn(t('hop.tableSheet.addCol'), t('hop.tableSheet.addCol'), () => adjustBounds(0, 1), 'add-col'),
    mkTbBtn(t('hop.tableSheet.removeCol'), t('hop.tableSheet.removeCol'), () => adjustBounds(0, -1), 'del-col'),
    keypadToggleBtn,
  );

  // Formula Bar
  const formulaBar = document.createElement('div');
  formulaBar.className = 'hop-sh-formula-bar';
  const nameBox = document.createElement('input');
  nameBox.id = 'hop-ts-name-box';
  nameBox.type = 'text';
  nameBox.className = 'hop-sh-name-box';
  nameBox.value = 'A1';
  nameBox.addEventListener('keydown', (e) => {
    if (e.key !== 'Enter') return;
    e.preventDefault();
    const parsed = parseRangeRef(nameBox.value.trim());
    if (parsed) {
      active = clampCoord({ row: parsed.startRow, col: parsed.startCol });
      anchor = clampCoord({ row: parsed.endRow, col: parsed.endCol });
      syncEditor();
    }
  });
  const fxBtn = document.createElement('button');
  fxBtn.type = 'button';
  fxBtn.className = 'hop-sh-fx-btn';
  fxBtn.textContent = 'fx';
  fxBtn.addEventListener('click', () => {
    editing = true;
    if (!editText.startsWith('=')) editText = `=${editText}`;
    syncEditor();
    formulaInput.focus();
  });
  const formulaInput = document.createElement('input');
  formulaInput.id = 'hop-ts-formula-input';
  formulaInput.type = 'text';
  formulaInput.className = 'hop-sh-formula-input';
  formulaInput.placeholder = t('hop.sheet.formulaPlaceholder');

  const commitEdit = (moveRow = 0, moveCol = 0) => {
    if (!editing) return;
    const target = clampCoord(active);
    const raw = editText;
    editing = false;
    editText = '';

    commitHistory();
    const s = sheet();
    const prev = getCell(s, target.row, target.col);
    if (raw === '' && !prev?.style && !prev?.note) {
      delete s.cells[cellKey(target.row, target.col)];
    } else if (raw.startsWith('=')) {
      s.cells[cellKey(target.row, target.col)] = { ...(prev ?? {}), raw, value: null };
    } else {
      const parsed = parseUserInput(raw);
      const nextStyle = parsed.inferredNumFmt && !prev?.style?.numFmt
        ? { ...(prev?.style ?? {}), numFmt: parsed.inferredNumFmt }
        : prev?.style;
      s.cells[cellKey(target.row, target.col)] = {
        raw,
        value: parsed.value,
        ...(nextStyle ? { style: nextStyle } : {}),
      };
    }

    if (moveRow !== 0 || moveCol !== 0) {
      active = clampCoord({ row: active.row + moveRow, col: active.col + moveCol });
      anchor = { ...active };
    }
    syncEditor(true);
  };

  formulaInput.addEventListener('focus', () => {
    if (!editing) {
      editing = true;
      editText = getCell(sheet(), active.row, active.col)?.raw ?? '';
      grid.render();
    }
  });
  formulaInput.addEventListener('input', () => {
    editing = true;
    editText = formulaInput.value;
    grid.syncEditorValue();
  });
  formulaInput.addEventListener('keydown', (e) => {
    e.stopPropagation();
    if (e.key === 'Enter') {
      e.preventDefault();
      commitEdit(1, 0);
    } else if (e.key === 'Escape') {
      e.preventDefault();
      editing = false;
      editText = '';
      syncEditor();
    }
  });
  formulaBar.append(nameBox, fxBtn, formulaInput);

  const stage = document.createElement('div');
  stage.className = 'hop-sh-stage';

  const grid = new SheetGrid({
    idPrefix: 'hop-ts',
    showCharts: false,
    getGridBounds: () => bounds,
    getSheet: sheet,
    getSheetName: () => sheet().name,
    getShowFormulas: () => false,
    getZoom: () => 1,
    getActiveCell: () => active,
    getSelection: currentRange,
    isEditing: () => editing,
    getEditText: () => editText,
    onSelect: (nextActive, nextAnchor) => {
      active = clampCoord(nextActive);
      anchor = clampCoord(nextAnchor);
      syncEditor();
    },
    onStartEdit: (row, col, initialText) => {
      active = clampCoord({ row, col });
      anchor = { ...active };
      editing = true;
      editText = initialText !== undefined ? initialText : getCell(sheet(), active.row, active.col)?.raw ?? '';
      syncEditor();
      grid.focusEditor();
    },
    onEditInput: (text) => {
      editText = text;
      formulaInput.value = text;
    },
    onCommitEdit: commitEdit,
    onCancelEdit: () => {
      editing = false;
      editText = '';
      syncEditor();
    },
    onAutoFill: (source, target) => {
      commitHistory();
      const clamped: RangeCoord = {
        startRow: Math.max(0, Math.min(bounds.rows - 1, target.startRow)),
        startCol: Math.max(0, Math.min(bounds.cols - 1, target.startCol)),
        endRow: Math.max(0, Math.min(bounds.rows - 1, target.endRow)),
        endCol: Math.max(0, Math.min(bounds.cols - 1, target.endCol)),
      };
      autoFillRange(sheet(), source, clamped);
      anchor = { row: clamped.endRow, col: clamped.endCol };
      syncEditor();
    },
    onResizeCol: (col, w) => {
      sheet().colWidths[col] = w;
      syncEditor();
    },
    onResizeRow: (row, h) => {
      sheet().rowHeights[row] = h;
      syncEditor();
    },
    onFilterColumnChange: () => undefined,
    onKeyCommand: (e) => {
      const mod = e.ctrlKey || e.metaKey;
      if (mod && e.key.toLowerCase() === 'z') {
        const prev = history.undo(workbook);
        if (prev) { workbook = prev; pruneOutOfBounds(); syncEditor(); }
        return true;
      }
      if (mod && e.key.toLowerCase() === 'y') {
        const next = history.redo(workbook);
        if (next) { workbook = next; pruneOutOfBounds(); syncEditor(); }
        return true;
      }
      if (e.key === 'F2') {
        editing = true;
        editText = getCell(sheet(), active.row, active.col)?.raw ?? '';
        syncEditor();
        grid.focusEditor();
        return true;
      }
      if (e.key === 'Delete' || e.key === 'Backspace') {
        commitHistory();
        clearRange(sheet(), currentRange(), 'contents');
        syncEditor();
        return true;
      }
      if (e.key === 'Enter' || e.key === 'Tab' || e.key.startsWith('Arrow')) {
        let dr = 0;
        let dc = 0;
        if (e.key === 'ArrowUp') dr = -1;
        else if (e.key === 'ArrowDown' || (e.key === 'Enter' && !e.shiftKey)) dr = 1;
        else if (e.key === 'Enter' && e.shiftKey) dr = -1;
        else if (e.key === 'ArrowLeft' || (e.key === 'Tab' && e.shiftKey)) dc = -1;
        else if (e.key === 'ArrowRight' || (e.key === 'Tab' && !e.shiftKey)) dc = 1;

        active = clampCoord({ row: active.row + dr, col: active.col + dc });
        if (!e.shiftKey || e.key === 'Enter' || e.key === 'Tab') anchor = { ...active };
        syncEditor(true);
        return true;
      }
      return false;
    },
    onMutateChart: () => undefined,
    onDeleteChart: () => undefined,
  });

  stage.appendChild(grid.scrollEl);

  const keypad = createSheetKeypad(
    (action) => {
      if (action.type === 'keyboard') {
        keypad.toggle(false);
        grid.focusEditor();
        return;
      }
      if (action.type === 'sum') {
        handleAutoSum();
        return;
      }
      if (action.type === 'enter') {
        commitEdit(1, 0);
        return;
      }
      if (action.type === 'tab') {
        commitEdit(0, 1);
        return;
      }
      if (!editing) {
        editing = true;
        editText = getCell(sheet(), active.row, active.col)?.raw ?? '';
      }
      if (action.type === 'backspace') editText = editText.slice(0, -1);
      else if (action.type === 'text') editText += action.value;
      formulaInput.value = editText;
      syncEditor();
    },
    { id: 'hop-ts-keypad' },
  );

  editorWrap.append(toolbar, formulaBar, stage, keypad.element);
  pane.append(resizer, header, setupWrap, editorWrap);
  editorRow?.appendChild(pane);

  function highlightPicker(r: number, c: number): void {
    const rr = Math.min(PICKER_ROWS, Math.max(1, r));
    const cc = Math.min(PICKER_COLS, Math.max(1, c));
    for (let i = 0; i < PICKER_ROWS; i += 1) {
      for (let j = 0; j < PICKER_COLS; j += 1) {
        pickerCells[i][j].classList.toggle('is-active', i < r && j < c);
      }
    }
    sizePreview.textContent = t('hop.tableSheet.sizePreview', {
      rows: String(r <= PICKER_ROWS ? rr : bounds.rows),
      cols: String(c <= PICKER_COLS ? cc : bounds.cols),
    });
  }

  function syncSetupUi(): void {
    rowsField.input.value = String(bounds.rows);
    colsField.input.value = String(bounds.cols);
    hdrCheck.cb.checked = headerRow;
    totalCheck.cb.checked = totalRow;
    highlightPicker(bounds.rows, bounds.cols);
    sizePreview.textContent = t('hop.tableSheet.sizePreview', {
      rows: String(bounds.rows),
      cols: String(bounds.cols),
    });
    dimBadge.textContent = `${bounds.rows} × ${bounds.cols}`;
  }

  function syncPhaseUi(): void {
    pane.dataset.tsPhase = phase;
    setupWrap.hidden = phase !== 'setup';
    editorWrap.hidden = phase !== 'editor';
    backSetupBtn.hidden = phase !== 'editor';
    insertBtn.hidden = phase !== 'editor';
    dimBadge.textContent = `${bounds.rows} × ${bounds.cols}`;
  }

  function syncEditor(scrollIntoView = false): void {
    recalculateWorkbook(workbook);
    grid.render();
    if (scrollIntoView) grid.scrollActiveIntoView();
    const rng = currentRange();
    nameBox.value =
      rng.startRow === rng.endRow && rng.startCol === rng.endCol
        ? formatCellRef(rng.startRow, rng.startCol)
        : formatRangeRef(rng.startRow, rng.startCol, rng.endRow, rng.endCol);
    const cell = getCell(sheet(), active.row, active.col);
    formulaInput.value = editing ? editText : cell?.raw ?? '';
    boldBtn.classList.toggle('is-active', Boolean(cell?.style?.bold));
    italicBtn.classList.toggle('is-active', Boolean(cell?.style?.italic));
    if (cell?.style?.bg) bgPick.value = cell.style.bg;
    if (cell?.style?.color) fgPick.value = cell.style.color;
    dimBadge.textContent = `${bounds.rows} × ${bounds.cols}`;
  }

  const startSideEditor = () => {
    bounds = {
      rows: clampDim(Number(rowsField.input.value), MAX_TABLE_ROWS),
      cols: clampDim(Number(colsField.input.value), MAX_TABLE_COLS),
    };
    workbook = createInitialTableWorkbook(bounds.rows, bounds.cols, { headerRow, totalRow });
    history.clear();
    active = { row: 0, col: 0 };
    anchor = { row: 0, col: 0 };
    editing = false;
    editText = '';
    phase = 'editor';
    syncPhaseUi();
    if (detectDesktopPlatform() === 'android' || (typeof window !== 'undefined' && window.innerWidth <= 820)) {
      keypad.toggle(true);
      keypadToggleBtn.classList.add('is-active');
    } else {
      keypad.toggle(false);
      keypadToggleBtn.classList.remove('is-active');
    }
    syncEditor(false);
    grid.scrollEl.focus({ preventScroll: true });
  };

  startBtn.addEventListener('click', startSideEditor);

  quickBlankBtn.addEventListener('click', () => {
    bounds = {
      rows: clampDim(Number(rowsField.input.value), MAX_TABLE_ROWS),
      cols: clampDim(Number(colsField.input.value), MAX_TABLE_COLS),
    };
    const wb = createInitialTableWorkbook(bounds.rows, bounds.cols, { headerRow, totalRow });
    const snapshot = buildSheetTableSnapshot(wb, 0, bounds.rows, bounds.cols, { headerRow });
    void Promise.resolve(options.onInsertTable(snapshot)).then(() => close());
  });

  backSetupBtn.addEventListener('click', () => {
    if (editing) commitEdit(0, 0);
    phase = 'setup';
    syncPhaseUi();
    syncSetupUi();
  });

  insertBtn.addEventListener('click', () => {
    if (editing) commitEdit(0, 0);
    const snapshot = buildSheetTableSnapshot(workbook, 0, bounds.rows, bounds.cols, { headerRow });
    void Promise.resolve(options.onInsertTable(snapshot)).then(() => close());
  });

  const open = () => {
    if (!isOpen) {
      phase = 'setup';
      bounds = { rows: 4, cols: 3 };
      headerRow = true;
      totalRow = false;
      editing = false;
      editText = '';
    }
    isOpen = true;
    pane.hidden = false;
    if (editorRow) editorRow.dataset.tableSheetOpen = 'true';
    if (studioRoot) studioRoot.dataset.tableSheetOpen = 'true';
    syncPhaseUi();
    syncSetupUi();
    if (phase === 'editor') syncEditor(false);
  };

  const close = () => {
    if (!isOpen) return;
    isOpen = false;
    editing = false;
    editText = '';
    pane.hidden = true;
    if (editorRow) delete editorRow.dataset.tableSheetOpen;
    if (studioRoot) delete studioRoot.dataset.tableSheetOpen;
  };

  const unsubOpen = options.eventBus.on(OPEN_TABLE_SHEET_EVENT, () => open());
  const unsubSwap = options.eventBus.on('document-swapped', () => close());

  void showToast;
  void formatCellValue;

  return {
    element: pane,
    open,
    close,
    isOpen: () => isOpen,
    destroy() {
      close();
      if (typeof unsubOpen === 'function') unsubOpen();
      if (typeof unsubSwap === 'function') unsubSwap();
      grid.destroy();
      keypad.destroy();
      pane.remove();
    },
  };
}
