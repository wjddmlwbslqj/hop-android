import { openOrShareFileOnAndroid } from '../../core/android-bridge';
import { detectDesktopPlatform } from '../../core/platform';
import { getLocale, t } from '../../hop-i18n';
import { showToast } from '@/upstream/ui';
import { recalculateWorkbook, summarizeSelection } from '../engine/calc-engine';
import { formatCellRef, formatRangeRef, normalizeRange, parseRangeRef, type RangeCoord } from '../engine/cell-ref';
import { autoFillRange, sortRange } from '../engine/data-ops';
import { FUNCTION_CATALOG } from '../engine/formula-functions';
import { extractFormulaRefs } from '../engine/formula-parser';
import { formatCellValue, parseUserInput } from '../engine/number-format';
import { createSampleWorkbook, type SampleWorkbookId } from '../engine/sample-workbooks';
import {
  addSheet,
  cellKey,
  clearRange,
  deleteCols,
  deleteRows,
  getCell,
  GRID_MAX_COLS,
  GRID_MAX_ROWS,
  insertCols,
  insertRows,
  mergeRange,
  parseCellKey,
  parseTsvClipboard,
  serializeRangeToTsv,
  setCellStyle,
  unmergeRange,
  WorkbookHistory,
  type CellStyle,
  type ChartType,
  type Workbook,
  type Worksheet,
} from '../engine/workbook-model';
import { exportSheetToDelimited, parseDelimitedToWorkbook } from '../io/csv-codec';
import { readXlsxBytes } from '../io/xlsx-read';
import { writeXlsxBytes } from '../io/xlsx-write';
import { buildSheetRangeSnapshot, type SheetTableSnapshot } from '../table-insert';
import { renderCardsView } from './sheet-cards';
import { SheetGrid } from './sheet-grid';
import { createSheetKeypad, type KeypadController } from './sheet-keypad';
import { createSheetRibbon, type SheetRibbonController } from './sheet-ribbon';

export interface SheetTableTransferPayload {
  title: string;
  headers: string[];
  rows: string[][];
  snapshot: SheetTableSnapshot;
}

export interface SheetHostOptions {
  studioRoot?: HTMLElement | null;
  onInsertTableIntoDocument: (payload: SheetTableTransferPayload) => Promise<void> | void;
  onExitToDocuments: () => void;
  onOpenFilePicker: () => void;
  onStatusMessage?: (message: string) => void;
}

export interface SheetHostController {
  element: HTMLElement;
  isVisible(): boolean;
  show(): void;
  hide(): void;
  openBlank(): void;
  openSample(id: SampleWorkbookId): void;
  openFileBytes(bytes: Uint8Array, fileName: string): Promise<void>;
  getWorkbook(): Workbook;
  exportXlsxBytes(): Promise<Uint8Array>;
  destroy(): void;
}

function downloadBlob(bytes: Uint8Array, fileName: string, mime: string): void {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  const blob = new Blob([copy], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  a.click();
  window.setTimeout(() => URL.revokeObjectURL(url), 4000);
}

export function mountSheetHost(options: SheetHostOptions): SheetHostController {
  const studioRoot = options.studioRoot ?? document.getElementById('studio-root');
  const lang = (): 'ko' | 'en' => (getLocale() === 'en' ? 'en' : 'ko');

  let workbook: Workbook = createSampleWorkbook('sales', lang());
  const history = new WorkbookHistory(80);
  let visible = false;
  let active = { row: 0, col: 0 };
  let anchor = { row: 0, col: 0 };
  let editing = false;
  let editText = '';
  let showFormulas = false;
  let cardsOpen = false;
  let openCardRow: number | null = null;
  let zoom = 1;
  let findQuery = '';

  const root = document.createElement('section');
  root.id = 'hop-sheet-workspace';
  root.className = 'hop-sh-workspace';
  root.hidden = true;
  root.setAttribute('aria-label', t('hop.sheet.title'));

  const sheet = (): Worksheet => workbook.sheets[workbook.activeSheetIndex] ?? workbook.sheets[0];
  const currentRange = (): RangeCoord => normalizeRange(active, anchor);

  const commitHistory = () => {
    history.push(workbook);
  };

  const triggerSync = (scrollIntoView = false) => {
    recalculateWorkbook(workbook);
    if (!cardsOpen) {
      grid.render();
      if (scrollIntoView) grid.scrollActiveIntoView();
    } else {
      renderCardsView(cardsWrap, sheet(), openCardRow, (nextRow) => {
        openCardRow = nextRow;
        triggerSync(false);
      }, {
        onCommitCell: (r, c, raw) => {
          commitHistory();
          const parsed = parseUserInput(raw);
          const s = sheet();
          s.cells[cellKey(r, c)] = {
            ...(s.cells[cellKey(r, c)] ?? {}),
            raw,
            value: parsed.value,
          };
          triggerSync(false);
        },
        onClose: () => {
          cardsOpen = false;
          cardsWrap.hidden = true;
          grid.scrollEl.hidden = false;
          triggerSync(false);
        },
      });
    }
    syncFormulaBar();
    syncSheetTabs();
    syncStatusBar();
    ribbon.syncSelectionStyle(getCell(sheet(), active.row, active.col)?.style, {
      canUndo: history.canUndo(),
      canRedo: history.canRedo(),
      showFormulas,
    });
  };

  const commitActiveEdit = (moveRow = 0, moveCol = 0) => {
    if (!editing) return;
    const targetRow = active.row;
    const targetCol = active.col;
    const raw = editText;
    editing = false;
    editText = '';

    commitHistory();
    const s = sheet();
    const prev = getCell(s, targetRow, targetCol);
    if (raw === '' && !prev?.style && !prev?.note) {
      delete s.cells[cellKey(targetRow, targetCol)];
    } else if (raw.startsWith('=')) {
      s.cells[cellKey(targetRow, targetCol)] = { ...(prev ?? {}), raw, value: null };
    } else {
      const parsed = parseUserInput(raw);
      const nextStyle = parsed.inferredNumFmt && !prev?.style?.numFmt
        ? { ...(prev?.style ?? {}), numFmt: parsed.inferredNumFmt }
        : prev?.style;
      s.cells[cellKey(targetRow, targetCol)] = {
        raw,
        value: parsed.value,
        ...(nextStyle ? { style: nextStyle } : {}),
        ...(prev?.note ? { note: prev.note } : {}),
      };
    }

    if (moveRow !== 0 || moveCol !== 0) {
      active = {
        row: Math.max(0, Math.min(GRID_MAX_ROWS - 1, active.row + moveRow)),
        col: Math.max(0, Math.min(GRID_MAX_COLS - 1, active.col + moveCol)),
      };
      anchor = { ...active };
    }
    triggerSync(true);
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
    triggerSync(false);
  };

  const handleAutoSum = () => {
    const s = sheet();
    const rng = currentRange();
    let targetRow = rng.endRow;
    let targetCol = rng.endCol;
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
    } else {
      targetRow = rng.endRow + 1;
      targetCol = rng.startCol;
      sumRange = formatRangeRef(rng.startRow, rng.startCol, rng.endRow, rng.endCol);
    }

    if (!sumRange) {
      editing = true;
      editText = '=SUM(';
      triggerSync(false);
      formulaInput.focus();
      return;
    }

    commitHistory();
    s.cells[cellKey(targetRow, targetCol)] = { raw: `=SUM(${sumRange})`, value: null, style: { bold: true } };
    active = { row: targetRow, col: targetCol };
    anchor = { ...active };
    triggerSync(true);
  };

  const exportCurrentXlsx = async () => {
    const bytes = await writeXlsxBytes(workbook);
    const name = workbook.title.toLowerCase().endsWith('.xlsx') ? workbook.title : `${workbook.title}.xlsx`;
    const mime = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    if (detectDesktopPlatform() === 'android' && openOrShareFileOnAndroid(bytes, name, mime, 'share')) {
      showToast({ message: t('hop.status.saved') });
      return;
    }
    downloadBlob(bytes, name, mime);
    showToast({ message: t('hop.status.saved') });
  };

  const exportCurrentCsv = () => {
    const csv = exportSheetToDelimited(sheet(), ',');
    const bytes = new TextEncoder().encode(csv);
    const base = workbook.title.replace(/\.(xlsx|csv|tsv)$/i, '') || 'sheet';
    const name = `${base}.csv`;
    const mime = 'text/csv;charset=utf-8';
    if (detectDesktopPlatform() === 'android' && openOrShareFileOnAndroid(bytes, name, mime, 'share')) {
      showToast({ message: t('hop.status.saved') });
      return;
    }
    downloadBlob(bytes, name, mime);
    showToast({ message: t('hop.status.saved') });
  };

  const insertSelectedIntoDoc = () => {
    const s = sheet();
    let rng = currentRange();
    if (rng.startRow === rng.endRow && rng.startCol === rng.endCol) {
      let maxR = rng.startRow;
      let maxC = rng.startCol;
      for (const k of Object.keys(s.cells)) {
        const pos = parseCellKey(k);
        if (!pos) continue;
        if (pos.row > maxR && pos.row <= rng.startRow + 25) maxR = pos.row;
        if (pos.col > maxC && pos.col <= rng.startCol + 12) maxC = pos.col;
      }
      rng = { startRow: rng.startRow, startCol: rng.startCol, endRow: maxR, endCol: maxC };
    }

    const headers: string[] = [];
    for (let c = rng.startCol; c <= rng.endCol; c += 1) {
      const cell = getCell(s, rng.startRow, c);
      headers.push(cell ? formatCellValue(cell.value, cell.style?.numFmt).text : '');
    }
    const rows: string[][] = [];
    for (let r = rng.startRow + 1; r <= rng.endRow; r += 1) {
      const line: string[] = [];
      for (let c = rng.startCol; c <= rng.endCol; c += 1) {
        const cell = getCell(s, r, c);
        line.push(cell ? formatCellValue(cell.value, cell.style?.numFmt).text : '');
      }
      rows.push(line);
    }
    const snapshot = buildSheetRangeSnapshot(workbook, workbook.activeSheetIndex, rng);
    void options.onInsertTableIntoDocument({
      title: s.name,
      headers,
      rows,
      snapshot,
    });
  };

  const ribbon: SheetRibbonController = createSheetRibbon({
    onUndo: () => {
      const prev = history.undo(workbook);
      if (prev) {
        workbook = prev;
        triggerSync(false);
      }
    },
    onRedo: () => {
      const next = history.redo(workbook);
      if (next) {
        workbook = next;
        triggerSync(false);
      }
    },
    onCopy: () => {
      const tsv = serializeRangeToTsv(sheet(), currentRange(), (c) =>
        c ? formatCellValue(c.value, c.style?.numFmt).text : '',
      );
      void navigator.clipboard?.writeText?.(tsv).catch(() => undefined);
      showToast({ message: t('hop.sheet.copied') });
    },
    onCut: () => {
      const rng = currentRange();
      const tsv = serializeRangeToTsv(sheet(), rng, (c) =>
        c ? formatCellValue(c.value, c.style?.numFmt).text : '',
      );
      void navigator.clipboard?.writeText?.(tsv).catch(() => undefined);
      commitHistory();
      clearRange(sheet(), rng, 'contents');
      triggerSync(false);
    },
    onPaste: () => {
      void navigator.clipboard?.readText?.().then((txt) => {
        if (!txt) return;
        const rows = parseTsvClipboard(txt);
        commitHistory();
        const s = sheet();
        rows.forEach((cols, dr) => {
          cols.forEach((raw, dc) => {
            const parsed = parseUserInput(raw);
            s.cells[cellKey(active.row + dr, active.col + dc)] = { raw, value: parsed.value };
          });
        });
        triggerSync(false);
      }).catch(() => undefined);
    },
    onToggleStyle: (prop) => {
      const cur = Boolean(getCell(sheet(), active.row, active.col)?.style?.[prop]);
      applyToSelection((s, r, c) => setCellStyle(s, r, c, { [prop]: !cur }));
    },
    onSetStyle: (patch: Partial<CellStyle>) => {
      applyToSelection((s, r, c) => setCellStyle(s, r, c, patch));
    },
    onApplyAllBorders: () => {
      applyToSelection((s, r, c) =>
        setCellStyle(s, r, c, {
          borders: {
            top: { style: 'thin', color: '#334155' },
            right: { style: 'thin', color: '#334155' },
            bottom: { style: 'thin', color: '#334155' },
            left: { style: 'thin', color: '#334155' },
          },
        }),
      );
    },
    onToggleMerge: () => {
      commitHistory();
      const s = sheet();
      const rng = currentRange();
      if (rng.startRow === rng.endRow && rng.startCol === rng.endCol) unmergeRange(s, rng);
      else mergeRange(s, rng);
      triggerSync(false);
    },
    onClear: (mode) => {
      commitHistory();
      clearRange(sheet(), currentRange(), mode);
      triggerSync(false);
    },
    onInsertChart: (type: ChartType) => {
      commitHistory();
      const s = sheet();
      const rng = currentRange();
      const dataRange = rng.startRow === rng.endRow && rng.startCol === rng.endCol
        ? 'A1:D6'
        : formatRangeRef(rng.startRow, rng.startCol, rng.endRow, rng.endCol);
      s.charts.push({
        id: `chart-${Date.now()}`,
        type,
        title: `${s.name} (${dataRange})`,
        dataRange,
        x: 60 + s.charts.length * 24,
        y: 160 + s.charts.length * 24,
        width: 400,
        height: 220,
      });
      triggerSync(false);
    },
    onInsertRow: () => {
      commitHistory();
      insertRows(sheet(), active.row, 1);
      triggerSync(false);
    },
    onDeleteRow: () => {
      commitHistory();
      deleteRows(sheet(), active.row, 1);
      triggerSync(false);
    },
    onInsertCol: () => {
      commitHistory();
      insertCols(sheet(), active.col, 1);
      triggerSync(false);
    },
    onDeleteCol: () => {
      commitHistory();
      deleteCols(sheet(), active.col, 1);
      triggerSync(false);
    },
    onEditNote: () => {
      const existing = getCell(sheet(), active.row, active.col)?.note ?? '';
      const next = window.prompt(t('hop.sheet.notePrompt'), existing);
      if (next === null) return;
      commitHistory();
      const k = cellKey(active.row, active.col);
      const cell = sheet().cells[k] ?? { raw: '', value: null };
      if (next.trim()) cell.note = next.trim();
      else delete cell.note;
      sheet().cells[k] = cell;
      triggerSync(false);
    },
    onAutoSum: handleAutoSum,
    onInsertFunction: (fnName) => {
      editing = true;
      editText = `=${fnName}(`;
      triggerSync(false);
      formulaInput.focus();
    },
    onToggleShowFormulas: () => {
      showFormulas = !showFormulas;
      triggerSync(false);
    },
    onSort: (asc) => {
      commitHistory();
      const rng = currentRange();
      const target = rng.startRow === rng.endRow && rng.startCol === rng.endCol
        ? { startRow: 0, startCol: 0, endRow: 30, endCol: 10 }
        : rng;
      sortRange(sheet(), target, active.col, asc, true);
      triggerSync(false);
    },
    onToggleFilter: () => {
      commitHistory();
      const s = sheet();
      if (s.filter) {
        s.filter = undefined;
      } else {
        const rng = currentRange();
        s.filter = {
          range: rng.startRow === rng.endRow && rng.startCol === rng.endCol
            ? { startRow: 0, startCol: 0, endRow: 25, endCol: 10 }
            : rng,
          columns: {},
        };
      }
      triggerSync(false);
    },
    onApplyConditional: (kind) => {
      commitHistory();
      const s = sheet();
      if (kind === 'clear') {
        s.conditionalRules = [];
      } else {
        s.conditionalRules.push({
          id: `cf-${Date.now()}`,
          kind,
          range: currentRange(),
        });
      }
      triggerSync(false);
    },
    onToggleFind: () => {
      findBar.hidden = !findBar.hidden;
      if (!findBar.hidden) findInput.focus();
    },
    onFreeze: (mode) => {
      commitHistory();
      const s = sheet();
      if (mode === 'none') s.freeze = undefined;
      else if (mode === 'topRow') s.freeze = { row: 1, col: 0 };
      else if (mode === 'firstCol') s.freeze = { row: 0, col: 1 };
      else s.freeze = { row: active.row, col: active.col };
      triggerSync(false);
    },
    onToggleGridlines: () => {
      sheet().showGridlines = !sheet().showGridlines;
      triggerSync(false);
    },
    onToggleCards: () => {
      cardsOpen = !cardsOpen;
      openCardRow = null;
      cardsWrap.hidden = !cardsOpen;
      grid.scrollEl.hidden = cardsOpen;
      triggerSync(false);
    },
    onLoadSample: (id) => {
      workbook = createSampleWorkbook(id, lang());
      history.clear();
      active = { row: 0, col: 0 };
      anchor = { row: 0, col: 0 };
      editing = false;
      triggerSync(true);
    },
    onOpenFile: options.onOpenFilePicker,
    onExportXlsx: () => void exportCurrentXlsx(),
    onExportCsv: exportCurrentCsv,
    onInsertTableIntoDoc: insertSelectedIntoDoc,
    onExitToDocs: options.onExitToDocuments,
  });

  const formulaBar = document.createElement('div');
  formulaBar.className = 'hop-sh-formula-bar';

  const nameBox = document.createElement('input');
  nameBox.id = 'hop-sh-name-box';
  nameBox.type = 'text';
  nameBox.className = 'hop-sh-name-box';
  nameBox.value = 'A1';
  nameBox.setAttribute('aria-label', t('hop.sheet.nameBox'));
  nameBox.addEventListener('keydown', (e) => {
    if (e.key !== 'Enter') return;
    e.preventDefault();
    const parsed = parseRangeRef(nameBox.value.trim());
    if (parsed) {
      active = { row: parsed.startRow, col: parsed.startCol };
      anchor = { row: parsed.endRow, col: parsed.endCol };
      triggerSync(true);
    }
  });

  const fxBtn = document.createElement('button');
  fxBtn.type = 'button';
  fxBtn.className = 'hop-sh-fx-btn';
  fxBtn.textContent = 'fx';
  fxBtn.title = t('hop.sheet.tabFormulas');
  fxBtn.addEventListener('click', () => {
    editing = true;
    if (!editText.startsWith('=')) editText = `=${editText}`;
    triggerSync(false);
    renderFnAutocomplete('=');
    formulaInput.focus();
  });

  const refChips = document.createElement('div');
  refChips.className = 'hop-sh-ref-chips';

  const formulaInput = document.createElement('input');
  formulaInput.id = 'hop-sh-formula-input';
  formulaInput.type = 'text';
  formulaInput.className = 'hop-sh-formula-input';
  formulaInput.placeholder = t('hop.sheet.formulaPlaceholder');

  const fnAc = document.createElement('div');
  fnAc.id = 'hop-sh-fn-ac';
  fnAc.className = 'hop-sh-fn-ac';
  fnAc.hidden = true;

  const keypadBtn = document.createElement('button');
  keypadBtn.id = 'hop-sh-keypad-toggle';
  keypadBtn.type = 'button';
  keypadBtn.className = 'hop-sh-fx-btn';
  keypadBtn.textContent = '🔢';
  keypadBtn.title = t('hop.sheet.keypad');

  const renderFnAutocomplete = (val: string) => {
    const match = /([A-Za-z]+)$/.exec(val.startsWith('=') ? val.slice(1) : '');
    if (!match || !val.startsWith('=')) {
      fnAc.hidden = true;
      return;
    }
    const q = match[1].toUpperCase();
    const hits = FUNCTION_CATALOG.filter((f) => f.name.startsWith(q)).slice(0, 7);
    if (hits.length === 0) {
      fnAc.hidden = true;
      return;
    }
    fnAc.replaceChildren();
    for (const fn of hits) {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'hop-sh-fn-item';
      const sig = document.createElement('strong');
      sig.textContent = fn.signature;
      const desc = document.createElement('span');
      desc.textContent = lang() === 'en' ? fn.descEn : fn.descKo;
      btn.append(sig, desc);
      btn.addEventListener('mousedown', (e) => {
        e.preventDefault();
        editText = `${val.slice(0, val.length - match[1].length)}${fn.name}(`;
        fnAc.hidden = true;
        formulaInput.value = editText;
        grid.syncEditorValue();
        formulaInput.focus();
      });
      fnAc.appendChild(btn);
    }
    fnAc.hidden = false;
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
    renderFnAutocomplete(editText);
  });
  formulaInput.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      fnAc.hidden = true;
      commitActiveEdit(1, 0);
    } else if (e.key === 'Escape') {
      e.preventDefault();
      fnAc.hidden = true;
      editing = false;
      editText = '';
      triggerSync(false);
    }
  });

  formulaBar.append(nameBox, fxBtn, refChips, formulaInput, keypadBtn, fnAc);

  const findBar = document.createElement('div');
  findBar.className = 'hop-sh-find-bar';
  findBar.hidden = true;
  const findInput = document.createElement('input');
  findInput.type = 'text';
  findInput.className = 'hop-sh-find-input';
  findInput.placeholder = t('command.edit.find.label');
  const findNextBtn = document.createElement('button');
  findNextBtn.type = 'button';
  findNextBtn.className = 'hop-sh-pill';
  findNextBtn.textContent = t('hop.sheet.findNext');
  const findCloseBtn = document.createElement('button');
  findCloseBtn.type = 'button';
  findCloseBtn.className = 'hop-sh-pill';
  findCloseBtn.textContent = '×';
  findCloseBtn.addEventListener('click', () => { findBar.hidden = true; });
  const runFind = () => {
    findQuery = findInput.value.trim().toLowerCase();
    if (!findQuery) return;
    const s = sheet();
    const keys = Object.keys(s.cells)
      .map((k) => ({ k, pos: parseCellKey(k) }))
      .filter((item): item is { k: string; pos: { row: number; col: number } } => item.pos !== null)
      .sort((a, b) => a.pos.row - b.pos.row || a.pos.col - b.pos.col);
    const hit = keys.find(({ k, pos }) => {
      if (pos.row === active.row && pos.col === active.col) return false;
      const c = s.cells[k];
      return (
        c.raw.toLowerCase().includes(findQuery) ||
        formatCellValue(c.value, c.style?.numFmt).text.toLowerCase().includes(findQuery)
      );
    });
    if (hit) {
      active = hit.pos;
      anchor = { ...hit.pos };
      triggerSync(true);
    } else {
      showToast({ message: t('hop.sheet.notFound') });
    }
  };
  findNextBtn.addEventListener('click', runFind);
  findInput.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') runFind();
    if (e.key === 'Escape') findBar.hidden = true;
  });
  findBar.append(findInput, findNextBtn, findCloseBtn);

  const stage = document.createElement('div');
  stage.className = 'hop-sh-stage';

  const grid = new SheetGrid({
    idPrefix: 'hop-sh',
    getSheet: sheet,
    getSheetName: () => sheet().name,
    getShowFormulas: () => showFormulas,
    getZoom: () => zoom,
    getActiveCell: () => active,
    getSelection: currentRange,
    isEditing: () => editing,
    getEditText: () => editText,
    onSelect: (nextActive, nextAnchor) => {
      active = nextActive;
      anchor = nextAnchor;
      triggerSync(false);
    },
    onStartEdit: (row, col, initialText) => {
      active = { row, col };
      anchor = { row, col };
      editing = true;
      editText = initialText !== undefined ? initialText : getCell(sheet(), row, col)?.raw ?? '';
      triggerSync(false);
      grid.focusEditor();
    },
    onEditInput: (text) => {
      editText = text;
      formulaInput.value = text;
      syncFormulaChips(text);
    },
    onCommitEdit: commitActiveEdit,
    onCancelEdit: () => {
      editing = false;
      editText = '';
      triggerSync(false);
    },
    onAutoFill: (source, target) => {
      commitHistory();
      autoFillRange(sheet(), source, target);
      anchor = { row: target.endRow, col: target.endCol };
      triggerSync(false);
    },
    onResizeCol: (col, w) => {
      sheet().colWidths[col] = w;
      triggerSync(false);
    },
    onResizeRow: (row, h) => {
      sheet().rowHeights[row] = h;
      triggerSync(false);
    },
    onFilterColumnChange: (col, allowed) => {
      const s = sheet();
      if (!s.filter) return;
      if (allowed === null) delete s.filter.columns[col];
      else s.filter.columns[col] = allowed;
      triggerSync(false);
    },
    onKeyCommand: (e) => {
      const mod = e.ctrlKey || e.metaKey;
      if (mod && e.key.toLowerCase() === 'z') {
        const prev = history.undo(workbook);
        if (prev) {
          workbook = prev;
          triggerSync(false);
        }
        return true;
      }
      if (mod && e.key.toLowerCase() === 'y') {
        const next = history.redo(workbook);
        if (next) {
          workbook = next;
          triggerSync(false);
        }
        return true;
      }
      if (mod && e.key.toLowerCase() === 'b') {
        applyToSelection((s, r, c) => setCellStyle(s, r, c, { bold: !getCell(s, r, c)?.style?.bold }));
        return true;
      }
      if (mod && e.key.toLowerCase() === 'i') {
        applyToSelection((s, r, c) => setCellStyle(s, r, c, { italic: !getCell(s, r, c)?.style?.italic }));
        return true;
      }
      if (mod && e.key.toLowerCase() === 'f') {
        findBar.hidden = false;
        findInput.focus();
        return true;
      }
      if (mod && e.key === '`') {
        showFormulas = !showFormulas;
        triggerSync(false);
        return true;
      }
      if (e.key === 'F2') {
        editing = true;
        editText = getCell(sheet(), active.row, active.col)?.raw ?? '';
        triggerSync(false);
        grid.focusEditor();
        return true;
      }
      if (e.key === 'Delete' || e.key === 'Backspace') {
        commitHistory();
        clearRange(sheet(), currentRange(), 'contents');
        triggerSync(false);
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

        active = {
          row: Math.max(0, Math.min(GRID_MAX_ROWS - 1, active.row + dr)),
          col: Math.max(0, Math.min(GRID_MAX_COLS - 1, active.col + dc)),
        };
        if (!e.shiftKey || e.key === 'Enter' || e.key === 'Tab') anchor = { ...active };
        triggerSync(true);
        return true;
      }
      return false;
    },
    onMutateChart: (chartId, mutate) => {
      commitHistory();
      sheet().charts = sheet().charts.map((c) => (c.id === chartId ? mutate(c) : c));
      triggerSync(false);
    },
    onDeleteChart: (chartId) => {
      commitHistory();
      sheet().charts = sheet().charts.filter((c) => c.id !== chartId);
      triggerSync(false);
    },
  });

  const cardsWrap = document.createElement('div');
  cardsWrap.id = 'hop-sh-cards';
  cardsWrap.className = 'hop-sh-cards';
  cardsWrap.hidden = true;

  stage.append(grid.scrollEl, cardsWrap);

  const keypad: KeypadController = createSheetKeypad(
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
        commitActiveEdit(1, 0);
        return;
      }
      if (action.type === 'tab') {
        commitActiveEdit(0, 1);
        return;
      }
      if (!editing) {
        editing = true;
        editText = getCell(sheet(), active.row, active.col)?.raw ?? '';
      }
      if (action.type === 'backspace') {
        editText = editText.slice(0, -1);
      } else if (action.type === 'text') {
        editText += action.value;
      }
      formulaInput.value = editText;
      triggerSync(false);
    },
    { id: 'hop-sh-keypad' },
  );

  keypadBtn.addEventListener('click', () => {
    const shown = keypad.toggle();
    keypadBtn.classList.toggle('is-active', shown);
  });

  const sheetBar = document.createElement('div');
  sheetBar.className = 'hop-sh-sheet-bar';
  const sheetTabsRow = document.createElement('div');
  sheetTabsRow.className = 'hop-sh-sheet-tabs';
  const addSheetBtn = document.createElement('button');
  addSheetBtn.type = 'button';
  addSheetBtn.className = 'hop-sh-sheet-add';
  addSheetBtn.textContent = '+';
  addSheetBtn.title = t('hop.sheet.addSheet');
  addSheetBtn.addEventListener('click', () => {
    commitHistory();
    addSheet(workbook);
    active = { row: 0, col: 0 };
    anchor = { row: 0, col: 0 };
    triggerSync(true);
  });
  sheetBar.append(sheetTabsRow, addSheetBtn);

  const statusBar = document.createElement('div');
  statusBar.className = 'hop-sh-status';
  const stateSpan = document.createElement('span');
  stateSpan.className = 'hop-sh-status-state';
  const aggSpan = document.createElement('span');
  aggSpan.id = 'hop-sh-status-agg';
  aggSpan.className = 'hop-sh-status-agg';
  const zoomWrap = document.createElement('div');
  zoomWrap.className = 'hop-sh-status-right';
  const cardsQuickBtn = document.createElement('button');
  cardsQuickBtn.type = 'button';
  cardsQuickBtn.className = 'hop-sh-status-btn';
  cardsQuickBtn.textContent = `🪪 ${t('hop.sheet.cardsView')}`;
  cardsQuickBtn.addEventListener('click', () => {
    cardsOpen = !cardsOpen;
    openCardRow = null;
    cardsWrap.hidden = !cardsOpen;
    grid.scrollEl.hidden = cardsOpen;
    triggerSync(false);
  });
  const zoomSlider = document.createElement('input');
  zoomSlider.type = 'range';
  zoomSlider.min = '0.7';
  zoomSlider.max = '1.5';
  zoomSlider.step = '0.1';
  zoomSlider.value = '1';
  const zoomLbl = document.createElement('span');
  zoomLbl.textContent = '100%';
  zoomSlider.addEventListener('input', () => {
    zoom = Number(zoomSlider.value) || 1;
    zoomLbl.textContent = `${Math.round(zoom * 100)}%`;
    grid.render();
  });
  zoomWrap.append(cardsQuickBtn, zoomSlider, zoomLbl);
  statusBar.append(stateSpan, aggSpan, zoomWrap);

  const syncFormulaChips = (text: string) => {
    refChips.replaceChildren();
    if (!text.startsWith('=')) return;
    for (const span of extractFormulaRefs(text).slice(0, 5)) {
      const chip = document.createElement('span');
      chip.className = 'hop-sh-ref-chip';
      chip.style.borderColor = span.color;
      chip.style.color = span.color;
      chip.textContent = span.sheet ? `${span.sheet}!${span.range}` : span.range;
      refChips.appendChild(chip);
    }
  };

  const syncFormulaBar = () => {
    const rng = currentRange();
    nameBox.value =
      rng.startRow === rng.endRow && rng.startCol === rng.endCol
        ? formatCellRef(rng.startRow, rng.startCol)
        : formatRangeRef(rng.startRow, rng.startCol, rng.endRow, rng.endCol);
    const text = editing ? editText : getCell(sheet(), active.row, active.col)?.raw ?? '';
    formulaInput.value = text;
    syncFormulaChips(text);
  };

  const syncSheetTabs = () => {
    sheetTabsRow.replaceChildren();
    workbook.sheets.forEach((s, idx) => {
      const tab = document.createElement('button');
      tab.type = 'button';
      tab.className = `hop-sh-sheet-tab${idx === workbook.activeSheetIndex ? ' is-active' : ''}`;
      tab.dataset.sheetIndex = String(idx);
      tab.textContent = s.name;
      tab.addEventListener('click', () => {
        if (editing) commitActiveEdit(0, 0);
        workbook.activeSheetIndex = idx;
        active = { row: 0, col: 0 };
        anchor = { row: 0, col: 0 };
        triggerSync(true);
      });
      tab.addEventListener('dblclick', () => {
        const renamed = window.prompt(t('hop.sheet.renameSheet'), s.name);
        if (renamed && renamed.trim()) {
          commitHistory();
          s.name = renamed.trim().slice(0, 31);
          triggerSync(false);
        }
      });
      sheetTabsRow.appendChild(tab);
    });
  };

  const syncStatusBar = () => {
    stateSpan.textContent = editing ? t('hop.sheet.editing') : `${workbook.title} · ${sheet().name}`;
    const stats = summarizeSelection(sheet(), currentRange());
    if (stats.numCount > 0) {
      aggSpan.textContent = `${t('hop.sheet.sum')}: ${stats.sum.toLocaleString()} · ${t('hop.sheet.avg')}: ${Number(stats.avg.toFixed(2)).toLocaleString()} · ${t('hop.sheet.count')}: ${stats.count}`;
    } else if (stats.count > 0) {
      aggSpan.textContent = `${t('hop.sheet.count')}: ${stats.count}`;
    } else {
      aggSpan.textContent = '';
    }
  };

  root.append(ribbon.element, formulaBar, findBar, stage, keypad.element, sheetBar, statusBar);
  studioRoot?.appendChild(root);

  const show = () => {
    visible = true;
    root.hidden = false;
    if (studioRoot) studioRoot.dataset.appMode = 'spreadsheet';
    if (detectDesktopPlatform() === 'android' || (typeof window !== 'undefined' && window.innerWidth <= 820)) {
      keypad.toggle(true);
      keypadBtn.classList.add('is-active');
    }
    triggerSync(false);
    grid.scrollEl.focus({ preventScroll: true });
  };

  const hide = () => {
    visible = false;
    root.hidden = true;
    if (studioRoot && studioRoot.dataset.appMode === 'spreadsheet') {
      studioRoot.dataset.appMode = 'document';
    }
  };

  return {
    element: root,
    isVisible: () => visible,
    show,
    hide,
    openBlank() {
      workbook = createSampleWorkbook('blank', lang());
      history.clear();
      active = { row: 0, col: 0 };
      anchor = { row: 0, col: 0 };
      editing = false;
      show();
    },
    openSample(id) {
      workbook = createSampleWorkbook(id, lang());
      history.clear();
      active = { row: 0, col: 0 };
      anchor = { row: 0, col: 0 };
      editing = false;
      show();
    },
    async openFileBytes(bytes, fileName) {
      const lower = fileName.toLowerCase();
      if (lower.endsWith('.csv') || lower.endsWith('.tsv')) {
        const text = new TextDecoder('utf-8').decode(bytes);
        workbook = parseDelimitedToWorkbook(text, fileName);
      } else {
        workbook = await readXlsxBytes(bytes, fileName);
      }
      history.clear();
      active = { row: 0, col: 0 };
      anchor = { row: 0, col: 0 };
      editing = false;
      show();
      options.onStatusMessage?.(t('hop.sheet.openedFile', { name: fileName }));
    },
    getWorkbook: () => workbook,
    exportXlsxBytes: () => writeXlsxBytes(workbook),
    destroy() {
      grid.destroy();
      keypad.destroy();
      ribbon.destroy();
      root.remove();
    },
  };
}
