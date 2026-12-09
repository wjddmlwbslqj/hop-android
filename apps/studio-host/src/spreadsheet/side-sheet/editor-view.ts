/**
 * The embedded spreadsheet of the side sheet: toolbar, formula bar, grid (or card view), mobile keypad,
 * clipboard. All state lives in `SheetEditorState`; this class only wires DOM to it.
 */
import { t } from '../../hop-i18n';
import { SheetGrid } from '../ui/sheet-grid';
import { createSheetKeypad, type KeypadAction, type KeypadController } from '../ui/sheet-keypad';
import { renderCardsView } from '../ui/sheet-cards';
import { getCell } from '../engine/workbook-model';
import { parsePastedMatrix, selectionToTsv } from './editor-clipboard';
import { buildGridCallbacks, type GridHost } from './editor-grid';
import { createFormulaBar, type FormulaBarHandle, type FormulaBarHost } from './editor-formula-bar';
import type { SheetEditorState } from './editor-state';
import { buildToolbar, type ToolbarFeatures, type ToolbarHandle } from './editor-toolbar';
import { pluralKey } from '../../hop-i18n/plural';

export interface EditorViewOptions {
  idPrefix: string;
  state: SheetEditorState;
  features: ToolbarFeatures;
  colors: { bg: string; fg: string };
  /** First data row of the card view: 1 when row 0 is a header row, else 0. */
  cardsFirstDataRow?: () => number;
  /** After every redraw (selection and data changes alike). */
  onChange?(): void;
  /** Informational message for the user (already translated), e.g. when a paste was cut off by the size limit. */
  onNotice?(text: string): void;
}

function isTypingTarget(target: EventTarget | null): boolean {
  const el = target as HTMLElement | null;
  const tag = el?.tagName?.toUpperCase();
  return tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT' || el?.isContentEditable === true;
}

export class SheetEditorView implements GridHost, FormulaBarHost {
  readonly element: HTMLElement;
  readonly state: SheetEditorState;
  private readonly grid: SheetGrid;
  private readonly keypad: KeypadController;
  private readonly toolbar: ToolbarHandle;
  private readonly formula: FormulaBarHandle;
  private readonly cardsWrap: HTMLElement;
  private cardsOpen = false;
  private openCardRow: number | null = null;
  private keypadBeforeCards = false;
  private destroyed = false;

  constructor(private readonly opts: EditorViewOptions) {
    this.state = opts.state;
    this.element = document.createElement('div');
    this.element.className = 'hop-ts-editor';

    this.toolbar = buildToolbar(opts.idPrefix, this.toolbarActions(), opts.features, opts.colors);
    this.formula = createFormulaBar(opts.idPrefix, this);
    this.grid = new SheetGrid(buildGridCallbacks(opts.idPrefix, this));
    this.keypad = createSheetKeypad((action) => this.onKeypad(action), { id: `${opts.idPrefix}-keypad` });

    this.cardsWrap = document.createElement('div');
    this.cardsWrap.id = `${opts.idPrefix}-cards`;
    this.cardsWrap.className = 'hop-sh-cards';
    this.cardsWrap.hidden = true;

    const stage = document.createElement('div');
    stage.className = 'hop-sh-stage';
    stage.append(this.grid.scrollEl, this.cardsWrap);
    this.element.append(this.toolbar.element, this.formula.element, stage, this.keypad.element);
    this.bindClipboard();
  }

  // ---- GridHost / FormulaBarHost -----------------------------------------------------------

  refresh(scrollIntoView = false): void {
    if (this.destroyed) return;
    this.state.recalc();
    if (this.cardsOpen) this.renderCards();
    else {
      this.grid.render();
      if (scrollIntoView) this.grid.scrollActiveIntoView();
    }
    this.formula.sync();
    this.toolbar.sync(getCell(this.state.sheet, this.state.active.row, this.state.active.col));
    this.opts.onChange?.();
  }

  redrawGrid(): void {
    this.grid.render();
  }

  syncCellEditor(): void {
    this.grid.syncEditorValue();
  }

  focusCellEditor(): void {
    this.grid.focusEditor();
  }

  mirrorEditText(text: string): void {
    this.formula.setText(text);
  }

  undo(): void {
    this.state.cancelEdit();
    if (this.state.undo()) this.refresh();
  }

  redo(): void {
    this.state.cancelEdit();
    if (this.state.redo()) this.refresh();
  }

  // ---- toolbar -----------------------------------------------------------------------------

  private toolbarActions() {
    const { state } = this;
    const mutate = (fn: () => void) => {
      this.flushEdit();
      fn();
      this.refresh();
    };
    return {
      undo: () => this.undo(),
      redo: () => this.redo(),
      toggleBold: () => mutate(() => state.toggleStyle('bold')),
      toggleItalic: () => mutate(() => state.toggleStyle('italic')),
      setBg: (color: string) => mutate(() => state.setStyle({ bg: color })),
      setFg: (color: string) => mutate(() => state.setStyle({ color })),
      setAlign: (align: 'left' | 'center' | 'right') => mutate(() => state.setStyle({ hAlign: align })),
      setNumFmt: (format: string) => mutate(() => state.setStyle({ numFmt: format })),
      autoSum: () => this.autoSum(),
      merge: () => mutate(() => state.toggleMerge()),
      resize: (dRows: number, dCols: number) => mutate(() => void state.resize(dRows, dCols)),
      toggleKeypad: () => {
        if (!this.cardsOpen) this.setKeypad(!this.keypad.isVisible());
      },
      toggleCards: () => this.setCards(!this.cardsOpen),
    };
  }

  private autoSum(): void {
    this.flushEdit();
    if (this.state.autoSum()) {
      this.refresh(true);
      return;
    }
    this.state.beginEdit('=SUM(');
    this.refresh();
    this.formula.input.focus();
  }

  // ---- keypad ------------------------------------------------------------------------------

  private onKeypad(action: KeypadAction): void {
    const { state } = this;
    if (action.type === 'keyboard') {
      this.setKeypad(false);
      this.grid.focusEditor();
      return;
    }
    if (action.type === 'sum') {
      this.autoSum();
      return;
    }
    if (action.type === 'enter' || action.type === 'tab') {
      const dr = action.type === 'enter' ? 1 : 0;
      if (!state.commitEdit(dr, 1 - dr)) state.move(dr, 1 - dr, false);
      this.refresh(true);
      return;
    }
    if (!state.editing) state.beginEdit();
    if (action.type === 'backspace') state.editText = state.editText.slice(0, -1);
    else state.editText += action.value;
    this.formula.setText(state.editText);
    this.refresh();
  }

  isKeypadVisible(): boolean {
    return this.keypad.isVisible();
  }

  /** In card view the keypad stays hidden; the request is remembered and applied when the grid comes back. */
  setKeypad(on: boolean): void {
    if (on && !this.opts.features.keypad) return;
    if (this.cardsOpen) {
      this.keypadBeforeCards = on;
      return;
    }
    this.keypad.toggle(on);
    this.toolbar.setKeypadActive(on);
  }

  // ---- card view ---------------------------------------------------------------------------

  isCardsView(): boolean {
    return this.cardsOpen;
  }

  setCards(open: boolean): void {
    if (open === this.cardsOpen || (open && !this.opts.features.cards)) return;
    this.flushEdit();
    if (open) {
      this.keypadBeforeCards = this.keypad.isVisible();
      this.keypad.toggle(false);
      this.toolbar.setKeypadActive(false);
    }
    this.cardsOpen = open;
    this.openCardRow = null;
    this.grid.scrollEl.hidden = open;
    this.cardsWrap.hidden = !open;
    this.toolbar.setCardsActive(open);
    if (!open && this.keypadBeforeCards) this.setKeypad(true);
    this.refresh();
    if (!open) this.focus();
  }

  private renderCards(): void {
    renderCardsView(
      this.cardsWrap,
      this.state.sheet,
      this.openCardRow,
      (row) => {
        this.openCardRow = row;
        this.refresh();
      },
      {
        bounds: this.state.bounds,
        firstDataRow: this.opts.cardsFirstDataRow?.() ?? 1,
        rerenderOnCommit: false,
        onCommitCell: (row, col, raw) => {
          this.state.commitCell(row, col, raw);
          this.state.recalc();
          this.opts.onChange?.();
        },
        onClose: () => this.setCards(false),
      },
    );
  }

  // ---- clipboard (copy / cut / paste of cells; typing targets keep native behaviour) -------------

  private bindClipboard(): void {
    const copy = (event: ClipboardEvent, cut: boolean) => {
      if (isTypingTarget(event.target) || this.cardsOpen) return;
      const text = selectionToTsv(this.state.sheet, this.state.range());
      event.clipboardData?.setData('text/plain', text);
      event.preventDefault();
      if (!cut) return;
      this.state.clearSelection();
      this.refresh();
    };
    this.element.addEventListener('copy', (event) => copy(event, false));
    this.element.addEventListener('cut', (event) => copy(event, true));
    this.element.addEventListener('paste', (event) => {
      if (isTypingTarget(event.target) || this.cardsOpen) return;
      const matrix = parsePastedMatrix(event.clipboardData?.getData('text/plain') ?? '');
      if (!matrix) return;
      event.preventDefault();
      const written = this.state.pasteMatrix(matrix);
      const total = matrix.reduce((sum, line) => sum + line.length, 0);
      this.refresh(true);
      if (written < total) this.opts.onNotice?.(t(pluralKey('hop.sideSheet.pasteTruncated', total - written), { count: String(total - written) }));
    });
  }

  // ---- misc --------------------------------------------------------------------------------

  /** Commit an in-progress cell edit (before reading the data, switching view or resizing). */
  flushEdit(): void {
    if (this.state.editing) this.state.commitEdit();
  }

  focus(): void {
    if (this.cardsOpen) {
      this.cardsWrap.querySelector<HTMLElement>('button, input')?.focus({ preventScroll: true });
      return;
    }
    this.grid.scrollEl.focus({ preventScroll: true });
  }

  destroy(): void {
    this.destroyed = true;
    this.grid.destroy();
    this.keypad.destroy();
    this.element.remove();
  }
}
