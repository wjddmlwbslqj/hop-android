/** Toolbar of the side sheet's embedded spreadsheet (undo, formats, colors, AutoSum, size, keypad, cards). */
import { t } from '../../hop-i18n';
import type { CellData } from '../engine/workbook-model';

export interface ToolbarFeatures {
  merge: boolean;
  italic: boolean;
  numberFormats: boolean;
  autosum: boolean;
  resize: boolean;
  keypad: boolean;
  cards: boolean;
}

export interface ToolbarActions {
  undo(): void;
  redo(): void;
  toggleBold(): void;
  toggleItalic(): void;
  setBg(color: string): void;
  setFg(color: string): void;
  setAlign(align: 'left' | 'center' | 'right'): void;
  setNumFmt(format: string): void;
  autoSum(): void;
  merge(): void;
  resize(dRows: number, dCols: number): void;
  toggleKeypad(): void;
  toggleCards(): void;
}

export interface ToolbarHandle {
  element: HTMLElement;
  /** Reflect the active cell (bold/italic state, color pickers). */
  sync(cell: CellData | undefined): void;
  setKeypadActive(on: boolean): void;
  setCardsActive(on: boolean): void;
}

function makeButton(label: string, title: string, action: string, onClick: () => void): HTMLButtonElement {
  const button = document.createElement('button');
  button.type = 'button';
  button.className = 'hop-sh-rbtn';
  button.dataset.tsAction = action;
  button.textContent = label;
  button.title = title;
  button.setAttribute('aria-label', title);
  button.addEventListener('mousedown', (event) => event.preventDefault());
  button.addEventListener('click', onClick);
  return button;
}

function makeColor(id: string, title: string, value: string, onChange: (color: string) => void): HTMLInputElement {
  const input = document.createElement('input');
  input.id = id;
  input.type = 'color';
  input.className = 'hop-sh-color';
  input.value = value;
  input.title = title;
  input.setAttribute('aria-label', title);
  input.addEventListener('change', () => onChange(input.value));
  return input;
}

interface ButtonSpec {
  label: string;
  title: string;
  action: string;
  run: () => void;
}

function formatButtons(a: ToolbarActions, features: ToolbarFeatures): ButtonSpec[] {
  const out: ButtonSpec[] = [
    { label: '⫷', title: t('command.format.alignLeft.label'), action: 'align-left', run: () => a.setAlign('left') },
    { label: '☰', title: t('command.format.alignCenter.label'), action: 'align-center', run: () => a.setAlign('center') },
    { label: '⫸', title: t('command.format.alignRight.label'), action: 'align-right', run: () => a.setAlign('right') },
  ];
  if (features.numberFormats) {
    out.push(
      { label: '₩', title: t('hop.sheet.fmtCurrency'), action: 'fmt-currency', run: () => a.setNumFmt('₩#,##0') },
      { label: '%', title: t('hop.sheet.fmtPercent'), action: 'fmt-percent', run: () => a.setNumFmt('0.0%') },
      { label: ',0', title: t('hop.sheet.fmtComma'), action: 'fmt-comma', run: () => a.setNumFmt('#,##0') },
    );
  }
  if (features.autosum) out.push({ label: 'Σ', title: 'SUM', action: 'autosum', run: () => a.autoSum() });
  if (features.merge) out.push({ label: t('hop.sheet.merge'), title: t('hop.sheet.merge'), action: 'merge', run: () => a.merge() });
  return out;
}

function resizeButtons(a: ToolbarActions): ButtonSpec[] {
  return [
    { label: t('hop.tableSheet.addRow'), title: t('hop.tableSheet.addRow'), action: 'add-row', run: () => a.resize(1, 0) },
    { label: t('hop.tableSheet.removeRow'), title: t('hop.tableSheet.removeRow'), action: 'del-row', run: () => a.resize(-1, 0) },
    { label: t('hop.tableSheet.addCol'), title: t('hop.tableSheet.addCol'), action: 'add-col', run: () => a.resize(0, 1) },
    { label: t('hop.tableSheet.removeCol'), title: t('hop.tableSheet.removeCol'), action: 'del-col', run: () => a.resize(0, -1) },
  ];
}

export function buildToolbar(
  idPrefix: string,
  actions: ToolbarActions,
  features: ToolbarFeatures,
  colors: { bg: string; fg: string },
): ToolbarHandle {
  const element = document.createElement('div');
  element.className = 'hop-ts-toolbar';
  element.setAttribute('role', 'toolbar');
  const bold = makeButton('B', t('command.format.bold.label'), 'bold', actions.toggleBold);
  const italic = makeButton('I', t('command.format.italic.label'), 'italic', actions.toggleItalic);
  const bg = makeColor(`${idPrefix}-bg-color`, t('hop.sheet.fillColor'), colors.bg, actions.setBg);
  const fg = makeColor(`${idPrefix}-fg-color`, t('hop.sheet.textColor'), colors.fg, actions.setFg);
  const keypad = makeButton('🔢', t('hop.sheet.keypad'), 'keypad', actions.toggleKeypad);
  keypad.id = `${idPrefix}-keypad-toggle`;
  const cards = makeButton('🪪', t('hop.sheet.cardsView'), 'cards', actions.toggleCards);
  cards.id = `${idPrefix}-cards-toggle`;
  cards.setAttribute('aria-pressed', 'false');

  element.append(
    makeButton('↶', t('command.edit.undo.label'), 'undo', actions.undo),
    makeButton('↷', t('command.edit.redo.label'), 'redo', actions.redo),
    bold,
  );
  if (features.italic) element.append(italic);
  element.append(bg, fg);
  for (const spec of formatButtons(actions, features)) element.append(makeButton(spec.label, spec.title, spec.action, spec.run));
  if (features.resize) for (const spec of resizeButtons(actions)) element.append(makeButton(spec.label, spec.title, spec.action, spec.run));
  if (features.keypad) element.append(keypad);
  if (features.cards) element.append(cards);

  return {
    element,
    sync(cell) {
      bold.classList.toggle('is-active', Boolean(cell?.style?.bold));
      italic.classList.toggle('is-active', Boolean(cell?.style?.italic));
      if (cell?.style?.bg) bg.value = cell.style.bg;
      if (cell?.style?.color) fg.value = cell.style.color;
    },
    setKeypadActive(on) {
      keypad.classList.toggle('is-active', on);
    },
    setCardsActive(on) {
      cards.classList.toggle('is-active', on);
      cards.setAttribute('aria-pressed', String(on));
    },
  };
}
