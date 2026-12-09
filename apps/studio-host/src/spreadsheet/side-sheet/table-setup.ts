/** Setup phase of table mode: size picker (hover grid), steppers, header / total row options, start buttons. */
import { t } from '../../hop-i18n';
import { clampDim } from './editor-math';

const PICKER_ROWS = 8;
const PICKER_COLS = 8;

export interface TableSetupValues {
  rows: number;
  cols: number;
  headerRow: boolean;
  totalRow: boolean;
}

export interface TableSetupOptions {
  idPrefix: string;
  values: TableSetupValues;
  limits: { maxRows: number; maxCols: number };
  showTotalRow: boolean;
  showQuickBlank: boolean;
  subtitle: string;
  onChange(): void;
  onStart(): void;
  onQuickBlank(): void;
}

export interface TableSetupHandle {
  readonly element: HTMLElement;
  getValues(): TableSetupValues;
  setValues(values: TableSetupValues): void;
}

function textButton(className: string, text: string, id: string, onClick: () => void): HTMLButtonElement {
  const button = document.createElement('button');
  button.id = id;
  button.type = 'button';
  button.className = className;
  button.textContent = text;
  button.addEventListener('click', onClick);
  return button;
}

function createStepper(id: string, label: string, max: number, get: () => number, set: (value: number) => void, changed: () => void) {
  const wrap = document.createElement('label');
  wrap.className = 'hop-ts-dim-field';
  const caption = document.createElement('span');
  caption.textContent = label;
  const control = document.createElement('div');
  control.className = 'hop-ts-stepper';
  const input = document.createElement('input');
  input.id = id;
  input.type = 'number';
  input.setAttribute('aria-label', label);
  input.min = '1';
  input.max = String(max);
  input.value = String(get());
  const step = (delta: number) => {
    set(clampDim(get() + delta, max));
    changed();
  };
  const dec = document.createElement('button');
  dec.type = 'button';
  dec.textContent = '−';
  dec.setAttribute('aria-label', `${label} −`);
  dec.addEventListener('click', () => step(-1));
  const inc = document.createElement('button');
  inc.type = 'button';
  inc.textContent = '+';
  inc.setAttribute('aria-label', `${label} +`);
  inc.addEventListener('click', () => step(1));
  input.addEventListener('change', () => {
    set(clampDim(Number(input.value), max));
    changed();
  });
  control.append(dec, input, inc);
  wrap.append(caption, control);
  return { wrap, input };
}

function createCheck(id: string, label: string, checked: boolean, onChange: (value: boolean) => void) {
  const wrap = document.createElement('label');
  wrap.className = 'hop-ts-check';
  const box = document.createElement('input');
  box.id = id;
  box.type = 'checkbox';
  box.checked = checked;
  box.addEventListener('change', () => onChange(box.checked));
  const text = document.createElement('span');
  text.textContent = label;
  wrap.append(box, text);
  return { wrap, box };
}

function createPicker(values: TableSetupValues, onPick: (rows: number, cols: number) => void, onHover: (rows: number, cols: number) => void) {
  const grid = document.createElement('div');
  grid.className = 'hop-ts-picker-grid';
  const cells: HTMLButtonElement[][] = [];
  const highlight = (rows: number, cols: number) => {
    for (let i = 0; i < PICKER_ROWS; i += 1) {
      for (let j = 0; j < PICKER_COLS; j += 1) cells[i][j].classList.toggle('is-active', i < rows && j < cols);
    }
    onHover(rows, cols);
  };
  for (let r = 1; r <= PICKER_ROWS; r += 1) {
    const line: HTMLButtonElement[] = [];
    for (let c = 1; c <= PICKER_COLS; c += 1) {
      const cell = document.createElement('button');
      cell.type = 'button';
      cell.className = 'hop-ts-picker-cell';
      cell.dataset.r = String(r);
      cell.dataset.c = String(c);
      cell.setAttribute('aria-label', `${r}x${c}`);
      cell.addEventListener('pointerenter', () => highlight(r, c));
      cell.addEventListener('click', () => onPick(r, c));
      grid.appendChild(cell);
      line.push(cell);
    }
    cells.push(line);
  }
  grid.addEventListener('pointerleave', () => highlight(values.rows, values.cols));
  return { grid, highlight };
}

interface SetupState {
  values: TableSetupValues;
  limits: { maxRows: number; maxCols: number };
  sync(): void;
}

function buildSizeSection(options: TableSetupOptions, st: SetupState, showSize: (rows: number, cols: number) => void) {
  const { idPrefix } = options;
  const picker = createPicker(
    st.values,
    (rows, cols) => {
      st.values.rows = Math.min(rows, st.limits.maxRows);
      st.values.cols = Math.min(cols, st.limits.maxCols);
      st.sync();
    },
    showSize,
  );
  const dims = document.createElement('div');
  dims.className = 'hop-ts-dim-controls';
  const rowsField = createStepper(`${idPrefix}-rows`, t('hop.tableSheet.rows'), st.limits.maxRows, () => st.values.rows, (n) => { st.values.rows = n; }, st.sync);
  const colsField = createStepper(`${idPrefix}-cols`, t('hop.tableSheet.cols'), st.limits.maxCols, () => st.values.cols, (n) => { st.values.cols = n; }, st.sync);
  dims.append(rowsField.wrap, colsField.wrap);
  return { picker, dims, rowsField, colsField };
}

function buildOptionChecks(options: TableSetupOptions, values: TableSetupValues) {
  const { idPrefix } = options;
  const checks = document.createElement('div');
  checks.className = 'hop-ts-options';
  const header = createCheck(`${idPrefix}-header-row`, t('hop.tableSheet.headerRow'), values.headerRow, (v) => { values.headerRow = v; options.onChange(); });
  const total = createCheck(`${idPrefix}-total-row`, t('hop.tableSheet.totalRow'), values.totalRow, (v) => { values.totalRow = v; options.onChange(); });
  checks.append(header.wrap);
  if (options.showTotalRow) checks.append(total.wrap);
  return { checks, header, total };
}

function buildIntro(subtitle: string) {
  const heading = document.createElement('h3');
  heading.className = 'hop-ts-setup-heading';
  heading.textContent = t('hop.tableSheet.setupTitle');
  const sub = document.createElement('p');
  sub.className = 'hop-ts-setup-sub';
  sub.textContent = subtitle;
  const sizeBadge = document.createElement('div');
  sizeBadge.className = 'hop-ts-size-badge';
  const showSize = (rows: number, cols: number) => {
    sizeBadge.textContent = t('hop.tableSheet.sizePreview', { rows: String(rows), cols: String(cols) });
  };
  return { nodes: [heading, sub, sizeBadge], showSize };
}

export function createTableSetup(options: TableSetupOptions): TableSetupHandle {
  const { idPrefix, limits } = options;
  const values: TableSetupValues = { ...options.values };
  const element = document.createElement('div');
  element.className = 'hop-ts-setup';

  const intro = buildIntro(options.subtitle);
  const showSize = intro.showSize;

  const st: SetupState = { values, limits, sync: () => sync() };
  const size = buildSizeSection(options, st, showSize);
  const opts = buildOptionChecks(options, values);
  const footer = document.createElement('div');
  footer.className = 'hop-ts-setup-footer';
  if (options.showQuickBlank) footer.append(textButton('hop-ts-btn', t('hop.tableSheet.insertBlank'), `${idPrefix}-quick-blank-btn`, options.onQuickBlank));
  footer.append(textButton('hop-ts-btn is-primary', `▶ ${t('hop.tableSheet.startEditing')}`, `${idPrefix}-start-btn`, options.onStart));
  element.append(...intro.nodes, size.picker.grid, size.dims, opts.checks, footer);

  function sync(): void {
    size.rowsField.input.value = String(values.rows);
    size.colsField.input.value = String(values.cols);
    opts.header.box.checked = values.headerRow;
    opts.total.box.checked = values.totalRow;
    size.picker.highlight(values.rows, values.cols);
    showSize(values.rows, values.cols);
    options.onChange();
  }
  sync();

  return {
    element,
    getValues: () => ({
      ...values,
      rows: clampDim(Number(size.rowsField.input.value), limits.maxRows),
      cols: clampDim(Number(size.colsField.input.value), limits.maxCols),
    }),
    setValues(next) {
      Object.assign(values, next);
      sync();
    },
  };
}
