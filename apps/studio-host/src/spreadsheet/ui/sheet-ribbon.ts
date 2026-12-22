import { t } from '../../hop-i18n';
import { requestTellMe } from '../../host/wordcraft/tell-me-request';
import {
  buildDataPanel,
  buildFormulasPanel,
  buildHomePanel,
  buildInsertPanel,
  buildViewPanel,
} from './sheet-ribbon-panels';
import type {
  GridRibbonTabId,
  RibbonKit,
  SheetRibbonCallbacks,
  SheetRibbonController,
} from './sheet-ribbon-types';

export type {
  GridRibbonTabId,
  SheetRibbonCallbacks,
  SheetRibbonController,
  SheetRibbonSyncState,
} from './sheet-ribbon-types';

const TAB_DEFS: ReadonlyArray<readonly [GridRibbonTabId, () => string]> = [
  ['home', () => t('hop.wordRibbon.tabHome')],
  ['insert', () => t('hop.wordRibbon.tabInsert')],
  ['formulas', () => t('hop.sheet.tabFormulas')],
  ['data', () => t('hop.sheet.tabData')],
  ['view', () => t('hop.wordRibbon.tabView')],
];

const ribbonKit: RibbonKit = {
  mkBtn(label, title, onClick, actionId) {
    const b = document.createElement('button');
    b.type = 'button';
    b.className = 'hop-sh-rbtn';
    if (actionId) b.dataset.shAction = actionId;
    b.textContent = label;
    b.title = title;
    b.addEventListener('mousedown', (e) => e.preventDefault());
    b.addEventListener('click', onClick);
    return b;
  },
  mkGroup(items) {
    const g = document.createElement('div');
    g.className = 'hop-sh-rgroup';
    g.append(...items);
    return g;
  },
};

function mkPill(label: string, onClick: () => void, primary: boolean, actionId: string): HTMLButtonElement {
  const b = document.createElement('button');
  b.type = 'button';
  b.className = `hop-sh-pill${primary ? ' is-primary' : ''}`;
  b.dataset.shAction = actionId;
  b.textContent = label;
  b.addEventListener('click', onClick);
  return b;
}

function csvBomPill(cb: SheetRibbonCallbacks): HTMLButtonElement {
  const pill = mkPill('CSV (BOM)', cb.onExportCsvBom, false, 'export-csv-bom');
  pill.title = t('hop.sheetGridInput.exportCsvBom');
  pill.setAttribute('aria-label', t('hop.sheetGridInput.exportCsvBom'));
  return pill;
}

function labelConvertPill(pill: HTMLButtonElement, target: 'xls' | 'xlsx'): void {
  pill.textContent = t('hop.xlsLegacy.convertPill', { ext: target });
  pill.title = t('hop.xlsLegacy.convertTip', { ext: target });
}

function buildQuickRow(cb: SheetRibbonCallbacks, convertPill: HTMLButtonElement): HTMLDivElement {
  const quickRow = document.createElement('div');
  quickRow.className = 'hop-sh-quick';
  // mousedown must not move the focus off the grid: Esc in the palette returns it to the cell the user was on
  const tellMe = mkPill(`🔍 ${t('hop.wordRibbon.tellMeBtn')}`, () => requestTellMe(), false, 'tell-me');
  tellMe.title = t('hop.tellMeModes.buttonTip');
  tellMe.addEventListener('mousedown', (e) => e.preventDefault());
  quickRow.append(
    mkPill(`💾 ${t('hop.sheet.exportXlsx')}`, cb.onExportXlsx, true, 'export-xlsx'),
    mkPill('CSV', cb.onExportCsv, false, 'export-csv'),
    csvBomPill(cb),
    convertPill,
    mkPill(`📄 ${t('hop.sheet.insertToDoc')}`, cb.onInsertTableIntoDoc, false, 'insert-to-doc'),
    mkPill(`🖨 ${t('hop.sheetPrint.pill')}`, () => cb.onPrint('sheet'), false, 'print-pill'),
    tellMe,
    mkPill(`← ${t('hop.sheet.backToDocs')}`, cb.onExitToDocs, false, 'back-to-docs'),
  );
  return quickRow;
}

export function createSheetRibbon(cb: SheetRibbonCallbacks): SheetRibbonController {
  const root = document.createElement('div');
  root.id = 'hop-sh-ribbon';
  root.className = 'hop-sh-ribbon';

  const tabStrip = document.createElement('div');
  tabStrip.className = 'hop-sh-tabstrip';
  const tabsRow = document.createElement('div');
  tabsRow.className = 'hop-sh-tabs';
  tabsRow.setAttribute('role', 'tablist');
  const convertPill = mkPill('', cb.onConvertFormat, false, 'convert-format');
  labelConvertPill(convertPill, 'xls');
  tabStrip.append(tabsRow, buildQuickRow(cb, convertPill));

  const body = document.createElement('div');
  body.className = 'hop-sh-ribbon-body';

  const home = buildHomePanel(cb, ribbonKit);
  const insert = buildInsertPanel(cb, ribbonKit);
  const formulas = buildFormulasPanel(cb, ribbonKit);
  const view = buildViewPanel(cb, ribbonKit);
  const panels = new Map<GridRibbonTabId, HTMLElement>([
    ['home', home.element],
    ['insert', insert.element],
    ['formulas', formulas.element],
    ['data', buildDataPanel(cb, ribbonKit)],
    ['view', view.element],
  ]);
  const tabButtons = new Map<GridRibbonTabId, HTMLButtonElement>();

  const setActiveTab = (tab: GridRibbonTabId) => {
    for (const [id, btn] of tabButtons) btn.classList.toggle('is-active', id === tab);
    for (const [id, panel] of panels) {
      panel.hidden = id !== tab;
      panel.classList.toggle('is-active', id === tab);
    }
  };

  for (const [id, label] of TAB_DEFS) {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'hop-sh-tab';
    btn.dataset.shTab = id;
    btn.textContent = label();
    btn.addEventListener('click', () => setActiveTab(id));
    tabButtons.set(id, btn);
    tabsRow.appendChild(btn);
  }

  body.append(...panels.values());
  root.append(tabStrip, body);
  setActiveTab('home');

  return {
    element: root,
    syncSelectionStyle(style, state) {
      home.bold.classList.toggle('is-active', Boolean(style?.bold));
      home.italic.classList.toggle('is-active', Boolean(style?.italic));
      home.underline.classList.toggle('is-active', Boolean(style?.underline));
      home.wrap.classList.toggle('is-active', Boolean(style?.wrap));
      if (style?.color) home.textColor.value = style.color;
      if (style?.bg) home.fillColor.value = style.bg;
      if (state?.showFormulas !== undefined) formulas.showFormulas.classList.toggle('is-active', state.showFormulas);
      if (state?.conversionTarget) labelConvertPill(convertPill, state.conversionTarget);
      if (state?.chartKind && insert.kindSelect.value !== state.chartKind) insert.kindSelect.value = state.chartKind;
    },
    syncViewModes(state) {
      view.darkMode.classList.toggle('is-active', state.dark);
      view.darkMode.setAttribute('aria-pressed', String(state.dark));
      view.focusMode.classList.toggle('is-active', state.focus);
      view.focusMode.setAttribute('aria-pressed', String(state.focus));
    },
    destroy() {
      root.remove();
    },
  };
}
