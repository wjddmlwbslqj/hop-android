import type { ChartType, CellStyle } from '../engine/workbook-model';
import type { SampleWorkbookId } from '../engine/sample-workbooks';
import { t } from '../../hop-i18n';

export type GridRibbonTabId = 'home' | 'insert' | 'formulas' | 'data' | 'view';

export interface SheetRibbonCallbacks {
  onUndo(): void;
  onRedo(): void;
  onCopy(): void;
  onCut(): void;
  onPaste(): void;
  onToggleStyle(prop: 'bold' | 'italic' | 'underline' | 'strikethrough' | 'wrap'): void;
  onSetStyle(patch: Partial<CellStyle>): void;
  onApplyAllBorders(): void;
  onToggleMerge(): void;
  onClear(mode: 'all' | 'contents' | 'formats'): void;
  onInsertChart(type: ChartType): void;
  onInsertRow(): void;
  onDeleteRow(): void;
  onInsertCol(): void;
  onDeleteCol(): void;
  onEditNote(): void;
  onAutoSum(): void;
  onInsertFunction(fnName: string): void;
  onToggleShowFormulas(): void;
  onSort(asc: boolean): void;
  onToggleFilter(): void;
  onApplyConditional(kind: 'colorScale' | 'dataBar' | 'clear'): void;
  onToggleFind(): void;
  onFreeze(mode: 'topRow' | 'firstCol' | 'selection' | 'none'): void;
  onToggleGridlines(): void;
  onToggleCards(): void;
  onLoadSample(id: SampleWorkbookId): void;
  onOpenFile(): void;
  onExportXlsx(): void;
  onExportCsv(): void;
  onInsertTableIntoDoc(): void;
  onExitToDocs(): void;
}

export interface SheetRibbonController {
  element: HTMLElement;
  syncSelectionStyle(style?: CellStyle, state?: { canUndo?: boolean; canRedo?: boolean; showFormulas?: boolean }): void;
  destroy(): void;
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

  const quickRow = document.createElement('div');
  quickRow.className = 'hop-sh-quick';

  const mkPill = (label: string, onClick: () => void, primary = false, actionId?: string) => {
    const b = document.createElement('button');
    b.type = 'button';
    b.className = `hop-sh-pill${primary ? ' is-primary' : ''}`;
    if (actionId) b.dataset.shAction = actionId;
    b.textContent = label;
    b.addEventListener('click', onClick);
    return b;
  };

  quickRow.append(
    mkPill(`💾 ${t('hop.sheet.exportXlsx')}`, cb.onExportXlsx, true, 'export-xlsx'),
    mkPill('CSV', cb.onExportCsv, false, 'export-csv'),
    mkPill(`📄 ${t('hop.sheet.insertToDoc')}`, cb.onInsertTableIntoDoc, false, 'insert-to-doc'),
    mkPill(`← ${t('hop.sheet.backToDocs')}`, cb.onExitToDocs, false, 'back-to-docs'),
  );
  tabStrip.append(tabsRow, quickRow);

  const body = document.createElement('div');
  body.className = 'hop-sh-ribbon-body';

  const tabButtons = new Map<GridRibbonTabId, HTMLButtonElement>();
  const panels = new Map<GridRibbonTabId, HTMLDivElement>();
  let activeTab: GridRibbonTabId = 'home';

  const setActiveTab = (tab: GridRibbonTabId) => {
    activeTab = tab;
    for (const [id, btn] of tabButtons) btn.classList.toggle('is-active', id === tab);
    for (const [id, panel] of panels) {
      panel.hidden = id !== tab;
      panel.classList.toggle('is-active', id === tab);
    }
  };

  const tabDefs: Array<[GridRibbonTabId, string]> = [
    ['home', t('hop.wordRibbon.tabHome')],
    ['insert', t('hop.wordRibbon.tabInsert')],
    ['formulas', t('hop.sheet.tabFormulas')],
    ['data', t('hop.sheet.tabData')],
    ['view', t('hop.wordRibbon.tabView')],
  ];
  for (const [id, label] of tabDefs) {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'hop-sh-tab';
    btn.dataset.shTab = id;
    btn.textContent = label;
    btn.addEventListener('click', () => setActiveTab(id));
    tabButtons.set(id, btn);
    tabsRow.appendChild(btn);
  }

  const mkBtn = (label: string, title: string, onClick: () => void, actionId?: string) => {
    const b = document.createElement('button');
    b.type = 'button';
    b.className = 'hop-sh-rbtn';
    if (actionId) b.dataset.shAction = actionId;
    b.textContent = label;
    b.title = title;
    b.addEventListener('mousedown', (e) => e.preventDefault());
    b.addEventListener('click', onClick);
    return b;
  };
  const mkGroup = (items: HTMLElement[]) => {
    const g = document.createElement('div');
    g.className = 'hop-sh-rgroup';
    g.append(...items);
    return g;
  };

  const boldBtn = mkBtn('B', t('command.format.bold.label'), () => cb.onToggleStyle('bold'), 'bold');
  const italicBtn = mkBtn('I', t('command.format.italic.label'), () => cb.onToggleStyle('italic'), 'italic');
  const underlineBtn = mkBtn('U', t('command.format.underline.label'), () => cb.onToggleStyle('underline'), 'underline');
  const wrapBtn = mkBtn('↩', t('hop.sheet.wrapText'), () => cb.onToggleStyle('wrap'), 'wrap');

  const colorPick = document.createElement('input');
  colorPick.type = 'color';
  colorPick.className = 'hop-sh-color';
  colorPick.value = '#111827';
  colorPick.title = t('hop.sheet.textColor');
  colorPick.addEventListener('change', () => cb.onSetStyle({ color: colorPick.value }));

  const bgPick = document.createElement('input');
  bgPick.type = 'color';
  bgPick.className = 'hop-sh-color';
  bgPick.value = '#fef08a';
  bgPick.title = t('hop.sheet.fillColor');
  bgPick.addEventListener('change', () => cb.onSetStyle({ bg: bgPick.value }));

  const homePanel = document.createElement('div');
  homePanel.className = 'hop-sh-rpanel';
  homePanel.dataset.shPanel = 'home';
  homePanel.append(
    mkGroup([
      mkBtn('↶', t('command.edit.undo.label'), cb.onUndo, 'undo'),
      mkBtn('↷', t('command.edit.redo.label'), cb.onRedo, 'redo'),
      mkBtn('⧉', t('command.edit.copy.label'), cb.onCopy, 'copy'),
      mkBtn('✂', t('command.edit.cut.label'), cb.onCut, 'cut'),
      mkBtn('📋', t('command.edit.paste.label'), cb.onPaste, 'paste'),
    ]),
    mkGroup([boldBtn, italicBtn, underlineBtn, colorPick, bgPick, mkBtn('⊞', t('hop.sheet.borders'), cb.onApplyAllBorders, 'borders')]),
    mkGroup([
      mkBtn('⫷', t('command.format.alignLeft.label'), () => cb.onSetStyle({ hAlign: 'left' })),
      mkBtn('☰', t('command.format.alignCenter.label'), () => cb.onSetStyle({ hAlign: 'center' })),
      mkBtn('⫸', t('command.format.alignRight.label'), () => cb.onSetStyle({ hAlign: 'right' })),
      wrapBtn,
      mkBtn(t('hop.sheet.merge'), t('hop.sheet.merge'), cb.onToggleMerge, 'merge'),
    ]),
    mkGroup([
      mkBtn('₩', t('hop.sheet.fmtCurrency'), () => cb.onSetStyle({ numFmt: '₩#,##0' })),
      mkBtn('%', t('hop.sheet.fmtPercent'), () => cb.onSetStyle({ numFmt: '0.0%' })),
      mkBtn(',0', t('hop.sheet.fmtComma'), () => cb.onSetStyle({ numFmt: '#,##0' })),
      mkBtn('.00', t('hop.sheet.fmtDecimal'), () => cb.onSetStyle({ numFmt: '#,##0.00' })),
      mkBtn('📅', t('hop.sheet.fmtDate'), () => cb.onSetStyle({ numFmt: 'yyyy-mm-dd' })),
      mkBtn('⌫', t('hop.format.clearFormatting'), () => cb.onClear('all')),
    ]),
  );

  const insertPanel = document.createElement('div');
  insertPanel.className = 'hop-sh-rpanel';
  insertPanel.dataset.shPanel = 'insert';
  insertPanel.append(
    mkGroup([
      mkBtn(`📊 ${t('hop.sheet.chartColumn')}`, t('hop.sheet.chartColumn'), () => cb.onInsertChart('column'), 'chart-column'),
      mkBtn(`📶 ${t('hop.sheet.chartBar')}`, t('hop.sheet.chartBar'), () => cb.onInsertChart('bar')),
      mkBtn(`📈 ${t('hop.sheet.chartLine')}`, t('hop.sheet.chartLine'), () => cb.onInsertChart('line')),
      mkBtn(`🥧 ${t('hop.sheet.chartPie')}`, t('hop.sheet.chartPie'), () => cb.onInsertChart('pie')),
    ]),
    mkGroup([
      mkBtn(`+${t('hop.sheet.row')}`, t('hop.sheet.insertRow'), cb.onInsertRow),
      mkBtn(`−${t('hop.sheet.row')}`, t('hop.sheet.deleteRow'), cb.onDeleteRow),
      mkBtn(`+${t('hop.sheet.col')}`, t('hop.sheet.insertCol'), cb.onInsertCol),
      mkBtn(`−${t('hop.sheet.col')}`, t('hop.sheet.deleteCol'), cb.onDeleteCol),
      mkBtn(`💬 ${t('hop.sheet.note')}`, t('hop.sheet.note'), cb.onEditNote),
    ]),
  );

  const showFormulasBtn = mkBtn(`f(x) ${t('hop.sheet.showFormulas')}`, t('hop.sheet.showFormulas'), cb.onToggleShowFormulas, 'show-formulas');
  const formulasPanel = document.createElement('div');
  formulasPanel.className = 'hop-sh-rpanel';
  formulasPanel.dataset.shPanel = 'formulas';
  formulasPanel.append(
    mkGroup([
      mkBtn('Σ AutoSum', 'SUM', cb.onAutoSum, 'autosum'),
      mkBtn('AVERAGE', 'AVERAGE', () => cb.onInsertFunction('AVERAGE')),
      mkBtn('COUNT', 'COUNT', () => cb.onInsertFunction('COUNT')),
      mkBtn('MIN', 'MIN', () => cb.onInsertFunction('MIN')),
      mkBtn('MAX', 'MAX', () => cb.onInsertFunction('MAX')),
      mkBtn('IF', 'IF', () => cb.onInsertFunction('IF')),
      mkBtn('VLOOKUP', 'VLOOKUP', () => cb.onInsertFunction('VLOOKUP')),
      mkBtn('XLOOKUP', 'XLOOKUP', () => cb.onInsertFunction('XLOOKUP')),
    ]),
    mkGroup([showFormulasBtn]),
  );

  const dataPanel = document.createElement('div');
  dataPanel.className = 'hop-sh-rpanel';
  dataPanel.dataset.shPanel = 'data';
  dataPanel.append(
    mkGroup([
      mkBtn('↑ A→Z', t('hop.sheet.sortAsc'), () => cb.onSort(true), 'sort-asc'),
      mkBtn('↓ Z→A', t('hop.sheet.sortDesc'), () => cb.onSort(false), 'sort-desc'),
      mkBtn(`▽ ${t('hop.sheet.filter')}`, t('hop.sheet.filter'), cb.onToggleFilter, 'filter'),
    ]),
    mkGroup([
      mkBtn(t('hop.sheet.condColorScale'), t('hop.sheet.condColorScale'), () => cb.onApplyConditional('colorScale')),
      mkBtn(t('hop.sheet.condDataBar'), t('hop.sheet.condDataBar'), () => cb.onApplyConditional('dataBar')),
      mkBtn(t('hop.sheet.condClear'), t('hop.sheet.condClear'), () => cb.onApplyConditional('clear')),
      mkBtn(`🔍 ${t('command.edit.find.label')}`, t('command.edit.find.label'), cb.onToggleFind, 'find'),
    ]),
  );

  const viewPanel = document.createElement('div');
  viewPanel.className = 'hop-sh-rpanel';
  viewPanel.dataset.shPanel = 'view';
  viewPanel.append(
    mkGroup([
      mkBtn(t('hop.sheet.freezeTop'), t('hop.sheet.freezeTop'), () => cb.onFreeze('topRow')),
      mkBtn(t('hop.sheet.freezeCol'), t('hop.sheet.freezeCol'), () => cb.onFreeze('firstCol')),
      mkBtn(t('hop.sheet.freezeSelection'), t('hop.sheet.freezeSelection'), () => cb.onFreeze('selection')),
      mkBtn(t('hop.sheet.unfreeze'), t('hop.sheet.unfreeze'), () => cb.onFreeze('none')),
    ]),
    mkGroup([
      mkBtn(t('hop.sheet.gridlines'), t('hop.sheet.gridlines'), cb.onToggleGridlines),
      mkBtn(`🪪 ${t('hop.sheet.cardsView')}`, t('hop.sheet.cardsView'), cb.onToggleCards, 'cards-view'),
    ]),
    mkGroup([
      mkBtn(`📂 ${t('command.file.open.label')}`, t('command.file.open.label'), cb.onOpenFile),
      mkBtn(t('hop.sheet.sampleSales'), t('hop.sheet.sampleSales'), () => cb.onLoadSample('sales')),
      mkBtn(t('hop.sheet.sampleBudget'), t('hop.sheet.sampleBudget'), () => cb.onLoadSample('budget')),
      mkBtn(t('hop.sheet.sampleGrades'), t('hop.sheet.sampleGrades'), () => cb.onLoadSample('grades')),
      mkBtn(t('hop.sheet.sampleBlank'), t('hop.sheet.sampleBlank'), () => cb.onLoadSample('blank')),
    ]),
  );

  panels.set('home', homePanel);
  panels.set('insert', insertPanel);
  panels.set('formulas', formulasPanel);
  panels.set('data', dataPanel);
  panels.set('view', viewPanel);
  body.append(homePanel, insertPanel, formulasPanel, dataPanel, viewPanel);
  root.append(tabStrip, body);
  setActiveTab('home');

  return {
    element: root,
    syncSelectionStyle(style, state) {
      boldBtn.classList.toggle('is-active', Boolean(style?.bold));
      italicBtn.classList.toggle('is-active', Boolean(style?.italic));
      underlineBtn.classList.toggle('is-active', Boolean(style?.underline));
      wrapBtn.classList.toggle('is-active', Boolean(style?.wrap));
      if (style?.color) colorPick.value = style.color;
      if (style?.bg) bgPick.value = style.bg;
      if (state?.showFormulas !== undefined) showFormulasBtn.classList.toggle('is-active', state.showFormulas);
      void activeTab;
    },
    destroy() {
      root.remove();
    },
  };
}
