import type { ChartType, CellStyle } from '../engine/workbook-model';
import type { SampleWorkbookId } from '../engine/sample-workbooks';
import { t } from '../../hop-i18n';

export type GridRibbonTabId = 'home' | 'insert' | 'formulas' | 'data' | 'view';

export interface GridcraftRibbonCallbacks {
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

export interface GridcraftRibbonController {
  element: HTMLElement;
  syncSelectionStyle(style?: CellStyle, state?: { canUndo?: boolean; canRedo?: boolean; showFormulas?: boolean }): void;
  destroy(): void;
}

export function createGridcraftRibbon(cb: GridcraftRibbonCallbacks): GridcraftRibbonController {
  const root = document.createElement('div');
  root.id = 'hop-gc-ribbon';
  root.className = 'hop-gc-ribbon';

  const tabStrip = document.createElement('div');
  tabStrip.className = 'hop-gc-tabstrip';
  const tabsRow = document.createElement('div');
  tabsRow.className = 'hop-gc-tabs';
  tabsRow.setAttribute('role', 'tablist');

  const quickRow = document.createElement('div');
  quickRow.className = 'hop-gc-quick';

  const mkPill = (label: string, onClick: () => void, primary = false, actionId?: string) => {
    const b = document.createElement('button');
    b.type = 'button';
    b.className = `hop-gc-pill${primary ? ' is-primary' : ''}`;
    if (actionId) b.dataset.gcAction = actionId;
    b.textContent = label;
    b.addEventListener('click', onClick);
    return b;
  };

  quickRow.append(
    mkPill(`💾 ${t('hop.gridcraft.exportXlsx')}`, cb.onExportXlsx, true, 'export-xlsx'),
    mkPill('CSV', cb.onExportCsv, false, 'export-csv'),
    mkPill(`📄 ${t('hop.gridcraft.insertToDoc')}`, cb.onInsertTableIntoDoc, false, 'insert-to-doc'),
    mkPill(`← ${t('hop.gridcraft.backToDocs')}`, cb.onExitToDocs, false, 'back-to-docs'),
  );
  tabStrip.append(tabsRow, quickRow);

  const body = document.createElement('div');
  body.className = 'hop-gc-ribbon-body';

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
    ['formulas', t('hop.gridcraft.tabFormulas')],
    ['data', t('hop.gridcraft.tabData')],
    ['view', t('hop.wordRibbon.tabView')],
  ];
  for (const [id, label] of tabDefs) {
    const btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'hop-gc-tab';
    btn.dataset.gcTab = id;
    btn.textContent = label;
    btn.addEventListener('click', () => setActiveTab(id));
    tabButtons.set(id, btn);
    tabsRow.appendChild(btn);
  }

  const mkBtn = (label: string, title: string, onClick: () => void, actionId?: string) => {
    const b = document.createElement('button');
    b.type = 'button';
    b.className = 'hop-gc-rbtn';
    if (actionId) b.dataset.gcAction = actionId;
    b.textContent = label;
    b.title = title;
    b.addEventListener('mousedown', (e) => e.preventDefault());
    b.addEventListener('click', onClick);
    return b;
  };
  const mkGroup = (items: HTMLElement[]) => {
    const g = document.createElement('div');
    g.className = 'hop-gc-rgroup';
    g.append(...items);
    return g;
  };

  const boldBtn = mkBtn('B', t('command.format.bold.label'), () => cb.onToggleStyle('bold'), 'bold');
  const italicBtn = mkBtn('I', t('command.format.italic.label'), () => cb.onToggleStyle('italic'), 'italic');
  const underlineBtn = mkBtn('U', t('command.format.underline.label'), () => cb.onToggleStyle('underline'), 'underline');
  const wrapBtn = mkBtn('↩', t('hop.gridcraft.wrapText'), () => cb.onToggleStyle('wrap'), 'wrap');

  const colorPick = document.createElement('input');
  colorPick.type = 'color';
  colorPick.className = 'hop-gc-color';
  colorPick.value = '#111827';
  colorPick.title = t('hop.gridcraft.textColor');
  colorPick.addEventListener('change', () => cb.onSetStyle({ color: colorPick.value }));

  const bgPick = document.createElement('input');
  bgPick.type = 'color';
  bgPick.className = 'hop-gc-color';
  bgPick.value = '#fef08a';
  bgPick.title = t('hop.gridcraft.fillColor');
  bgPick.addEventListener('change', () => cb.onSetStyle({ bg: bgPick.value }));

  const homePanel = document.createElement('div');
  homePanel.className = 'hop-gc-rpanel';
  homePanel.dataset.gcPanel = 'home';
  homePanel.append(
    mkGroup([
      mkBtn('↶', t('command.edit.undo.label'), cb.onUndo, 'undo'),
      mkBtn('↷', t('command.edit.redo.label'), cb.onRedo, 'redo'),
      mkBtn('⧉', t('command.edit.copy.label'), cb.onCopy, 'copy'),
      mkBtn('✂', t('command.edit.cut.label'), cb.onCut, 'cut'),
      mkBtn('📋', t('command.edit.paste.label'), cb.onPaste, 'paste'),
    ]),
    mkGroup([boldBtn, italicBtn, underlineBtn, colorPick, bgPick, mkBtn('⊞', t('hop.gridcraft.borders'), cb.onApplyAllBorders, 'borders')]),
    mkGroup([
      mkBtn('⫷', t('command.format.alignLeft.label'), () => cb.onSetStyle({ hAlign: 'left' })),
      mkBtn('☰', t('command.format.alignCenter.label'), () => cb.onSetStyle({ hAlign: 'center' })),
      mkBtn('⫸', t('command.format.alignRight.label'), () => cb.onSetStyle({ hAlign: 'right' })),
      wrapBtn,
      mkBtn(t('hop.gridcraft.merge'), t('hop.gridcraft.merge'), cb.onToggleMerge, 'merge'),
    ]),
    mkGroup([
      mkBtn('₩', t('hop.gridcraft.fmtCurrency'), () => cb.onSetStyle({ numFmt: '₩#,##0' })),
      mkBtn('%', t('hop.gridcraft.fmtPercent'), () => cb.onSetStyle({ numFmt: '0.0%' })),
      mkBtn(',0', t('hop.gridcraft.fmtComma'), () => cb.onSetStyle({ numFmt: '#,##0' })),
      mkBtn('.00', t('hop.gridcraft.fmtDecimal'), () => cb.onSetStyle({ numFmt: '#,##0.00' })),
      mkBtn('📅', t('hop.gridcraft.fmtDate'), () => cb.onSetStyle({ numFmt: 'yyyy-mm-dd' })),
      mkBtn('⌫', t('hop.format.clearFormatting'), () => cb.onClear('all')),
    ]),
  );

  const insertPanel = document.createElement('div');
  insertPanel.className = 'hop-gc-rpanel';
  insertPanel.dataset.gcPanel = 'insert';
  insertPanel.append(
    mkGroup([
      mkBtn(`📊 ${t('hop.gridcraft.chartColumn')}`, t('hop.gridcraft.chartColumn'), () => cb.onInsertChart('column'), 'chart-column'),
      mkBtn(`📶 ${t('hop.gridcraft.chartBar')}`, t('hop.gridcraft.chartBar'), () => cb.onInsertChart('bar')),
      mkBtn(`📈 ${t('hop.gridcraft.chartLine')}`, t('hop.gridcraft.chartLine'), () => cb.onInsertChart('line')),
      mkBtn(`🥧 ${t('hop.gridcraft.chartPie')}`, t('hop.gridcraft.chartPie'), () => cb.onInsertChart('pie')),
    ]),
    mkGroup([
      mkBtn(`+${t('hop.gridcraft.row')}`, t('hop.gridcraft.insertRow'), cb.onInsertRow),
      mkBtn(`−${t('hop.gridcraft.row')}`, t('hop.gridcraft.deleteRow'), cb.onDeleteRow),
      mkBtn(`+${t('hop.gridcraft.col')}`, t('hop.gridcraft.insertCol'), cb.onInsertCol),
      mkBtn(`−${t('hop.gridcraft.col')}`, t('hop.gridcraft.deleteCol'), cb.onDeleteCol),
      mkBtn(`💬 ${t('hop.gridcraft.note')}`, t('hop.gridcraft.note'), cb.onEditNote),
    ]),
  );

  const showFormulasBtn = mkBtn(`f(x) ${t('hop.gridcraft.showFormulas')}`, t('hop.gridcraft.showFormulas'), cb.onToggleShowFormulas, 'show-formulas');
  const formulasPanel = document.createElement('div');
  formulasPanel.className = 'hop-gc-rpanel';
  formulasPanel.dataset.gcPanel = 'formulas';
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
  dataPanel.className = 'hop-gc-rpanel';
  dataPanel.dataset.gcPanel = 'data';
  dataPanel.append(
    mkGroup([
      mkBtn('↑ A→Z', t('hop.gridcraft.sortAsc'), () => cb.onSort(true), 'sort-asc'),
      mkBtn('↓ Z→A', t('hop.gridcraft.sortDesc'), () => cb.onSort(false), 'sort-desc'),
      mkBtn(`▽ ${t('hop.gridcraft.filter')}`, t('hop.gridcraft.filter'), cb.onToggleFilter, 'filter'),
    ]),
    mkGroup([
      mkBtn(t('hop.gridcraft.condColorScale'), t('hop.gridcraft.condColorScale'), () => cb.onApplyConditional('colorScale')),
      mkBtn(t('hop.gridcraft.condDataBar'), t('hop.gridcraft.condDataBar'), () => cb.onApplyConditional('dataBar')),
      mkBtn(t('hop.gridcraft.condClear'), t('hop.gridcraft.condClear'), () => cb.onApplyConditional('clear')),
      mkBtn(`🔍 ${t('command.edit.find.label')}`, t('command.edit.find.label'), cb.onToggleFind, 'find'),
    ]),
  );

  const viewPanel = document.createElement('div');
  viewPanel.className = 'hop-gc-rpanel';
  viewPanel.dataset.gcPanel = 'view';
  viewPanel.append(
    mkGroup([
      mkBtn(t('hop.gridcraft.freezeTop'), t('hop.gridcraft.freezeTop'), () => cb.onFreeze('topRow')),
      mkBtn(t('hop.gridcraft.freezeCol'), t('hop.gridcraft.freezeCol'), () => cb.onFreeze('firstCol')),
      mkBtn(t('hop.gridcraft.freezeSelection'), t('hop.gridcraft.freezeSelection'), () => cb.onFreeze('selection')),
      mkBtn(t('hop.gridcraft.unfreeze'), t('hop.gridcraft.unfreeze'), () => cb.onFreeze('none')),
    ]),
    mkGroup([
      mkBtn(t('hop.gridcraft.gridlines'), t('hop.gridcraft.gridlines'), cb.onToggleGridlines),
      mkBtn(`🪪 ${t('hop.gridcraft.cardsView')}`, t('hop.gridcraft.cardsView'), cb.onToggleCards, 'cards-view'),
    ]),
    mkGroup([
      mkBtn(`📂 ${t('command.file.open.label')}`, t('command.file.open.label'), cb.onOpenFile),
      mkBtn(t('hop.gridcraft.sampleSales'), t('hop.gridcraft.sampleSales'), () => cb.onLoadSample('sales')),
      mkBtn(t('hop.gridcraft.sampleBudget'), t('hop.gridcraft.sampleBudget'), () => cb.onLoadSample('budget')),
      mkBtn(t('hop.gridcraft.sampleGrades'), t('hop.gridcraft.sampleGrades'), () => cb.onLoadSample('grades')),
      mkBtn(t('hop.gridcraft.sampleBlank'), t('hop.gridcraft.sampleBlank'), () => cb.onLoadSample('blank')),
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
