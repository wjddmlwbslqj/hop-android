import { t } from '../../hop-i18n';
import type { ChartType } from '../engine/workbook-model';
import { CHART_TYPE_CYCLE, chartTypeLabel } from './sheet-chart-labels';
import type { RibbonKit, SheetRibbonCallbacks } from './sheet-ribbon-types';
import { buildInsightsGroup } from './sheet-ribbon-tools';

function panel(id: string, ...children: HTMLElement[]): HTMLDivElement {
  const el = document.createElement('div');
  el.className = 'hop-sh-rpanel';
  el.dataset.shPanel = id;
  el.append(...children);
  return el;
}

export interface HomePanel {
  element: HTMLDivElement;
  bold: HTMLButtonElement;
  italic: HTMLButtonElement;
  underline: HTMLButtonElement;
  wrap: HTMLButtonElement;
  textColor: HTMLInputElement;
  fillColor: HTMLInputElement;
}

function colorInput(title: string, value: string, onPick: (color: string) => void): HTMLInputElement {
  const input = document.createElement('input');
  input.type = 'color';
  input.className = 'hop-sh-color';
  input.value = value;
  input.title = title;
  input.addEventListener('change', () => onPick(input.value));
  return input;
}

export function buildHomePanel(cb: SheetRibbonCallbacks, kit: RibbonKit): HomePanel {
  const { mkBtn, mkGroup } = kit;
  const bold = mkBtn('B', t('command.format.bold.label'), () => cb.onToggleStyle('bold'), 'bold');
  const italic = mkBtn('I', t('command.format.italic.label'), () => cb.onToggleStyle('italic'), 'italic');
  const underline = mkBtn('U', t('command.format.underline.label'), () => cb.onToggleStyle('underline'), 'underline');
  const wrap = mkBtn('↩', t('hop.sheet.wrapText'), () => cb.onToggleStyle('wrap'), 'wrap');
  const textColor = colorInput(t('hop.sheet.textColor'), '#111827', (color) => cb.onSetStyle({ color }));
  const fillColor = colorInput(t('hop.sheet.fillColor'), '#fef08a', (bg) => cb.onSetStyle({ bg }));
  const element = panel(
    'home',
    mkGroup([
      mkBtn('↶', t('command.edit.undo.label'), cb.onUndo, 'undo'),
      mkBtn('↷', t('command.edit.redo.label'), cb.onRedo, 'redo'),
      mkBtn('⧉', t('command.edit.copy.label'), cb.onCopy, 'copy'),
      mkBtn('✂', t('command.edit.cut.label'), cb.onCut, 'cut'),
      mkBtn('📋', t('command.edit.paste.label'), cb.onPaste, 'paste'),
    ]),
    mkGroup([bold, italic, underline, textColor, fillColor, mkBtn('⊞', t('hop.sheet.borders'), cb.onApplyAllBorders, 'borders')]),
    mkGroup([
      mkBtn('⫷', t('command.format.alignLeft.label'), () => cb.onSetStyle({ hAlign: 'left' })),
      mkBtn('☰', t('command.format.alignCenter.label'), () => cb.onSetStyle({ hAlign: 'center' })),
      mkBtn('⫸', t('command.format.alignRight.label'), () => cb.onSetStyle({ hAlign: 'right' })),
      wrap,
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
  return { element, bold, italic, underline, wrap, textColor, fillColor };
}

export interface InsertPanel {
  element: HTMLDivElement;
  kindSelect: HTMLSelectElement;
}

function buildKindSelect(cb: SheetRibbonCallbacks): HTMLSelectElement {
  const select = document.createElement('select');
  select.className = 'hop-sh-send-kind';
  select.dataset.shAction = 'send-kind';
  select.title = t('hop.sheetSend.chartKind');
  select.setAttribute('aria-label', t('hop.sheetSend.chartKind'));
  for (const type of CHART_TYPE_CYCLE) {
    const option = document.createElement('option');
    option.value = type;
    option.textContent = chartTypeLabel(type);
    select.appendChild(option);
  }
  select.addEventListener('change', () => cb.onChartKindChange(select.value as ChartType));
  return select;
}

function groupCaption(text: string): HTMLSpanElement {
  const caption = document.createElement('span');
  caption.className = 'hop-sh-rgroup-caption';
  caption.textContent = text;
  return caption;
}

export function buildInsertPanel(cb: SheetRibbonCallbacks, kit: RibbonKit): InsertPanel {
  const { mkBtn, mkGroup } = kit;
  const kindSelect = buildKindSelect(cb);
  const element = panel(
    'insert',
    mkGroup([
      mkBtn(`📊 ${t('hop.sheet.chartColumn')}`, t('hop.sheet.chartColumn'), () => cb.onInsertChart('column'), 'chart-column'),
      mkBtn(`📶 ${t('hop.sheet.chartBar')}`, t('hop.sheet.chartBar'), () => cb.onInsertChart('bar'), 'chart-bar'),
      mkBtn(`📈 ${t('hop.sheet.chartLine')}`, t('hop.sheet.chartLine'), () => cb.onInsertChart('line'), 'chart-line'),
      mkBtn(`📉 ${t('hop.sheetSend.chartArea')}`, t('hop.sheetSend.chartArea'), () => cb.onInsertChart('area'), 'chart-area'),
      mkBtn(`🥧 ${t('hop.sheet.chartPie')}`, t('hop.sheet.chartPie'), () => cb.onInsertChart('pie'), 'chart-pie'),
      mkBtn(`🍩 ${t('hop.sheetSend.chartDoughnut')}`, t('hop.sheetSend.chartDoughnut'), () => cb.onInsertChart('doughnut'), 'chart-doughnut'),
    ]),
    mkGroup([
      mkBtn(`+${t('hop.sheet.row')}`, t('hop.sheet.insertRow'), cb.onInsertRow),
      mkBtn(`−${t('hop.sheet.row')}`, t('hop.sheet.deleteRow'), cb.onDeleteRow),
      mkBtn(`+${t('hop.sheet.col')}`, t('hop.sheet.insertCol'), cb.onInsertCol),
      mkBtn(`−${t('hop.sheet.col')}`, t('hop.sheet.deleteCol'), cb.onDeleteCol),
      mkBtn(`💬 ${t('hop.sheet.note')}`, t('hop.sheet.note'), cb.onEditNote),
    ]),
    mkGroup([
      groupCaption(t('hop.sheetSend.group')),
      mkBtn(`📽 ${t('hop.sheetSend.tableToSlide')}`, t('hop.sheetSend.tableToSlideTip'), cb.onSendTableToSlide, 'send-table-to-slide'),
      mkBtn(`📽 ${t('hop.sheetSend.chartToSlide')}`, t('hop.sheetSend.chartToSlideTip'), cb.onSendChartToSlide, 'send-chart-to-slide'),
      mkBtn(`📄 ${t('hop.sheetSend.chartToDoc')}`, t('hop.sheetSend.chartToDocTip'), cb.onSendChartToDoc, 'send-chart-to-doc'),
      kindSelect,
    ]),
  );
  return { element, kindSelect };
}

export function buildFormulasPanel(cb: SheetRibbonCallbacks, kit: RibbonKit): { element: HTMLDivElement; showFormulas: HTMLButtonElement } {
  const { mkBtn, mkGroup } = kit;
  const showFormulas = mkBtn(`f(x) ${t('hop.sheet.showFormulas')}`, t('hop.sheet.showFormulas'), cb.onToggleShowFormulas, 'show-formulas');
  const fn = (name: string) => mkBtn(name, name, () => cb.onInsertFunction(name));
  const element = panel(
    'formulas',
    mkGroup([
      mkBtn(`Σ ${t('hop.sheetGridInput.autoSum')}`, 'SUM', cb.onAutoSum, 'autosum'),
      fn('AVERAGE'), fn('COUNT'), fn('MIN'), fn('MAX'), fn('IF'), fn('VLOOKUP'), fn('XLOOKUP'),
    ]),
    mkGroup([showFormulas]),
  );
  return { element, showFormulas };
}

export function buildDataPanel(cb: SheetRibbonCallbacks, kit: RibbonKit): HTMLDivElement {
  const { mkBtn, mkGroup } = kit;
  return panel(
    'data',
    mkGroup([
      mkBtn('↑ A→Z', t('hop.sheet.sortAsc'), () => cb.onSort(true), 'sort-asc'),
      mkBtn('↓ Z→A', t('hop.sheet.sortDesc'), () => cb.onSort(false), 'sort-desc'),
      mkBtn(`▽ ${t('hop.sheet.filter')}`, t('hop.sheet.filter'), cb.onToggleFilter, 'filter'),
    ]),
    mkGroup([
      mkBtn(t('hop.sheet.condColorScale'), t('hop.sheet.condColorScale'), () => cb.onApplyConditional('colorScale')),
      mkBtn(t('hop.sheet.condDataBar'), t('hop.sheet.condDataBar'), () => cb.onApplyConditional('dataBar')),
      mkBtn(t('hop.sheet.condClear'), t('hop.sheet.condClear'), () => cb.onApplyConditional('clear')),
    ]),
    mkGroup([
      mkBtn(`🔍 ${t('command.edit.find.label')}`, t('command.edit.find.label'), cb.onToggleFind, 'find'),
      mkBtn(`🔁 ${t('hop.findReplaceSheet.replace')}`, t('hop.findReplaceSheet.replace'), cb.onToggleReplace, 'replace'),
    ]),
  );
}

export interface ViewPanel {
  element: HTMLDivElement;
  darkMode: HTMLButtonElement;
  focusMode: HTMLButtonElement;
}

export function buildViewPanel(cb: SheetRibbonCallbacks, kit: RibbonKit): ViewPanel {
  const { mkBtn, mkGroup } = kit;
  const darkMode = mkBtn(`🌙 ${t('hop.sheetView.darkMode')}`, t('hop.sheetView.darkModeTip'), cb.onToggleDarkMode, 'dark-mode');
  const focusMode = mkBtn(`⛶ ${t('hop.sheetView.focusMode')}`, t('hop.sheetView.focusModeTip'), cb.onToggleFocusMode, 'focus-mode');
  const element = panel(
    'view',
    mkGroup([
      mkBtn(t('hop.sheet.freezeTop'), t('hop.sheet.freezeTop'), () => cb.onFreeze('topRow')),
      mkBtn(t('hop.sheet.freezeCol'), t('hop.sheet.freezeCol'), () => cb.onFreeze('firstCol')),
      mkBtn(t('hop.sheet.freezeSelection'), t('hop.sheet.freezeSelection'), () => cb.onFreeze('selection')),
      mkBtn(t('hop.sheet.unfreeze'), t('hop.sheet.unfreeze'), () => cb.onFreeze('none')),
    ]),
    mkGroup([
      mkBtn(t('hop.sheet.gridlines'), t('hop.sheet.gridlines'), cb.onToggleGridlines),
      mkBtn(`🪪 ${t('hop.sheet.cardsView')}`, t('hop.sheet.cardsView'), cb.onToggleCards, 'cards-view'),
      darkMode,
      focusMode,
    ]),
    mkGroup([
      mkBtn(`🖨 ${t('hop.sheetPrint.print')}`, t('hop.sheetPrint.printTip'), () => cb.onPrint('sheet'), 'print'),
      mkBtn(`🖨 ${t('hop.sheetPrint.printSelection')}`, t('hop.sheetPrint.printSelectionTip'), () => cb.onPrint('selection'), 'print-selection'),
    ]),
    buildInsightsGroup(cb, kit),
    mkGroup([
      mkBtn(`📂 ${t('command.file.open.label')}`, t('command.file.open.label'), cb.onOpenFile),
      mkBtn(t('hop.sheet.sampleSales'), t('hop.sheet.sampleSales'), () => cb.onLoadSample('sales')),
      mkBtn(t('hop.sheet.sampleBudget'), t('hop.sheet.sampleBudget'), () => cb.onLoadSample('budget')),
      mkBtn(t('hop.sheet.sampleGrades'), t('hop.sheet.sampleGrades'), () => cb.onLoadSample('grades')),
      mkBtn(t('hop.sheet.sampleBlank'), t('hop.sheet.sampleBlank'), () => cb.onLoadSample('blank')),
    ]),
  );
  return { element, darkMode, focusMode };
}
