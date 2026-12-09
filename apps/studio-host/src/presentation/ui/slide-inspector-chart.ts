/** Inspector rows of a selected chart: the six-kind selector (labels shared with the side sheet's chart mode). */
import { CHART_KINDS, slideChartTypeToKind } from '../../charts/chart-spec';
import { t } from '../../hop-i18n';
import { chartKindHint, chartKindLabel } from '../../spreadsheet/side-sheet/chart-labels';
import type { ChartElement } from '../model/slide-model';

export interface ChartKindRowCallbacks {
  onBeforeMutate(): void;
  onMutated(structural?: boolean): void;
}

/**
 * `<select>` of the six chart kinds. A change is ONE undo step and only touches `chartType`: categories, series,
 * colours, title and position stay, so switching back restores the same chart.
 */
export function createChartKindRow(el: ChartElement, cb: ChartKindRowCallbacks): HTMLElement {
  const row = document.createElement('label');
  row.className = 'hop-sl-insp-row';
  const label = document.createElement('span');
  label.textContent = t('hop.slideSheetLink.chartKind');

  const select = document.createElement('select');
  select.className = 'hop-sl-select';
  select.dataset.slInsp = 'chart-kind';
  const current = slideChartTypeToKind(el.chartType);
  for (const kind of CHART_KINDS) {
    const option = document.createElement('option');
    option.value = kind;
    option.textContent = chartKindLabel(kind);
    option.title = chartKindHint(kind);
    option.selected = kind === current;
    select.appendChild(option);
  }
  select.addEventListener('change', () => {
    const next = CHART_KINDS.find((kind) => kind === select.value);
    if (!next || next === slideChartTypeToKind(el.chartType)) return;
    cb.onBeforeMutate();
    el.chartType = next;
    cb.onMutated(true);
  });
  row.append(label, select);
  return row;
}
