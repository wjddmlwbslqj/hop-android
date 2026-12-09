import { t } from '../../hop-i18n';
import type { ChartType } from '../engine/workbook-model';

/** User-visible chart type names (D4: model `column` = vertical bars, `bar` = horizontal bars). */
export function chartTypeLabel(type: ChartType): string {
  switch (type) {
    case 'column':
      return t('hop.sheet.chartColumn');
    case 'bar':
      return t('hop.sheet.chartBar');
    case 'line':
      return t('hop.sheet.chartLine');
    case 'area':
      return t('hop.sheetSend.chartArea');
    case 'pie':
      return t('hop.sheet.chartPie');
    case 'doughnut':
      return t('hop.sheetSend.chartDoughnut');
  }
}

export const CHART_TYPE_CYCLE: readonly ChartType[] = ['column', 'bar', 'line', 'area', 'pie', 'doughnut'];
