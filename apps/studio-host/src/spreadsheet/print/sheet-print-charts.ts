import { buildChartSvgMarkup } from '../../charts/chart-svg-markup';
import type { Workbook } from '../engine/workbook-model';
import { buildRenderChartSpec } from '../transfer/chart-transfer';
import { pxToMm, round } from './print-metrics';

export interface SheetChartsHtml {
  html: string;
  count: number;
}

/** A chart is never printed larger than its on-screen box, nor wider than the page's text area. */
const MAX_CHART_HEIGHT_MM = 150;

/**
 * The charts of one sheet as print markup, one `<figure>` each, below the table. Charts float over
 * cells on screen (their position has no meaning on paper), so they are stacked in sheet order. The
 * SVG comes from the shared chart renderer, which escapes every text node and whitelists colors.
 */
export function buildSheetChartsHtml(workbook: Workbook, sheetIndex: number, printableWidthMm: number): SheetChartsHtml {
  const sheet = workbook.sheets[sheetIndex];
  const charts = Array.isArray(sheet?.charts) ? sheet.charts : [];
  const figures: string[] = [];
  for (const chart of charts) {
    const naturalW = pxToMm(Math.max(1, chart.width));
    const naturalH = pxToMm(Math.max(1, chart.height));
    const scale = Math.min(1, printableWidthMm / naturalW, MAX_CHART_HEIGHT_MM / naturalH);
    const svg = buildChartSvgMarkup(buildRenderChartSpec(workbook, sheetIndex, chart), {
      width: Math.max(180, chart.width),
      height: Math.max(120, chart.height),
    });
    const style = `width:${round(naturalW * scale)}mm;height:${round(naturalH * scale)}mm`;
    figures.push(`<figure class="hop-print-chart" style="${style}">${svg}</figure>`);
  }
  return {
    html: figures.length ? `<section class="hop-print-charts">${figures.join('')}</section>` : '',
    count: figures.length,
  };
}
