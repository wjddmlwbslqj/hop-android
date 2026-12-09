import { parseChartSpaceXml } from '../../core/ooxml/chart-read';
import type { ChartSpec, Workbook } from '../engine/workbook-model';
import { importChartSpec } from './xlsx-chart-import';
import { countOtherDrawingObjects, parseDrawingCharts } from './xlsx-drawing-xml';
import type { FeatureTally } from './xlsx-features';
import { readPartRelationships } from './xlsx-opc';

const decoder = new TextDecoder('utf-8');

/** A worksheet part that declared `<drawing r:id="..."/>`; resolved after every sheet has been read. */
export interface PendingDrawing {
  sheetIndex: number;
  sheetPath: string;
  drawingRid: string;
}

function readDrawingPath(entries: Map<string, Uint8Array>, pending: PendingDrawing): string | undefined {
  const rel = readPartRelationships(entries, pending.sheetPath).get(pending.drawingRid);
  return rel && !rel.external && entries.has(rel.target) ? rel.target : undefined;
}

/** Chart groups of a chart part: more than one (combination chart) or a stacked / 3-D / of-pie group is shown as a plain chart. */
export function isSimplifiedChart(rawChartXml: string): boolean {
  const groups = [...rawChartXml.matchAll(/<(?:[A-Za-z0-9]+:)?(bar3D|line3D|area3D|pie3D|surface3D|ofPie|bar|line|area|pie|doughnut|scatter|radar|bubble|stock|surface)Chart[\s>/]/g)];
  if (groups.length > 1 || groups.some((g) => g[1].endsWith('3D') || g[1] === 'ofPie')) return true;
  return /<(?:[A-Za-z0-9]+:)?grouping\s+val="(?:stacked|percentStacked)"/.test(rawChartXml);
}

function readOneChart(
  entries: Map<string, Uint8Array>,
  wb: Workbook,
  sheetIndex: number,
  chartPath: string,
  box: Parameters<typeof importChartSpec>[3],
  id: string,
  tally: FeatureTally,
): ChartSpec | null {
  const bytes = entries.get(chartPath);
  if (!bytes) return null;
  const raw = decoder.decode(bytes);
  const spec = importChartSpec(wb, sheetIndex, parseChartSpaceXml(raw), box, id);
  if (!spec) tally.add('chart');
  else if (isSimplifiedChart(raw)) tally.add('chartSimplified');
  return spec;
}

/**
 * Reads the charts of one worksheet into `wb.sheets[i].charts`.
 * Whatever the model cannot represent (scatter/radar/stock charts, pictures, shapes, broken parts) is counted
 * in `tally` for the open notice and left out: the rest of the workbook always loads.
 */
export function readSheetCharts(entries: Map<string, Uint8Array>, wb: Workbook, pending: PendingDrawing, tally: FeatureTally): void {
  const sheet = wb.sheets[pending.sheetIndex];
  if (!sheet) return;
  try {
    const drawingPath = readDrawingPath(entries, pending);
    const drawingBytes = drawingPath ? entries.get(drawingPath) : undefined;
    if (!drawingPath || !drawingBytes) return;
    const drawingRels = readPartRelationships(entries, drawingPath);
    const drawingXml = decoder.decode(drawingBytes);
    const others = countOtherDrawingObjects(drawingXml);
    tally.add('picture', others.pictures);
    tally.add('shape', others.shapes);
    const items = parseDrawingCharts(drawingXml, sheet);
    items.forEach((item, index) => {
      try {
        const rel = drawingRels.get(item.rId);
        if (!rel || rel.external) return;
        const id = `chart-${pending.sheetIndex + 1}-${index + 1}`;
        const spec = readOneChart(entries, wb, pending.sheetIndex, rel.target, item.box, id, tally);
        if (spec) sheet.charts.push(spec);
      } catch {
        tally.add('chart'); // unreadable chart part: this chart is dropped
      }
    });
  } catch {
    // Unreadable drawing part: the sheet keeps loading without charts.
  }
}
