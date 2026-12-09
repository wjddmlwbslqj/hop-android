import type { ZipEntryInput } from '../../core/docx/zip';
import { resolveChartSource } from '../engine/chart-source';
import type { Workbook } from '../engine/workbook-model';
import { buildXlsxChartXml } from './xlsx-chart-xml';
import { chartBoxToAnchors } from './xlsx-chart-geometry';
import { buildDrawingXml, type DrawingChartItem } from './xlsx-drawing-xml';
import { xmlText } from '../../core/ooxml/chart-xml-primitives';

/**
 * Package parts for the charts of one worksheet:
 *   xl/drawings/drawingN.xml (+ _rels)   -> chart frames (twoCellAnchor)
 *   xl/charts/chartN.xml                 -> chart parts
 * The worksheet's own rels part (`rels` below: the `drawing` relationship `rId1`) is assembled by the sheet
 * writer together with the comment relationships.
 */

const encoder = new TextEncoder();
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const REL_TYPE_BASE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CT_DRAWING = 'application/vnd.openxmlformats-officedocument.drawing+xml';
const CT_CHART = 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';

/** Running part numbers; drawings and charts are numbered globally across the workbook. */
export interface ChartPartCounters {
  drawings: number;
  charts: number;
}

export interface SheetChartParts {
  /** `<drawing r:id="rId1"/>` (empty string when the sheet has no charts). Goes after `mergeCells` in the worksheet XML. */
  drawingElement: string;
  /** Relationships the worksheet needs for `drawingElement` (type is relative to the officeDocument relationship base). */
  rels: Array<{ id: string; type: string; target: string }>;
  entries: ZipEntryInput[];
  /** `[Content_Types].xml` `Override` elements. */
  overrides: string[];
}

function relationshipsXml(rels: Array<{ id: string; type: string; target: string }>): string {
  const body = rels
    .map((rel) => `<Relationship Id="${rel.id}" Type="${REL_TYPE_BASE}/${rel.type}" Target="${xmlText(rel.target)}"/>`)
    .join('');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${REL_NS}">${body}</Relationships>`;
}

export function buildSheetChartParts(
  wb: Workbook,
  sheetIndex: number,
  sheetNames: readonly string[],
  counters: ChartPartCounters,
): SheetChartParts {
  const sheet = wb.sheets[sheetIndex];
  if (!sheet || sheet.charts.length === 0) return { drawingElement: '', rels: [], entries: [], overrides: [] };

  counters.drawings += 1;
  const drawingFile = `xl/drawings/drawing${counters.drawings}.xml`;
  const entries: ZipEntryInput[] = [];
  const overrides = [`<Override PartName="/${drawingFile}" ContentType="${CT_DRAWING}"/>`];
  const items: DrawingChartItem[] = [];
  const drawingRels: Array<{ id: string; type: string; target: string }> = [];

  sheet.charts.forEach((spec, index) => {
    counters.charts += 1;
    const chartFile = `xl/charts/chart${counters.charts}.xml`;
    const rId = `rId${index + 1}`;
    const resolved = resolveChartSource(wb, sheetIndex, spec);
    entries.push({ name: chartFile, data: encoder.encode(buildXlsxChartXml(spec, resolved, sheetNames)) });
    overrides.push(`<Override PartName="/${chartFile}" ContentType="${CT_CHART}"/>`);
    drawingRels.push({ id: rId, type: 'chart', target: `../charts/chart${counters.charts}.xml` });
    const { from, to } = chartBoxToAnchors(sheet, { x: spec.x, y: spec.y, width: spec.width, height: spec.height });
    items.push({ shapeId: index + 2, name: `Chart ${index + 1}`, description: spec.title, rId, from, to });
  });

  entries.push(
    { name: drawingFile, data: encoder.encode(buildDrawingXml(items)) },
    {
      name: `xl/drawings/_rels/drawing${counters.drawings}.xml.rels`,
      data: encoder.encode(relationshipsXml(drawingRels)),
    },
  );
  return {
    drawingElement: '<drawing r:id="rId1"/>',
    rels: [{ id: 'rId1', type: 'drawing', target: `../drawings/drawing${counters.drawings}.xml` }],
    entries,
    overrides,
  };
}
