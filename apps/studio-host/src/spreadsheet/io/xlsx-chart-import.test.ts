import { describe, expect, it } from 'vitest';
import { createEmptySheet, getCell, type Workbook } from '../engine/workbook-model';
import { encoder, entriesOf, rezip, text, workbookWithCharts } from '../../test-support/xlsx-chart-fixtures';
import { anchorsToChartBox, chartBoxToAnchors, GRID_HEADER_H, GRID_HEADER_W } from './xlsx-chart-geometry';
import { parseDrawingCharts } from './xlsx-drawing-xml';
import { relsPartName, resolveTarget } from './xlsx-opc';
import { readXlsxBytes } from './xlsx-read';

describe('XLSX chart import tolerance', () => {
  async function tamper(mutate: (entries: Map<string, Uint8Array>) => void): Promise<Workbook> {
    const entries = await entriesOf(workbookWithCharts());
    mutate(entries);
    return readXlsxBytes(await rezip(entries), 'tampered.xlsx');
  }

  it('skips unsupported chart kinds and keeps the other charts and all cells', async () => {
    const wb = await tamper((entries) => {
      const scatter = text(entries, 'xl/charts/chart2.xml').replace(/<c:barChart>/, '<c:scatterChart>').replace(/<\/c:barChart>/, '</c:scatterChart>');
      entries.set('xl/charts/chart2.xml', encoder.encode(scatter));
    });
    expect(wb.sheets[1].charts.map((c) => c.type)).toEqual(['column', 'line', 'area', 'pie', 'doughnut']);
    expect(getCell(wb.sheets[1], 4, 3)?.value).toBe(90);
  });

  it('skips corrupt, empty and missing chart parts', async () => {
    const wb = await tamper((entries) => {
      entries.set('xl/charts/chart1.xml', encoder.encode('<c:chartSpace xmlns:c="x"><c:chart><c:plotArea><c:barChart><c:ser'));
      entries.set('xl/charts/chart2.xml', new Uint8Array());
      entries.delete('xl/charts/chart3.xml');
      entries.set('xl/charts/chart4.xml', encoder.encode('not xml at all'));
    });
    // chart2 (empty), chart3 (missing) and chart4 (not XML) are dropped. The truncated chart1 is read
    // leniently into an empty column chart that references nothing; it must never carry stale data.
    expect(wb.sheets[1].charts.map((c) => c.type)).toEqual(['column', 'pie', 'doughnut']);
    expect(wb.sheets[1].charts[0].series).toEqual([]);
    expect(wb.sheets[1].charts[0].dataRange).toBe('');
    expect(wb.sheets[1].cells['1:1'].value).toBe(120);
  });

  it('loads the workbook when the drawing or its relationships are broken', async () => {
    const noDrawing = await tamper((entries) => entries.delete('xl/drawings/drawing1.xml'));
    expect(noDrawing.sheets[1].charts).toEqual([]);
    const noRels = await tamper((entries) => entries.delete('xl/worksheets/_rels/sheet2.xml.rels'));
    expect(noRels.sheets[1].charts).toEqual([]);
    const badDrawing = await tamper((entries) => entries.set('xl/drawings/drawing1.xml', encoder.encode('<<<')));
    expect(badDrawing.sheets[1].charts).toEqual([]);
    expect(getCell(badDrawing.sheets[1], 1, 0)?.value).toBe('1월');
  });

  it('ignores non-chart drawing objects and external relationships', async () => {
    const wb = await tamper((entries) => {
      const drawing = text(entries, 'xl/drawings/drawing1.xml');
      const pic = '<xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:pic><xdr:nvPicPr/></xdr:pic><xdr:clientData/></xdr:twoCellAnchor>';
      entries.set('xl/drawings/drawing1.xml', encoder.encode(drawing.replace('<xdr:twoCellAnchor editAs="oneCell">', `${pic}<xdr:twoCellAnchor editAs="oneCell">`)));
      const rels = text(entries, 'xl/drawings/_rels/drawing1.xml.rels').replace('</Relationships>', '<Relationship Id="rId99" Type="x/chart" Target="http://example.com/x.xml" TargetMode="External"/></Relationships>');
      entries.set('xl/drawings/_rels/drawing1.xml.rels', encoder.encode(rels));
    });
    expect(wb.sheets[1].charts).toHaveLength(6);
  });

  it('reads oneCellAnchor and absoluteAnchor charts', () => {
    const sheet = createEmptySheet('S', 's');
    const frame = (rid: string) => `<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="C"/></xdr:nvGraphicFramePr><a:graphic><a:graphicData><c:chart r:id="${rid}"/></a:graphicData></a:graphic></xdr:graphicFrame>`;
    const xml =
      '<xdr:wsDr xmlns:xdr="x" xmlns:a="a" xmlns:c="c" xmlns:r="r">' +
      `<xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="${400 * 9525}" cy="${250 * 9525}"/>${frame('rId1')}<xdr:clientData/></xdr:oneCellAnchor>` +
      `<xdr:absoluteAnchor><xdr:pos x="${100 * 9525}" y="${50 * 9525}"/><xdr:ext cx="${300 * 9525}" cy="${200 * 9525}"/>${frame('rId2')}<xdr:clientData/></xdr:absoluteAnchor>` +
      '</xdr:wsDr>';
    const [one, abs] = parseDrawingCharts(xml, sheet);
    expect(one).toMatchObject({ rId: 'rId1', box: { x: 96 + GRID_HEADER_W, y: 52 + GRID_HEADER_H, width: 400, height: 250 } });
    expect(abs).toMatchObject({ rId: 'rId2', box: { x: 100 + GRID_HEADER_W, y: 50 + GRID_HEADER_H, width: 300, height: 200 } });
  });
});

describe('chart anchor geometry and OPC helpers', () => {
  it('converts boxes to anchors and back exactly, honouring custom column widths and row heights', () => {
    const sheet = createEmptySheet('G', 'g');
    sheet.colWidths = { 0: 150, 2: 60 };
    sheet.rowHeights = { 1: 40, 3: 18 };
    for (const box of [
      { x: 46, y: 24, width: 400, height: 240 },
      { x: 300, y: 130, width: 333, height: 187 },
      { x: 1200, y: 900, width: 520, height: 310 },
    ]) {
      const { from, to } = chartBoxToAnchors(sheet, box);
      expect(anchorsToChartBox(sheet, from, to)).toEqual(box);
    }
    const { from } = chartBoxToAnchors(sheet, { x: 46 + 150 + 96 + 10, y: 24 + 26 + 40 + 5, width: 200, height: 150 });
    expect(from).toMatchObject({ col: 2, row: 2, colOff: 10 * 9525, rowOff: 5 * 9525 });
  });

  it('clamps charts that start inside the headers and enforces a minimum size on import', () => {
    const sheet = createEmptySheet('G', 'g');
    const { from, to } = chartBoxToAnchors(sheet, { x: 10, y: 5, width: 100, height: 60 });
    expect(from).toMatchObject({ col: 0, colOff: 0, row: 0, rowOff: 0 });
    expect(anchorsToChartBox(sheet, from, to)).toEqual({ x: GRID_HEADER_W, y: GRID_HEADER_H, width: 180, height: 120 });
    expect(chartBoxToAnchors(sheet, { x: Number.NaN, y: Number.NaN, width: Number.NaN, height: Number.NaN }).from).toMatchObject({ col: 0, row: 0 });
  });

  it('resolves relationship targets relative to the owning part', () => {
    expect(resolveTarget('xl/worksheets', '../drawings/drawing1.xml')).toBe('xl/drawings/drawing1.xml');
    expect(resolveTarget('xl/worksheets', '/xl/drawings/drawing1.xml')).toBe('xl/drawings/drawing1.xml');
    expect(relsPartName('xl/worksheets/sheet1.xml')).toBe('xl/worksheets/_rels/sheet1.xml.rels');
    expect(relsPartName('workbook.xml')).toBe('_rels/workbook.xml.rels');
  });
});
