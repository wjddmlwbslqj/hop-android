import { describe, expect, it } from 'vitest';
import { childElements, findDescendants, parseXml } from '../../core/docx/xml';
import { readZipEntries } from '../../core/docx/zip';
import { validateChartOrder, validateDrawingOrder, validateWorksheetOrder } from '../../test-support/ooxml-order';
import {
  chartSpec,
  dataSheet,
  decoder,
  entriesOf,
  MONTHS,
  text,
  workbookWithCharts,
} from '../../test-support/xlsx-chart-fixtures';
import { recalculateWorkbook } from '../engine/calc-engine';
import { createSampleWorkbook } from '../engine/sample-workbooks';
import { createEmptySheet, createWorkbook, getCell } from '../engine/workbook-model';
import { readPartRelationships } from './xlsx-opc';
import { readXlsxBytes } from './xlsx-read';
import { writeXlsxBytes } from './xlsx-write';

describe('XLSX chart parts (write)', () => {
  it('writes drawing, chart, relationship and content-type parts for sheets that have charts only', async () => {
    const entries = await entriesOf(workbookWithCharts());
    for (let i = 1; i <= 6; i += 1) expect(entries.has(`xl/charts/chart${i}.xml`), `chart${i}`).toBe(true);
    expect(entries.has('xl/drawings/drawing1.xml')).toBe(true);
    expect(entries.has('xl/drawings/_rels/drawing1.xml.rels')).toBe(true);
    expect(entries.has('xl/worksheets/_rels/sheet2.xml.rels')).toBe(true);
    expect(entries.has('xl/worksheets/_rels/sheet1.xml.rels')).toBe(false);
    expect(text(entries, 'xl/worksheets/sheet1.xml')).not.toContain('<drawing');

    const types = text(entries, '[Content_Types].xml');
    expect(types).toContain('PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"');
    for (let i = 1; i <= 6; i += 1) {
      expect(types).toContain(`PartName="/xl/charts/chart${i}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"`);
    }

    const sheetRels = readPartRelationships(entries, 'xl/worksheets/sheet2.xml');
    expect([...sheetRels.values()]).toEqual([
      { type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing', target: 'xl/drawings/drawing1.xml', external: false },
    ]);
    const drawingRels = readPartRelationships(entries, 'xl/drawings/drawing1.xml');
    expect([...drawingRels.values()].map((r) => r.target)).toEqual([1, 2, 3, 4, 5, 6].map((i) => `xl/charts/chart${i}.xml`));
    expect([...drawingRels.values()].every((r) => r.type.endsWith('/relationships/chart'))).toBe(true);
  });

  it('numbers drawings and charts globally across sheets', async () => {
    const a = dataSheet('A', MONTHS);
    a.charts.push(chartSpec('a1', 'column'));
    const b = dataSheet('B', MONTHS);
    b.charts.push(chartSpec('b1', 'line'), chartSpec('b2', 'pie'));
    const entries = await entriesOf(createWorkbook('t.xlsx', [a, b]));
    expect([...entries.keys()].filter((n) => /^xl\/charts\/chart\d+\.xml$/.test(n)).sort()).toEqual(['xl/charts/chart1.xml', 'xl/charts/chart2.xml', 'xl/charts/chart3.xml']);
    expect(readPartRelationships(entries, 'xl/worksheets/sheet1.xml').get('rId1')?.target).toBe('xl/drawings/drawing1.xml');
    expect(readPartRelationships(entries, 'xl/worksheets/sheet2.xml').get('rId1')?.target).toBe('xl/drawings/drawing2.xml');
    expect(readPartRelationships(entries, 'xl/drawings/drawing2.xml').get('rId2')?.target).toBe('xl/charts/chart3.xml');
  });

  it('places <drawing r:id> after mergeCells and declares the r namespace', async () => {
    const wb = workbookWithCharts();
    wb.sheets[1].merges.push({ startRow: 0, startCol: 5, endRow: 0, endCol: 6 });
    wb.sheets[1].filter = { range: { startRow: 0, startCol: 0, endRow: 4, endCol: 3 }, columns: {} };
    const entries = await entriesOf(wb);
    const xml = text(entries, 'xl/worksheets/sheet2.xml');
    expect(validateWorksheetOrder(xml)).toEqual([]);
    expect(xml).toContain('xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"');
    const names = childElements(parseXml(xml)).map((c) => c.local);
    expect(names).toEqual(['sheetViews', 'sheetData', 'autoFilter', 'mergeCells', 'drawing']);
    expect(xml.indexOf('<drawing')).toBeGreaterThan(xml.indexOf('</mergeCells>'));
  });

  it('writes schema-ordered, linked chart parts with escaped sheet-name formulas', async () => {
    const entries = await entriesOf(workbookWithCharts());
    const workbookXml = text(entries, 'xl/workbook.xml');
    expect(workbookXml).toContain('name="My &apos;Data&apos; 시트"');
    for (let i = 1; i <= 6; i += 1) {
      const xml = text(entries, `xl/charts/chart${i}.xml`);
      expect(validateChartOrder(xml), `chart${i}`).toEqual([]);
      const formulas = findDescendants(parseXml(xml), 'f').map((f) => f.children.join(''));
      expect(formulas.length).toBeGreaterThan(0);
      for (const f of formulas) expect(f).toMatch(/^'My ''Data'' 시트'!\$[A-D]\$[1-5](:\$[A-D]\$[1-5])?$/);
    }
    const column = parseXml(text(entries, 'xl/charts/chart1.xml'));
    const refs = findDescendants(column, 'f').map((f) => f.children.join(''));
    expect(refs).toContain("'My ''Data'' 시트'!$B$1");
    expect(refs).toContain("'My ''Data'' 시트'!$A$2:$A$5");
    expect(refs).toContain("'My ''Data'' 시트'!$D$2:$D$5");
  });

  it('caches the evaluated cell values and category labels', async () => {
    const xml = text(await entriesOf(workbookWithCharts()), 'xl/charts/chart1.xml');
    const sers = findDescendants(parseXml(xml), 'ser');
    expect(sers).toHaveLength(3);
    const valuesOf = (ser: (typeof sers)[number]) => findDescendants(findDescendants(ser, 'val')[0], 'v').map((v) => Number(v.children.join('')));
    expect(valuesOf(sers[0])).toEqual([120, 150, 90, 200]);
    expect(valuesOf(sers[2])).toEqual([40, 60, -10, 90]);
    const cats = findDescendants(findDescendants(sers[0], 'cat')[0], 'v').map((v) => v.children.join(''));
    expect(cats).toEqual(['1월', '2월', '3월', '4월']);
    expect(findDescendants(findDescendants(sers[0], 'tx')[0], 'v')[0].children.join('')).toBe('매출');
  });

  it('keeps a negative-value chart readable (category labels low)', async () => {
    const xml = text(await entriesOf(workbookWithCharts()), 'xl/charts/chart1.xml');
    expect(findDescendants(findDescendants(parseXml(xml), 'catAx')[0], 'tickLblPos')[0].attrs.val).toBe('low');
  });

  it('writes a two-cell anchor + graphicFrame per chart in sequence order', async () => {
    const entries = await entriesOf(workbookWithCharts());
    const xml = text(entries, 'xl/drawings/drawing1.xml');
    expect(validateDrawingOrder(xml)).toEqual([]);
    const root = parseXml(xml);
    const anchors = childElements(root, 'twoCellAnchor');
    expect(anchors).toHaveLength(6);
    expect(anchors[0].attrs.editAs).toBe('oneCell');
    expect(childElements(anchors[0]).map((c) => c.local)).toEqual(['from', 'to', 'graphicFrame', 'clientData']);
    const frame = childElements(anchors[0], 'graphicFrame')[0];
    expect(childElements(frame).map((c) => c.local)).toEqual(['nvGraphicFramePr', 'xfrm', 'graphic']);
    expect(findDescendants(frame, 'cNvPr')[0].attrs.name).toBe('Chart 1');
    expect(findDescendants(frame, 'chart')[0].attrs['r:id']).toBe('rId1');
    expect(findDescendants(frame, 'graphicData')[0].attrs.uri).toBe('http://schemas.openxmlformats.org/drawingml/2006/chart');
    const ids = anchors.map((a) => findDescendants(a, 'cNvPr')[0].attrs.id);
    expect(new Set(ids).size).toBe(6);
  });

  it('falls back to literal data when a series has no usable range', async () => {
    const wb = createWorkbook('lit.xlsx', [createEmptySheet('Host', 'h')]);
    wb.sheets[0].charts.push(chartSpec('lit', 'column', { dataRange: '', series: [{ name: 'Gone', nameRef: 'Missing!$B$1', valRef: 'Missing!$B$2:$B$3', catRef: 'Missing!$A$2:$A$3', categories: ['a', 'b'], values: [1, 2] }] }));
    const xml = text(await entriesOf(wb), 'xl/charts/chart1.xml');
    expect(validateChartOrder(xml)).toEqual([]);
    expect(xml).toContain('<c:numLit>');
    expect(xml).toContain('<c:strLit>');
    expect(xml).not.toContain('<c:f>');
  });

  it('writes a valid empty chart for an unusable range', async () => {
    const wb = createWorkbook('empty.xlsx', [createEmptySheet('Host', 'h')]);
    wb.sheets[0].charts.push(chartSpec('e', 'line', { dataRange: 'A1:C3' }));
    const xml = text(await entriesOf(wb), 'xl/charts/chart1.xml');
    expect(validateChartOrder(xml)).toEqual([]);
  });

  it('does not change workbooks without charts', async () => {
    const entries = await entriesOf(createSampleWorkbook('blank', 'en'));
    expect([...entries.keys()].filter((n) => /drawing|chart|_rels\/sheet/.test(n))).toEqual([]);
  });
});

describe('XLSX chart parts (read + round trip)', () => {
  it('restores type, title, range, box and legend of every chart', async () => {
    const wb = workbookWithCharts();
    const back = await readXlsxBytes(await writeXlsxBytes(wb), 'charts.xlsx');
    expect(back.sheets[0].charts).toEqual([]);
    const charts = back.sheets[1].charts;
    expect(charts.map((c) => c.type)).toEqual(['column', 'bar', 'line', 'area', 'pie', 'doughnut']);
    expect(charts.map((c) => c.title)).toEqual(wb.sheets[1].charts.map((c) => c.title));
    expect(charts.map((c) => c.dataRange)).toEqual(['A1:D5', 'A1:D5', 'A1:D5', 'A1:D5', 'A1:B5', 'A1:B5']);
    charts.forEach((chart, i) => {
      const src = wb.sheets[1].charts[i];
      expect({ x: chart.x, y: chart.y, width: chart.width, height: chart.height }).toEqual({ x: src.x, y: src.y, width: src.width, height: src.height });
      expect(chart.series).toBeUndefined();
      expect(chart.colors).toBeUndefined();
      expect(chart.showLegend).toBeUndefined();
    });
    expect(getCell(back.sheets[1], 1, 1)?.value).toBe(120);
  });

  it('write -> read -> write is stable for chart, drawing and relationship parts', async () => {
    const first = await writeXlsxBytes(workbookWithCharts());
    const second = await writeXlsxBytes(await readXlsxBytes(first, 'charts.xlsx'));
    const a = await readZipEntries(first);
    const b = await readZipEntries(second);
    const chartish = [...a.keys()].filter((n) => /^xl\/(charts|drawings)\//.test(n) || /worksheets\/_rels/.test(n) || n === '[Content_Types].xml');
    // 6 charts + drawing + drawing rels + sheet rels + [Content_Types].xml
    expect(chartish).toHaveLength(10);
    for (const name of chartish) expect(decoder.decode(b.get(name)), name).toBe(decoder.decode(a.get(name)));
  });

  it('round-trips the built-in sample workbooks (stable after the first save)', async () => {
    for (const id of ['sales', 'budget'] as const) {
      const wb = createSampleWorkbook(id, 'ko');
      const first = await writeXlsxBytes(wb);
      const reread = await readXlsxBytes(first, `${id}.xlsx`);
      expect(reread.sheets.flatMap((s) => s.charts)).toHaveLength(wb.sheets.flatMap((s) => s.charts).length);
      const second = await writeXlsxBytes(reread);
      const a = await readZipEntries(first);
      const b = await readZipEntries(second);
      for (const name of [...a.keys()].filter((n) => /^xl\/(charts|drawings)\//.test(n))) {
        expect(decoder.decode(b.get(name)), `${id}:${name}`).toBe(decoder.decode(a.get(name)));
      }
    }
  });

  it('keeps imported charts with explicit series (cross-sheet, non-adjacent) and re-saves them linked', async () => {
    const data = dataSheet('Data', MONTHS);
    const host = createEmptySheet('Charts', 'host');
    host.charts.push(
      chartSpec('x1', 'line', {
        dataRange: '',
        colors: undefined,
        series: [
          { name: '매출', nameRef: 'Data!$B$1', catRef: 'Data!$A$2:$A$5', valRef: 'Data!$B$2:$B$5', color: '#FF0000' },
          { name: '이익', nameRef: 'Data!$D$1', catRef: 'Data!$A$2:$A$5', valRef: 'Data!$D$2:$D$5' },
        ],
      }),
    );
    const wb = createWorkbook('x.xlsx', [host, data]);
    recalculateWorkbook(wb);
    const bytes = await writeXlsxBytes(wb);
    const entries = await readZipEntries(bytes);
    const refs = findDescendants(parseXml(text(entries, 'xl/charts/chart1.xml')), 'f').map((f) => f.children.join(''));
    expect(refs).toEqual(['Data!$B$1', 'Data!$A$2:$A$5', 'Data!$B$2:$B$5', 'Data!$D$1', 'Data!$A$2:$A$5', 'Data!$D$2:$D$5']);

    const back = await readXlsxBytes(bytes, 'x.xlsx');
    const chart = back.sheets[0].charts[0];
    expect(chart.series).toHaveLength(2);
    expect(chart.series?.[0]).toMatchObject({ nameRef: 'Data!$B$1', valRef: 'Data!$B$2:$B$5', catRef: 'Data!$A$2:$A$5', color: '#FF0000', values: [120, 150, 90, 200] });
    const again = await entriesOf(back);
    expect(text(again, 'xl/charts/chart1.xml')).toBe(text(entries, 'xl/charts/chart1.xml'));
  });

  it('refreshes caches from the cells when the data changed after import', async () => {
    const wb = workbookWithCharts();
    const back = await readXlsxBytes(await writeXlsxBytes(wb), 'charts.xlsx');
    back.sheets[1].cells['1:1'] = { raw: '999', value: 999 };
    const xml = text(await entriesOf(back), 'xl/charts/chart1.xml');
    expect(findDescendants(findDescendants(parseXml(xml), 'ser')[0], 'v').map((v) => v.children.join(''))).toContain('999');
  });

  it('maps custom series colours and a hidden legend', async () => {
    const wb = workbookWithCharts();
    wb.sheets[1].charts = [chartSpec('c', 'column', { colors: ['#112233', '#445566', '#778899'], showLegend: false })];
    const back = await readXlsxBytes(await writeXlsxBytes(wb), 'charts.xlsx');
    expect(back.sheets[1].charts[0].colors).toEqual(['#112233', '#445566', '#778899']);
    expect(back.sheets[1].charts[0].showLegend).toBe(false);
  });
});
