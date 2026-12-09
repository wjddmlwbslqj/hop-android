import { readZipEntries, writeZipEntries } from '../core/docx/zip';
import { recalculateWorkbook } from '../spreadsheet/engine/calc-engine';
import {
  createEmptySheet,
  createWorkbook,
  type ChartSpec,
  type ChartType,
  type Workbook,
  type Worksheet,
} from '../spreadsheet/engine/workbook-model';
import { writeXlsxBytes } from '../spreadsheet/io/xlsx-write';

/** Shared fixtures for the XLSX chart tests. Not imported by production code. */

export const decoder = new TextDecoder('utf-8');
export const encoder = new TextEncoder();

export type Row = Array<string | number>;

export function dataSheet(name: string, rows: Row[]): Worksheet {
  const sheet = createEmptySheet(name, `id-${name}`);
  rows.forEach((row, r) => row.forEach((v, c) => { sheet.cells[`${r}:${c}`] = { raw: String(v), value: v }; }));
  return sheet;
}

export const MONTHS: Row[] = [
  ['월', '매출', '비용', '이익'],
  ['1월', 120, 80, 40],
  ['2월', 150, 90, 60],
  ['3월', 90, 100, -10],
  ['4월', 200, 110, 90],
];

export function chartSpec(id: string, type: ChartType, patch: Partial<ChartSpec> = {}): ChartSpec {
  return { id, type, title: `차트 ${type} & <test>`, dataRange: 'A1:D5', x: 300, y: 60, width: 400, height: 240, ...patch };
}

/** Two sheets: a chart-less `Plain` and a sheet with an apostrophe in its name carrying six charts. */
export function workbookWithCharts(): Workbook {
  const sheet = dataSheet("My 'Data' 시트", MONTHS);
  const kinds: ChartType[] = ['column', 'bar', 'line', 'area', 'pie', 'doughnut'];
  kinds.forEach((type, i) => sheet.charts.push(chartSpec(`c${i}`, type, { x: 300 + (i % 2) * 420, y: 40 + Math.floor(i / 2) * 260 })));
  const plain = dataSheet('Plain', [['x', 1]]);
  const wb = createWorkbook('charts.xlsx', [plain, sheet]);
  recalculateWorkbook(wb);
  return wb;
}

export async function entriesOf(wb: Workbook): Promise<Map<string, Uint8Array>> {
  return readZipEntries(await writeXlsxBytes(wb));
}

export function text(entries: Map<string, Uint8Array>, name: string): string {
  const bytes = entries.get(name);
  if (!bytes) throw new Error(`missing ${name}`);
  return decoder.decode(bytes);
}

export async function rezip(entries: Map<string, Uint8Array>): Promise<Uint8Array> {
  return writeZipEntries([...entries.entries()].map(([name, data]) => ({ name, data })));
}
