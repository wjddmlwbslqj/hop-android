import { childElements, firstChild, parseXml, textContent, type XmlElement } from '../../core/docx/xml';
import { readZipEntries } from '../../core/docx/zip';
import { recalculateWorkbook } from '../engine/calc-engine';
import { createEmptySheet, createWorkbook, type Workbook, type Worksheet } from '../engine/workbook-model';
import { readSheetComments } from './xlsx-comments';
import { readDxfs } from './xlsx-cond-format';
import { FeatureTally, tallyPackageParts, type DroppedFeature } from './xlsx-features';
import { readDefinedNames } from './xlsx-names';
import { readSheetCharts, type PendingDrawing } from './xlsx-chart-read';
import { resolveTarget } from './xlsx-opc';
import { readWorksheet, type SheetReadContext } from './xlsx-sheet-read';
import { parseStyles } from './xlsx-styles-read';

const decoder = new TextDecoder('utf-8');

export interface XlsxReadResult {
  workbook: Workbook;
  /** What the file contains that HOP cannot keep (empty = the save is lossless). */
  dropped: DroppedFeature[];
}

function parseSharedStrings(entries: Map<string, Uint8Array>): string[] {
  const bytes = entries.get('xl/sharedStrings.xml');
  if (!bytes) return [];
  const root = parseXml(decoder.decode(bytes));
  const sst = firstChild(root, 'sst') ?? root;
  return childElements(sst, 'si').map((si) => {
    const t = firstChild(si, 't');
    if (t) return textContent(t);
    return childElements(si, 'r').map((r) => textContent(firstChild(r, 't'))).join('');
  });
}

function readWorkbookRels(entries: Map<string, Uint8Array>): Map<string, string> {
  const relMap = new Map<string, string>();
  const relBytes = entries.get('xl/_rels/workbook.xml.rels');
  if (!relBytes) return relMap;
  const relRoot = parseXml(decoder.decode(relBytes));
  for (const rel of childElements(firstChild(relRoot, 'Relationships') ?? relRoot, 'Relationship')) {
    if (rel.attrs.Id && rel.attrs.Target) relMap.set(rel.attrs.Id, resolveTarget('xl', rel.attrs.Target));
  }
  return relMap;
}

interface OpenFile {
  entries: Map<string, Uint8Array>;
  tally: FeatureTally;
  cells: SheetReadContext['cells'];
  dxfs: SheetReadContext['dxfs'];
}

/** Reads one `<sheet>` of workbook.xml; returns the model sheet and its pending drawing, if any. */
function readSheet(file: OpenFile, meta: XmlElement, index: number, sheetPath: string): { sheet: Worksheet; drawing?: PendingDrawing } {
  const sheet = createEmptySheet(meta.attrs.name || `Sheet${index + 1}`, `sheet-${index + 1}`);
  if (meta.attrs.state === 'hidden' || meta.attrs.state === 'veryHidden') file.tally.add('hiddenSheet');
  if (sheetPath.startsWith('xl/chartsheets/') || sheetPath.startsWith('xl/dialogsheets/') || sheetPath.startsWith('xl/macrosheets/')) {
    file.tally.add('chart'); // a sheet that is a chart: nothing of it opens
    return { sheet };
  }
  const bytes = file.entries.get(sheetPath);
  if (!bytes) return { sheet };
  const root = parseXml(decoder.decode(bytes));
  const ws = firstChild(root, 'worksheet') ?? root;
  const ctx: SheetReadContext = {
    cells: { ...file.cells, sharedFormulas: new Map() },
    dxfs: file.dxfs,
    tally: file.tally,
    idPrefix: `cf-${index + 1}`,
  };
  const drawingRid = readWorksheet(ws, sheet, ctx);
  readSheetComments(file.entries, sheetPath, sheet);
  return { sheet, ...(drawingRid ? { drawing: { sheetIndex: index, sheetPath, drawingRid } } : {}) };
}

/** openpyxl and others write an empty `<workbookProtection/>`: only a real lock counts. */
function isWorkbookProtected(el: XmlElement | null): boolean {
  if (!el) return false;
  const on = (v: string | undefined) => v === '1' || v === 'true';
  return on(el.attrs.lockStructure) || on(el.attrs.lockWindows) || on(el.attrs.lockRevision) || Boolean(el.attrs.workbookPassword || el.attrs.workbookHashValue);
}

/** Opens an `.xlsx` and tells what of it HOP cannot keep. */
export async function readXlsx(bytes: Uint8Array, fileName = 'workbook.xlsx'): Promise<XlsxReadResult> {
  const entries = await readZipEntries(bytes);
  const wbBytes = entries.get('xl/workbook.xml');
  if (!wbBytes) throw new Error('Invalid XLSX: missing xl/workbook.xml');
  const wbRoot = parseXml(decoder.decode(wbBytes));
  const wbEl = firstChild(wbRoot, 'workbook') ?? wbRoot;

  const tally = new FeatureTally();
  const stylesBytes = entries.get('xl/styles.xml');
  const stylesXml = stylesBytes ? decoder.decode(stylesBytes) : undefined;
  const file: OpenFile = {
    entries,
    tally,
    cells: { sharedStrings: parseSharedStrings(entries), cellStyles: parseStyles(stylesXml), sharedFormulas: new Map() },
    dxfs: readDxfs(stylesXml),
  };

  const relMap = readWorkbookRels(entries);
  const sheets: Worksheet[] = [];
  const pendingDrawings: PendingDrawing[] = [];
  childElements(firstChild(wbEl, 'sheets'), 'sheet').forEach((meta, i) => {
    const rId = meta.attrs['r:id'] || meta.attrs.id || '';
    const read = readSheet(file, meta, i, relMap.get(rId) || `xl/worksheets/sheet${i + 1}.xml`);
    sheets.push(read.sheet);
    if (read.drawing) pendingDrawings.push(read.drawing);
  });
  if (isWorkbookProtected(firstChild(wbEl, 'workbookProtection'))) tally.add('protection');
  tallyPackageParts(entries, tally);

  const wb = createWorkbook(fileName, sheets.length > 0 ? sheets : [createEmptySheet('Sheet1')]);
  const names = readDefinedNames(wbEl, sheets);
  if (names.length > 0) wb.definedNames = names;
  recalculateWorkbook(wb);
  // Charts are resolved last: mapping them onto `dataRange` needs every sheet's evaluated cells.
  for (const pending of pendingDrawings) readSheetCharts(entries, wb, pending, tally);
  const dropped = tally.toList();
  wb.source = { fileName, dropped };
  return { workbook: wb, dropped };
}

export async function readXlsxBytes(bytes: Uint8Array, fileName = 'workbook.xlsx'): Promise<Workbook> {
  return (await readXlsx(bytes, fileName)).workbook;
}
