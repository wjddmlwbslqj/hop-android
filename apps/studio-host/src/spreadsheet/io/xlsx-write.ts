import { escapeXml } from '../../core/docx/xml';
import { writeZipEntries, type ZipEntryInput } from '../../core/docx/zip';
import { buildAppPropertiesXml } from '../../core/ooxml/app-properties';
import type { Workbook } from '../engine/workbook-model';
import type { ChartPartCounters } from './xlsx-chart-parts';
import type { CommentCounters } from './xlsx-comments';
import { buildDefinedNamesXml } from './xlsx-names';
import { buildSheetParts } from './xlsx-sheet-write';
import { createStyleBook } from './xlsx-styles-write';
import { createWriteReport, type XlsxWriteReport } from './xlsx-write-report';

const encoder = new TextEncoder();
const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
const MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';

export interface XlsxWriteResult {
  bytes: Uint8Array;
  /** What had to be changed in the saved copy (the workbook in memory is untouched). */
  report: XlsxWriteReport;
}

export function sanitizeExcelSheetName(raw: string, fallbackIndex: number, usedLower: Set<string>): string {
  const stripped = raw
    .replace(/[\[\]:*?\/\\]/g, ' ')
    .replace(/^'+|'+$/g, '')
    .trim();
  const base = (stripped || `Sheet${fallbackIndex}`).slice(0, 31).trim() || `Sheet${fallbackIndex}`;
  let candidate = base;
  let seq = 2;
  while (usedLower.has(candidate.toLowerCase())) {
    const suffix = `_${seq++}`;
    candidate = `${base.slice(0, Math.max(1, 31 - suffix.length))}${suffix}`;
  }
  usedLower.add(candidate.toLowerCase());
  return candidate;
}

function buildCorePropsXml(title: string): string {
  const now = new Date().toISOString().replace(/\.\d{3}Z$/, 'Z');
  return (
    `${XML_DECL}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" ` +
    'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" ' +
    'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    `<dc:title>${escapeXml(title.replace(/\.xlsx$/i, '') || 'Workbook')}</dc:title>` +
    '<dc:creator>HOP</dc:creator><cp:lastModifiedBy>HOP</cp:lastModifiedBy>' +
    `<dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created>` +
    `<dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>`
  );
}

function buildWorkbookXml(wb: Workbook, safeNames: readonly string[]): string {
  const sheets = wb.sheets.map((_, i) => `<sheet name="${escapeXml(safeNames[i])}" sheetId="${i + 1}" r:id="rIdSheet${i + 1}"/>`).join('');
  return (
    `${XML_DECL}<workbook xmlns="${MAIN_NS}" xmlns:r="${REL_NS}">` +
    '<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="24000" windowHeight="14400"/></bookViews>' +
    `<sheets>${sheets}</sheets>${buildDefinedNamesXml(wb)}` +
    // HOP's cached results are only a convenience for other readers: let Excel recalculate on open.
    '<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>'
  );
}

function buildWorkbookRelsXml(sheetCount: number): string {
  const sheetRels = Array.from(
    { length: sheetCount },
    (_, i) => `<Relationship Id="rIdSheet${i + 1}" Type="${REL_NS}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`,
  ).join('');
  return (
    `${XML_DECL}<Relationships xmlns="${PKG_REL_NS}">${sheetRels}` +
    `<Relationship Id="rIdStyles" Type="${REL_NS}/styles" Target="styles.xml"/>` +
    `<Relationship Id="rIdSst" Type="${REL_NS}/sharedStrings" Target="sharedStrings.xml"/></Relationships>`
  );
}

function buildRootRelsXml(): string {
  return (
    `${XML_DECL}<Relationships xmlns="${PKG_REL_NS}">` +
    `<Relationship Id="rId1" Type="${REL_NS}/officeDocument" Target="xl/workbook.xml"/>` +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
    `<Relationship Id="rId3" Type="${REL_NS}/extended-properties" Target="docProps/app.xml"/></Relationships>`
  );
}

function buildContentTypesXml(overrides: readonly string[], defaults: readonly string[]): string {
  return (
    `${XML_DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    `<Default Extension="xml" ContentType="application/xml"/>${[...new Set(defaults)].join('')}${overrides.join('')}</Types>`
  );
}

const BASE_OVERRIDES = [
  '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
  '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
  '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>',
  '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>',
  '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>',
];

function buildSharedStringsXml(strings: readonly string[]): string {
  const items = strings.map((s) => `<si><t xml:space="preserve">${escapeXml(s)}</t></si>`).join('');
  return `${XML_DECL}<sst xmlns="${MAIN_NS}" count="${strings.length}" uniqueCount="${strings.length}">${items}</sst>`;
}

/** Writes the workbook as `.xlsx` and reports the repairs that were needed to keep the file valid for Excel. */
export async function writeXlsx(wb: Workbook): Promise<XlsxWriteResult> {
  const report = createWriteReport();
  const sharedStrings: string[] = [];
  const ssIndex = new Map<string, number>();
  const internString = (text: string): number => {
    const existing = ssIndex.get(text);
    if (existing !== undefined) return existing;
    ssIndex.set(text, sharedStrings.length);
    sharedStrings.push(text);
    return sharedStrings.length - 1;
  };

  const styles = createStyleBook(wb);
  const usedNamesLower = new Set<string>();
  // Names are resolved up front: chart formulas on one sheet may reference another sheet by its file name.
  const safeNames = wb.sheets.map((sheet, i) => sanitizeExcelSheetName(sheet.name, i + 1, usedNamesLower));
  const chartCounters: ChartPartCounters = { drawings: 0, charts: 0 };
  const commentCounters: CommentCounters = { comments: 0, vml: 0 };

  const overrides = [...BASE_OVERRIDES];
  const defaults: string[] = [];
  const sheetEntries: ZipEntryInput[] = [];
  wb.sheets.forEach((_, sheetIndex) => {
    const built = buildSheetParts({ wb, sheetIndex, safeNames, styles, cells: { internString, report }, chartCounters, commentCounters });
    sheetEntries.push(...built.entries);
    overrides.push(...built.overrides);
    defaults.push(...built.defaults);
  });

  const bytes = await writeZipEntries([
    { name: '[Content_Types].xml', data: encoder.encode(buildContentTypesXml(overrides, defaults)) },
    { name: '_rels/.rels', data: encoder.encode(buildRootRelsXml()) },
    { name: 'xl/workbook.xml', data: encoder.encode(buildWorkbookXml(wb, safeNames)) },
    { name: 'xl/_rels/workbook.xml.rels', data: encoder.encode(buildWorkbookRelsXml(wb.sheets.length)) },
    { name: 'xl/styles.xml', data: encoder.encode(styles.toXml()) },
    { name: 'xl/sharedStrings.xml', data: encoder.encode(buildSharedStringsXml(sharedStrings)) },
    { name: 'docProps/core.xml', data: encoder.encode(buildCorePropsXml(wb.title)) },
    { name: 'docProps/app.xml', data: encoder.encode(buildAppPropertiesXml()) },
    ...sheetEntries,
  ]);
  return { bytes, report };
}

export async function writeXlsxBytes(wb: Workbook): Promise<Uint8Array> {
  return (await writeXlsx(wb)).bytes;
}
