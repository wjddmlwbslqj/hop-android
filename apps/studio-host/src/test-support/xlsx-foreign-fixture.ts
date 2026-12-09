import { writeZipEntries, type ZipEntryInput } from '../core/docx/zip';

/**
 * Hand-written `.xlsx` packages in the shapes foreign applications produce (shared formulas, `_xlfn.` names,
 * hidden rows, comments, pictures ...). Test-only: lets the reader/writer tests control every byte of the input.
 */

const encoder = new TextEncoder();
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

export interface ForeignSheet {
  name: string;
  /** everything inside `<worksheet>` */
  body: string;
  /** relationships of the sheet part: `[id, type suffix, target]` */
  rels?: Array<[string, string, string]>;
  state?: 'hidden' | 'veryHidden';
}

export interface ForeignPackage {
  sheets: ForeignSheet[];
  sharedStrings?: string[];
  /** inside `<styleSheet>` (default: one default cell format) */
  styles?: string;
  /** extra top-level children of `<workbook>` after `<sheets>` (definedNames, workbookProtection ...) */
  workbookExtra?: string;
  /** additional parts by package name */
  parts?: Record<string, string | Uint8Array>;
  contentTypeOverrides?: string[];
}

const DEFAULT_STYLES =
  '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
  '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
  '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
  '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
  '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>';

function relsXml(rels: Array<[string, string, string]>): string {
  const body = rels.map(([id, type, target]) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${target}"/>`).join('');
  return `${DECL}<Relationships xmlns="${PKG}">${body}</Relationships>`;
}

export async function buildForeignXlsx(pkg: ForeignPackage): Promise<Uint8Array> {
  const entries: ZipEntryInput[] = [];
  const add = (name: string, data: string | Uint8Array) => entries.push({ name, data: typeof data === 'string' ? encoder.encode(data) : data });
  const sheetRefs = pkg.sheets.map((s, i) => `<sheet name="${s.name}" sheetId="${i + 1}"${s.state ? ` state="${s.state}"` : ''} r:id="rId${i + 1}"/>`).join('');
  const overrides = [
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
    ...pkg.sheets.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`),
    ...(pkg.contentTypeOverrides ?? []),
  ];
  add('[Content_Types].xml', `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>${overrides.join('')}</Types>`);
  add('_rels/.rels', relsXml([['rId1', 'officeDocument', 'xl/workbook.xml']]));
  add('xl/workbook.xml', `${DECL}<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets>${sheetRefs}</sheets>${pkg.workbookExtra ?? ''}</workbook>`);
  add('xl/_rels/workbook.xml.rels', relsXml(pkg.sheets.map((_, i): [string, string, string] => [`rId${i + 1}`, 'worksheet', `worksheets/sheet${i + 1}.xml`])));
  add('xl/styles.xml', `${DECL}<styleSheet xmlns="${MAIN}">${pkg.styles ?? DEFAULT_STYLES}</styleSheet>`);
  if (pkg.sharedStrings) {
    add('xl/sharedStrings.xml', `${DECL}<sst xmlns="${MAIN}">${pkg.sharedStrings.map((s) => `<si><t>${s}</t></si>`).join('')}</sst>`);
  }
  pkg.sheets.forEach((sheet, i) => {
    add(`xl/worksheets/sheet${i + 1}.xml`, `${DECL}<worksheet xmlns="${MAIN}" xmlns:r="${REL}">${sheet.body}</worksheet>`);
    if (sheet.rels) add(`xl/worksheets/_rels/sheet${i + 1}.xml.rels`, relsXml(sheet.rels));
  });
  for (const [name, data] of Object.entries(pkg.parts ?? {})) add(name, data);
  return writeZipEntries(entries);
}
