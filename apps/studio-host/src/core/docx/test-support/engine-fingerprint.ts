// Test-only: engine-level summary of a loaded document (text, formatting,
// tables, pictures, pages) used to compare conversions with each other.

import { json, paragraphText, type HwpDocument } from './wasm-engine';

const CHAR_KEYS = [
  'fontFamily', 'fontSize', 'bold', 'italic', 'underline', 'strikethrough', 'textColor', 'shadeColor', 'subscript', 'superscript',
] as const;
const PARA_KEYS = [
  'alignment', 'lineSpacing', 'lineSpacingType', 'marginLeft', 'marginRight', 'indent', 'spacingBefore', 'spacingAfter',
  'headType', 'paraLevel', 'pageBreakBefore',
] as const;
const PAGE_KEYS = ['width', 'height', 'landscape', 'marginLeft', 'marginRight', 'marginTop', 'marginBottom', 'marginHeader', 'marginFooter'] as const;

export interface RunSummary { length: number; char: Record<string, unknown> }
export interface ParagraphSummary { text: string; para: Record<string, unknown>; runs: RunSummary[] }
export interface CellSummary { row: number; col: number; rowSpan: number; colSpan: number; text: string }
export interface TableSummary { rows: number; cols: number; cells: CellSummary[] }
export interface PictureSummary { width: number; height: number; treatAsChar: boolean }

export interface DocumentFingerprint {
  pages: number;
  pageDefs: Array<Record<string, unknown>>;
  paragraphs: ParagraphSummary[][];
  tables: TableSummary[];
  pictures: PictureSummary[];
}

interface Control { ctrlId: string; para: number; controlIndex: number; props: Record<string, number> }

function pick(source: Record<string, unknown>, keys: readonly string[]): Record<string, unknown> {
  return Object.fromEntries(keys.map((key) => [key, source[key]]));
}

/** Character formatting of a body paragraph, as runs of identical formatting. */
function paragraphRuns(doc: HwpDocument, section: number, para: number, length: number): RunSummary[] {
  const runs: RunSummary[] = [];
  for (let offset = 0; offset < length; offset += 1) {
    const char = pick(json(doc.getCharPropertiesAt(section, para, offset)), CHAR_KEYS);
    const last = runs[runs.length - 1];
    if (last && JSON.stringify(last.char) === JSON.stringify(char)) last.length += 1;
    else runs.push({ length: 1, char });
  }
  return runs;
}

function sectionParagraphs(doc: HwpDocument, section: number): ParagraphSummary[] {
  const out: ParagraphSummary[] = [];
  for (let para = 0; para < doc.getParagraphCount(section); para += 1) {
    const text = paragraphText(doc, section, para);
    out.push({
      text,
      para: pick(json(doc.getParaPropertiesAt(section, para)), PARA_KEYS),
      runs: paragraphRuns(doc, section, para, doc.getParagraphLength(section, para)),
    });
  }
  return out;
}

function tableSummary(doc: HwpDocument, section: number, control: Control): TableSummary {
  const dims = json<{ rowCount: number; colCount: number; cellCount: number }>(doc.getTableDimensions(section, control.para, control.controlIndex));
  const cells: CellSummary[] = [];
  for (let index = 0; index < dims.cellCount; index += 1) {
    const info = json<CellSummary>(doc.getCellInfo(section, control.para, control.controlIndex, index));
    const text = doc.getTextInCell(section, control.para, control.controlIndex, index, 0, 0, 200);
    cells.push({ row: info.row, col: info.col, rowSpan: info.rowSpan, colSpan: info.colSpan, text });
  }
  return { rows: dims.rowCount, cols: dims.colCount, cells };
}

/** Body text, formatting and pagination of every section. */
export function textFingerprint(doc: HwpDocument): DocumentFingerprint {
  const sectionCount = doc.getSectionCount();
  const result: DocumentFingerprint = { pages: doc.pageCount(), pageDefs: [], paragraphs: [], tables: [], pictures: [] };
  for (let section = 0; section < sectionCount; section += 1) {
    result.pageDefs.push(pick(json(doc.getPageDef(section)), PAGE_KEYS));
    result.paragraphs.push(sectionParagraphs(doc, section));
  }
  return result;
}

/**
 * `textFingerprint` plus tables and pictures. The engine's control chain
 * carries no section index, so compared documents must keep their tables and
 * pictures in the first section.
 */
export function fingerprint(doc: HwpDocument): DocumentFingerprint {
  const result = textFingerprint(doc);
  for (const control of json<Control[]>(doc.getControls())) {
    if (control.ctrlId === 'tbl') result.tables.push(tableSummary(doc, 0, control));
    if (control.ctrlId === 'gso') {
      const picture = pictureSummary(doc, control);
      if (picture) result.pictures.push(picture);
    }
  }
  return result;
}

function pictureSummary(doc: HwpDocument, control: Control): PictureSummary | null {
  try {
    const props = json<{ width: number; height: number; treatAsChar: boolean }>(doc.getPictureProperties(0, control.para, control.controlIndex));
    return { width: props.width, height: props.height, treatAsChar: props.treatAsChar };
  } catch {
    return null; // drawing shapes are not pictures
  }
}
