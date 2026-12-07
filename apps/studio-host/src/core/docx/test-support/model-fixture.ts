// Test-only builders for format-neutral models (DocModel) fed straight to the DOCX writer.

import {
  DEFAULT_CHAR_FORMAT, DEFAULT_PAGE_SETUP, DEFAULT_PARA_FORMAT, NO_BORDER, type Block, type BoxBorders, type CharFormat,
  type DocModel, type Inline, type ParagraphBlock, type SectionModel, type TableBlock, type TableCell, type TableRow,
} from '../model';

export const char = (overrides: Partial<CharFormat> = {}): CharFormat => ({ ...DEFAULT_CHAR_FORMAT, ...overrides });

export function text(value: string, overrides: Partial<CharFormat> = {}): Inline {
  return { kind: 'text', text: value, char: char(overrides) };
}

export function para(inlines: Inline[] | string, overrides: Partial<ParagraphBlock> = {}): ParagraphBlock {
  return {
    kind: 'paragraph',
    para: { ...DEFAULT_PARA_FORMAT, tabStops: [] },
    inlines: typeof inlines === 'string' ? [text(inlines)] : inlines,
    markChar: char(),
    pageBreakBefore: false,
    list: null,
    outlineLevel: null,
    ...overrides,
  };
}

const LINE = { style: 'solid' as const, width: 12, color: '#000000' };
export const SOLID_BORDERS: BoxBorders = { top: LINE, bottom: LINE, left: LINE, right: LINE };
export const NO_BORDERS: BoxBorders = { top: NO_BORDER, bottom: NO_BORDER, left: NO_BORDER, right: NO_BORDER };

export function cell(col: number, blocks: Block[], overrides: Partial<TableCell> = {}): TableCell {
  return { col, colSpan: 1, rowSpan: 1, blocks, borders: SOLID_BORDERS, fill: null, verticalAlign: 'top', margins: null, ...overrides };
}

export function row(cells: TableCell[], overrides: Partial<TableRow> = {}): TableRow {
  return { height: null, heightRule: 'auto', isHeader: false, cells, ...overrides };
}

export function table(rows: TableRow[], columnWidths: number[], overrides: Partial<TableBlock> = {}): TableBlock {
  return {
    kind: 'table', columnWidths, rows, align: 'left', indentLeft: 0,
    cellMargins: { top: 141, bottom: 141, left: 510, right: 510 }, ...overrides,
  };
}

export function section(blocks: Block[], overrides: Partial<SectionModel> = {}): SectionModel {
  return { page: { ...DEFAULT_PAGE_SETUP }, blocks, header: null, footer: null, ...overrides };
}

export function docModel(sections: SectionModel[], overrides: Partial<DocModel> = {}): DocModel {
  return { sections, lists: [], images: [], ...overrides };
}
