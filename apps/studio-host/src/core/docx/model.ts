// Format-neutral intermediate document model shared by both conversion
// directions:
//
//   DOCX --docx-reader--> DocModel --hwpx-writer--> HWPX   (import, implemented)
//   HWPX --hwpx-reader--> DocModel --docx-writer--> DOCX   (export)
//
// Conventions (both directions MUST follow them):
// - Every length is HWPUNIT (1/7200 inch). Use ./units.ts to convert
//   (twips * 5, EMU / 127, points * 100).
// - Font sizes are points (may be fractional, e.g. 10.5).
// - Colors are uppercase '#RRGGBB'; `null` means "automatic / none".
// - Formatting is fully resolved ("flattened"): readers apply style
//   inheritance and defaults, writers never need a style sheet. Writers may
//   still emit styles; they just must not rely on them for appearance.
// - Page/column breaks inside a paragraph are expressed by splitting the
//   paragraph and setting `pageBreakBefore` on the second half (HWPX only
//   knows paragraph-level page breaks).
// - The model never contains document text in warnings or logs.

export type Color = string;

export type Alignment = 'left' | 'center' | 'right' | 'justify' | 'distribute';
export type UnderlineStyle = 'none' | 'single' | 'double' | 'thick' | 'dotted' | 'dashed' | 'wave';
export type StrikeStyle = 'none' | 'single' | 'double';
export type VerticalPosition = 'baseline' | 'superscript' | 'subscript';

export interface CharFormat {
  /** Font for Latin/other scripts (OOXML ascii/hAnsi, HWPX latin/other/symbol/user). */
  fontLatin: string | null;
  /** Font for Hangul/Hanja/Kana (OOXML eastAsia, HWPX hangul/hanja/japanese). */
  fontEastAsian: string | null;
  sizePt: number;
  bold: boolean;
  italic: boolean;
  underline: UnderlineStyle;
  underlineColor: Color | null;
  strike: StrikeStyle;
  color: Color | null;
  /** Highlight or run shading behind the text. */
  highlight: Color | null;
  verticalPosition: VerticalPosition;
}

export type LineSpacing =
  | { kind: 'percent'; percent: number }
  | { kind: 'exact'; value: number }
  | { kind: 'atLeast'; value: number };

export type TabStopKind = 'left' | 'center' | 'right' | 'decimal';
export type TabLeader = 'none' | 'dot' | 'hyphen' | 'underscore';

export interface TabStop {
  position: number;
  kind: TabStopKind;
  leader: TabLeader;
}

export interface ParaFormat {
  align: Alignment;
  indentLeft: number;
  indentRight: number;
  /** First-line offset relative to indentLeft; negative = hanging indent. */
  firstLine: number;
  spaceBefore: number;
  spaceAfter: number;
  lineSpacing: LineSpacing;
  keepWithNext: boolean;
  keepLines: boolean;
  widowControl: boolean;
  tabStops: TabStop[];
}

export type NumberFormat =
  | 'decimal' | 'decimalZero' | 'upperRoman' | 'lowerRoman' | 'upperLetter' | 'lowerLetter'
  | 'circledDecimal' | 'ganada' | 'chosung' | 'hanjaNumber' | 'koreanCounting' | 'bullet' | 'none';

export interface ListLevel {
  kind: 'number' | 'bullet';
  format: NumberFormat;
  /**
   * Label template using Word placeholders `%1`..`%9` (level numbers, 1-based),
   * e.g. '%1.' or '%1.%2)'. For bullets this is the bullet character.
   */
  template: string;
  start: number;
  /** Label character formatting override; null = paragraph's own formatting. */
  labelChar: Partial<CharFormat> | null;
}

export interface ListDefinition {
  id: string;
  /** Up to 9 levels (index = level). */
  levels: ListLevel[];
}

export interface ListMembership {
  listId: string;
  level: number;
}

export interface TextInline { kind: 'text'; text: string; char: CharFormat }
export interface TabInline { kind: 'tab'; char: CharFormat }
export interface LineBreakInline { kind: 'lineBreak'; char: CharFormat }

export type ImageWrap = 'square' | 'tight' | 'topAndBottom' | 'behindText' | 'inFrontOfText';
export type AnchorRelation = 'paper' | 'page' | 'column' | 'paragraph';

export interface ImageAnchor {
  horzRelTo: AnchorRelation;
  vertRelTo: AnchorRelation;
  horzAlign: 'left' | 'center' | 'right' | null;
  vertAlign: 'top' | 'center' | 'bottom' | null;
  horzOffset: number;
  vertOffset: number;
  wrap: ImageWrap;
}

export interface ImageInline {
  kind: 'image';
  imageId: string;
  width: number;
  height: number;
  /** null = inline with text (treat as character). */
  anchor: ImageAnchor | null;
  char: CharFormat;
}

/** Live page number / page count (export only; DOCX import keeps the cached text). */
export interface FieldInline { kind: 'field'; field: 'page' | 'numPages'; char: CharFormat }
/** Footnote/endnote anchored here (export only; DOCX import flattens notes into text). */
export interface NoteInline { kind: 'note'; note: 'footnote' | 'endnote'; blocks: Block[]; char: CharFormat }

export type Inline = TextInline | TabInline | LineBreakInline | ImageInline | FieldInline | NoteInline;

export interface ParagraphBlock {
  kind: 'paragraph';
  para: ParaFormat;
  inlines: Inline[];
  /** Formatting of the paragraph mark (decides the height of empty paragraphs). */
  markChar: CharFormat;
  pageBreakBefore: boolean;
  list: ListMembership | null;
  /** Outline/heading level 0..8 when the paragraph is a heading, otherwise null. */
  outlineLevel: number | null;
}

export type BorderStyle = 'none' | 'solid' | 'double' | 'dotted' | 'dashed' | 'dashDot' | 'thickThin' | 'thinThick' | 'wave';

export interface BorderLine {
  style: BorderStyle;
  /** Line thickness in HWPUNIT. */
  width: number;
  color: Color;
}

export interface BoxBorders {
  top: BorderLine;
  bottom: BorderLine;
  left: BorderLine;
  right: BorderLine;
}

export interface BoxMargins {
  top: number;
  bottom: number;
  left: number;
  right: number;
}

export interface TableCell {
  /** Grid column index of the cell's first column. */
  col: number;
  colSpan: number;
  rowSpan: number;
  blocks: Block[];
  borders: BoxBorders;
  fill: Color | null;
  verticalAlign: 'top' | 'center' | 'bottom';
  /** null = use the table's default cell margins. */
  margins: BoxMargins | null;
}

export interface TableRow {
  /** Row height; null = automatic. */
  height: number | null;
  heightRule: 'auto' | 'atLeast' | 'exact';
  isHeader: boolean;
  /** Cells covered by a vertical merge are omitted (rowSpan on the origin cell covers them). */
  cells: TableCell[];
}

export interface TableBlock {
  kind: 'table';
  columnWidths: number[];
  rows: TableRow[];
  align: 'left' | 'center' | 'right';
  indentLeft: number;
  cellMargins: BoxMargins;
}

export type Block = ParagraphBlock | TableBlock;

/**
 * Page geometry with word-processor (OOXML/CSS-like) semantics:
 * - marginTop/marginBottom: page edge -> body text.
 * - marginHeader: top page edge -> top of the header.
 * - marginFooter: bottom page edge -> bottom of the footer.
 * HWPX stores header/footer *heights* instead; the HWPX writer converts
 * (hwp.top = marginHeader, hwp.header = marginTop - marginHeader, and the
 * same for the bottom), and an HWPX reader must apply the inverse.
 */
export interface PageSetup {
  /** Physical page width/height as seen by the reader (landscape => width > height). */
  width: number;
  height: number;
  landscape: boolean;
  marginLeft: number;
  marginRight: number;
  marginTop: number;
  marginBottom: number;
  marginHeader: number;
  marginFooter: number;
  marginGutter: number;
  columns: number;
  columnGap: number;
}

export interface SectionModel {
  page: PageSetup;
  blocks: Block[];
  /** Default (all pages) header/footer content; null = none. */
  header: Block[] | null;
  footer: Block[] | null;
}

/** emf/wmf/tiff only occur on export (HWPX BinData); DOCX import skips them. */
export type ImageFormat = 'png' | 'jpeg' | 'gif' | 'bmp' | 'emf' | 'wmf' | 'tiff';

export interface ImageAsset {
  id: string;
  format: ImageFormat;
  bytes: Uint8Array;
}

export interface DocModel {
  sections: SectionModel[];
  lists: ListDefinition[];
  images: ImageAsset[];
}

export const DEFAULT_CHAR_FORMAT: Readonly<CharFormat> = Object.freeze({
  fontLatin: null,
  fontEastAsian: null,
  sizePt: 10,
  bold: false,
  italic: false,
  underline: 'none',
  underlineColor: null,
  strike: 'none',
  color: null,
  highlight: null,
  verticalPosition: 'baseline',
});

export const DEFAULT_PARA_FORMAT: Readonly<ParaFormat> = Object.freeze({
  align: 'left',
  indentLeft: 0,
  indentRight: 0,
  firstLine: 0,
  spaceBefore: 0,
  spaceAfter: 0,
  lineSpacing: Object.freeze({ kind: 'percent', percent: 100 }) as LineSpacing,
  keepWithNext: false,
  keepLines: false,
  widowControl: true,
  tabStops: [],
});

export const NO_BORDER: Readonly<BorderLine> = Object.freeze({ style: 'none', width: 0, color: '#000000' });

/** A4 portrait with Word's default 1-inch margins. */
export const DEFAULT_PAGE_SETUP: Readonly<PageSetup> = Object.freeze({
  width: 59528,
  height: 84186,
  landscape: false,
  marginLeft: 7200,
  marginRight: 7200,
  marginTop: 7200,
  marginBottom: 7200,
  marginHeader: 3540,
  marginFooter: 3540,
  marginGutter: 0,
  columns: 1,
  columnGap: 0,
});
