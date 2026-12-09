export const TWIP_TO_HWP = 5;
export const EMU_PER_HWP = 127;
export const HALF_PT_TO_HWP = 50;
export const PX_TO_HWP = 75;

export interface DocxRunStyle {
  fontFamily?: string;
  fontSizeHu?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strikethrough?: boolean;
  textColor?: string;
  highlightColor?: string;
  superscript?: boolean;
  subscript?: boolean;
}

export interface DocxImage {
  bytes: Uint8Array;
  ext: 'png' | 'jpg' | 'gif' | 'webp' | 'bmp';
  widthHu: number;
  heightHu: number;
  natWidthPx: number;
  natHeightPx: number;
  alt: string;
}

export interface DocxRun {
  text: string;
  style: DocxRunStyle;
  image?: DocxImage;
}

export type DocxAlignment = 'left' | 'center' | 'right' | 'justify';

export interface DocxParagraphStyle {
  alignment?: DocxAlignment;
  lineSpacingPercent?: number;
  spacingBeforeHu?: number;
  spacingAfterHu?: number;
  marginLeftHu?: number;
  marginRightHu?: number;
  indentHu?: number;
  pageBreakBefore?: boolean;
  listType?: 'bullet' | 'number';
  listLevel?: number;
}

export interface DocxParagraph {
  kind: 'paragraph';
  style: DocxParagraphStyle;
  runs: DocxRun[];
  /** the run look the paragraph style gives text typed into it (used for an empty paragraph) */
  baseRun?: DocxRunStyle;
}

export interface DocxTableCell {
  colSpan: number;
  rowSpan: number;
  mergedSkip: boolean;
  fillColor?: string;
  verticalAlign?: 'top' | 'center' | 'bottom';
  paragraphs: DocxParagraph[];
}

export interface DocxTableRow {
  cells: DocxTableCell[];
}

export interface DocxTable {
  kind: 'table';
  rows: DocxTableRow[];
}

export type DocxBlock = DocxParagraph | DocxTable;

export interface DocxPageSetup {
  widthHu: number;
  heightHu: number;
  marginLeftHu: number;
  marginRightHu: number;
  marginTopHu: number;
  marginBottomHu: number;
  marginHeaderHu: number;
  marginFooterHu: number;
  landscape: boolean;
}

export interface DocxDocument {
  pageSetup: DocxPageSetup;
  blocks: DocxBlock[];
  /** the document's own default run / paragraph look (`w:docDefaults` over the built-in Normal) */
  defaults?: DocxStylePreset;
}

export interface DocxStylePreset {
  run: DocxRunStyle;
  para: DocxParagraphStyle;
}

export const DEFAULT_DOCX_PAGE_SETUP: DocxPageSetup = {
  widthHu: 59528,
  heightHu: 84188,
  marginLeftHu: 7200,
  marginRightHu: 7200,
  marginTopHu: 7200,
  marginBottomHu: 7200,
  marginHeaderHu: 3600,
  marginFooterHu: 3600,
  landscape: false,
};

export const HIGHLIGHT_TO_HEX: Record<string, string> = {
  yellow: '#ffff00',
  green: '#00ff00',
  cyan: '#00ffff',
  magenta: '#ff00ff',
  blue: '#0000ff',
  red: '#ff0000',
  darkBlue: '#000080',
  darkCyan: '#008080',
  darkGreen: '#008000',
  darkMagenta: '#800080',
  darkRed: '#800000',
  darkYellow: '#808000',
  darkGray: '#808080',
  lightGray: '#d3d3d3',
  black: '#000000',
};

export function hexToHighlightName(hex: string): string | null {
  const normalized = hex.trim().toLowerCase();
  if (!normalized || normalized === '#ffffff' || normalized === 'none') return null;
  for (const [name, value] of Object.entries(HIGHLIGHT_TO_HEX)) {
    if (value === normalized) return name;
  }
  return 'yellow';
}

export const BUILTIN_DOCX_STYLES: Record<string, DocxStylePreset> = {
  Normal: {
    run: { fontFamily: '맑은 고딕', fontSizeHu: 1100 },
    para: { alignment: 'left', lineSpacingPercent: 115 },
  },
  Title: {
    run: { fontFamily: '맑은 고딕', fontSizeHu: 2600, bold: true, textColor: '#1f4e79' },
    para: { alignment: 'left', spacingAfterHu: 1600, lineSpacingPercent: 115 },
  },
  Subtitle: {
    run: { fontFamily: '맑은 고딕', fontSizeHu: 1400, italic: true, textColor: '#595959' },
    para: { alignment: 'left', spacingAfterHu: 1200 },
  },
  Heading1: {
    run: { fontFamily: '맑은 고딕', fontSizeHu: 2000, bold: true, textColor: '#1f4e79' },
    para: { alignment: 'left', spacingBeforeHu: 1600, spacingAfterHu: 800, lineSpacingPercent: 115 },
  },
  Heading2: {
    run: { fontFamily: '맑은 고딕', fontSizeHu: 1600, bold: true, textColor: '#2e75b6' },
    para: { alignment: 'left', spacingBeforeHu: 1200, spacingAfterHu: 600, lineSpacingPercent: 115 },
  },
  Heading3: {
    run: { fontFamily: '맑은 고딕', fontSizeHu: 1300, bold: true, textColor: '#1f3864' },
    para: { alignment: 'left', spacingBeforeHu: 1000, spacingAfterHu: 400, lineSpacingPercent: 115 },
  },
};

export function normalizeHexColor(value: string | undefined): string | undefined {
  if (!value) return undefined;
  const cleaned = value.trim().replace(/^#/, '');
  if (!/^[0-9a-fA-F]{6}$/.test(cleaned)) return undefined;
  return `#${cleaned.toLowerCase()}`;
}

export function imageExtensionFromTarget(pathOrMime: string): 'png' | 'jpg' | 'gif' | 'webp' | 'bmp' {
  const lower = pathOrMime.toLowerCase();
  if (lower.includes('jpeg') || lower.endsWith('.jpg') || lower.endsWith('.jpeg')) return 'jpg';
  if (lower.includes('gif') || lower.endsWith('.gif')) return 'gif';
  if (lower.includes('webp') || lower.endsWith('.webp')) return 'webp';
  if (lower.includes('bmp') || lower.endsWith('.bmp')) return 'bmp';
  return 'png';
}

export function mimeForImageExt(ext: string): string {
  switch (ext.toLowerCase()) {
    case 'jpg':
    case 'jpeg':
      return 'image/jpeg';
    case 'gif':
      return 'image/gif';
    case 'webp':
      return 'image/webp';
    case 'bmp':
      return 'image/bmp';
    default:
      return 'image/png';
  }
}

export function readImageDimensions(
  bytes: Uint8Array,
  ext: string,
): { widthPx: number; heightPx: number } {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (ext === 'png' && bytes.length >= 24 && bytes[0] === 0x89 && bytes[1] === 0x50) {
    return {
      widthPx: Math.max(1, view.getUint32(16, false)),
      heightPx: Math.max(1, view.getUint32(20, false)),
    };
  }
  if (ext === 'gif' && bytes.length >= 10 && bytes[0] === 0x47 && bytes[1] === 0x49) {
    return {
      widthPx: Math.max(1, view.getUint16(6, true)),
      heightPx: Math.max(1, view.getUint16(8, true)),
    };
  }
  if ((ext === 'jpg' || ext === 'jpeg') && bytes.length >= 4 && bytes[0] === 0xff && bytes[1] === 0xd8) {
    let i = 2;
    while (i + 9 < bytes.length) {
      if (bytes[i] !== 0xff) break;
      const marker = bytes[i + 1];
      const len = view.getUint16(i + 2, false);
      if ((marker === 0xc0 || marker === 0xc1 || marker === 0xc2) && i + 9 <= bytes.length) {
        return {
          heightPx: Math.max(1, view.getUint16(i + 5, false)),
          widthPx: Math.max(1, view.getUint16(i + 7, false)),
        };
      }
      if (len < 2) break;
      i += 2 + len;
    }
  }
  return { widthPx: 320, heightPx: 240 };
}
