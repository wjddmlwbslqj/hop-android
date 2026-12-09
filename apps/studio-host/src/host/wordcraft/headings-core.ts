export interface DocumentHeading {
  id: string;
  sectionIndex: number;
  paragraphIndex: number;
  level: 1 | 2 | 3;
  text: string;
  autoDetected: boolean;
}

export interface HeadingsWasmLike {
  doc?: HeadingsWasmLike;
  pageCount: number;
  getSectionCount?(): number;
  getParagraphCount(sec: number): number;
  getParagraphLength(sec: number, para: number): number;
  getTextRange(sec: number, para: number, start: number, count: number): string;
  getCharPropertiesAt?(sec: number, para: number, offset: number): unknown;
  /** Paragraph properties (JSON); `headType` tells list items (Bullet / Number) from plain paragraphs. */
  getParaPropertiesAt?(sec: number, para: number): unknown;
}

const NUMBERED_SECTION_RE =
  /^(제\s*\d+\s*[장절조항]|[IVXLCDM]+\.\s+\S|\d+(\.\d+){1,2}\.?\s+\S|\d+\.\s+\S|[가-하]\.\s+\S)/;

function parseJsonValue<T>(raw: unknown, fallback: T): T {
  if (raw === undefined || raw === null) return fallback;
  if (typeof raw === 'string') {
    try {
      return JSON.parse(raw) as T;
    } catch {
      return fallback;
    }
  }
  return raw as T;
}

// A bullet glyph or dash typed in front of the text: the line is a list item, not a heading.
const LEADING_LIST_GLYPH_RE = /^(?:[•◦▪▫●○■□◆◇▶▷►‣⁃·※✓✔➢➤➔→]|[-–—*+]\s)/;
const LIST_HEAD_TYPES = new Set(['Bullet', 'Number']);

/** The engine says this paragraph is a bullet / numbered list item. Unreadable paragraphs are plain ones. */
function isListItem(doc: HeadingsWasmLike, sec: number, para: number): boolean {
  try {
    const props = parseJsonValue<{ headType?: unknown }>(doc.getParaPropertiesAt?.(sec, para), {});
    return typeof props.headType === 'string' && LIST_HEAD_TYPES.has(props.headType);
  } catch {
    return false;
  }
}

function classifyHeading(
  text: string,
  fontSizeHu: number,
  bold: boolean,
  autoDetect: boolean,
  isListed: () => boolean = () => false,
): { level: 1 | 2 | 3; autoDetected: boolean } | null {
  if (!text || text.length > 140) return null;

  if (fontSizeHu >= 1800) return { level: 1, autoDetected: false };
  if (fontSizeHu >= 1500) return { level: 2, autoDetected: false };
  if (fontSizeHu >= 1250 && bold) return { level: 3, autoDetected: false };

  if (!autoDetect) return null;

  if (/^(제\s*\d+\s*장|[IVXLCDM]+\.\s)/.test(text)) {
    return { level: 1, autoDetected: true };
  }
  if (/^\d+\.\d+\.\d+\.?\s+\S/.test(text)) {
    return { level: 3, autoDetected: true };
  }
  if (/^\d+\.\d+\.?\s+\S/.test(text) || /^제\s*\d+\s*절/.test(text)) {
    return { level: 2, autoDetected: true };
  }
  if (NUMBERED_SECTION_RE.test(text) && text.length <= 80 && !/[.?!다요]$/.test(text)) {
    return { level: 2, autoDetected: true };
  }
  // Bold + short is only a guess: a bold bullet / numbered item ("Price: low") is a list item, and the
  // outline keeps it as a bullet under its heading instead of turning every such item into a slide.
  if (bold && text.length <= 64 && !/[.?!다요]$/.test(text) && !LEADING_LIST_GLYPH_RE.test(text) && !isListed()) {
    return { level: 3, autoDetected: true };
  }
  return null;
}

export function extractDocumentHeadings(
  wasm: HeadingsWasmLike,
  options: { autoDetect?: boolean } = {},
): DocumentHeading[] {
  if ((wasm.pageCount || 0) === 0) return [];
  const autoDetect = options.autoDetect !== false;
  const doc = wasm.doc ?? wasm;
  const sectionCount = Math.max(1, doc.getSectionCount?.() ?? 1);
  const headings: DocumentHeading[] = [];

  for (let sec = 0; sec < sectionCount; sec += 1) {
    const paraCount = doc.getParagraphCount?.(sec) ?? 0;
    for (let para = 0; para < paraCount; para += 1) {
      const len = doc.getParagraphLength?.(sec, para) ?? 0;
      if (len <= 0) continue;
      const raw = doc.getTextRange?.(sec, para, 0, Math.min(len, 220)) ?? '';
      const text = raw.replace(/[\u0000-\u0008\u000b-\u001f\ufffc\r\n]+/g, ' ').trim();
      if (!text) continue;

      const props = parseJsonValue<{ fontSize?: number; bold?: boolean }>(
        doc.getCharPropertiesAt?.(sec, para, 0),
        {},
      );
      const fontSizeHu = Number(props.fontSize ?? 1100);
      const bold = props.bold === true;
      const match = classifyHeading(text, fontSizeHu, bold, autoDetect, () => isListItem(doc, sec, para));
      if (!match) continue;

      headings.push({
        id: `${sec}:${para}`,
        sectionIndex: sec,
        paragraphIndex: para,
        level: match.level,
        text,
        autoDetected: match.autoDetected,
      });
    }
  }

  return headings;
}

export function hasChildHeading(headings: readonly DocumentHeading[], index: number): boolean {
  const current = headings[index];
  const next = headings[index + 1];
  return Boolean(current && next && next.level > current.level);
}

export function visibleHeadingIndices(
  headings: readonly DocumentHeading[],
  collapsedIds: ReadonlySet<string>,
): number[] {
  const visible: number[] = [];
  const stack: DocumentHeading[] = [];
  for (let i = 0; i < headings.length; i += 1) {
    const h = headings[i];
    while (stack.length > 0 && stack[stack.length - 1].level >= h.level) {
      stack.pop();
    }
    if (stack.every((ancestor) => !collapsedIds.has(ancestor.id))) {
      visible.push(i);
    }
    stack.push(h);
  }
  return visible;
}
