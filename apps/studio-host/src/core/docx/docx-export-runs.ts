import { toCodePoints } from '../text-units';
import { hexToHighlightName } from './docx-model';
import { escapeXml, stripIllegalXmlChars } from './xml';

export function parseJsonValue<T>(raw: unknown, fallback: T): T {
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

export function normalizeSixHexUpper(value: unknown): string | null {
  if (typeof value !== 'string') return null;
  const cleaned = value.trim().replace(/^#/, '');
  return /^[0-9a-fA-F]{6}$/.test(cleaned) ? cleaned.toUpperCase() : null;
}

export function serializeRunProps(props: Record<string, unknown>): string {
  // ECMA-376 CT_RPr element order:
  // rFonts -> b/bCs -> i/iCs -> strike -> color -> sz/szCs -> highlight -> u -> vertAlign
  const parts: string[] = [];
  const font = typeof props.fontFamily === 'string' && props.fontFamily.trim() ? props.fontFamily.trim() : null;
  if (font) {
    const escaped = escapeXml(font);
    parts.push(`<w:rFonts w:ascii="${escaped}" w:hAnsi="${escaped}" w:eastAsia="${escaped}" w:cs="${escaped}"/>`);
  }
  if (props.bold === true) parts.push('<w:b/><w:bCs/>');
  if (props.italic === true) parts.push('<w:i/><w:iCs/>');
  if (props.strikethrough === true) parts.push('<w:strike/>');

  const color = normalizeSixHexUpper(props.textColor);
  if (color && color !== '000000') {
    parts.push(`<w:color w:val="${color}"/>`);
  }
  const fontSize = Number(props.fontSize ?? 0);
  if (fontSize > 0) {
    const halfPt = Math.max(2, Math.round(fontSize / 50));
    parts.push(`<w:sz w:val="${halfPt}"/><w:szCs w:val="${halfPt}"/>`);
  }
  const hlHex = typeof props.shadeColor === 'string' ? props.shadeColor : '';
  const hlName = hlHex ? hexToHighlightName(hlHex) : null;
  if (hlName) parts.push(`<w:highlight w:val="${hlName}"/>`);
  if (props.underline === true) parts.push('<w:u w:val="single"/>');
  if (props.superscript === true) parts.push('<w:vertAlign w:val="superscript"/>');
  else if (props.subscript === true) parts.push('<w:vertAlign w:val="subscript"/>');

  return parts.length > 0 ? `<w:rPr>${parts.join('')}</w:rPr>` : '';
}

export function serializeTextRun(text: string, props: Record<string, unknown>): string {
  const clean = stripIllegalXmlChars(text.replace(/[\u0000-\u0008\u000b-\u001f￼]/g, ''));
  if (!clean) return '';
  const rPr = serializeRunProps(props);
  const segments = clean.split('\t');
  const inner = segments
    .map((seg, idx) => {
      const tXml = seg ? `<w:t xml:space="preserve">${escapeXml(seg)}</w:t>` : '';
      return idx === 0 ? tXml : `<w:tab/>${tXml}`;
    })
    .join('');
  return `<w:r>${rPr}${inner}</w:r>`;
}

/** An inline picture of a paragraph: `position` is the code point offset of the text it follows. */
export interface PictureSlot {
  position: number;
  xml: string;
}

/**
 * Serialise the text runs of a paragraph and weave its pictures in at the text position they are anchored to.
 * Run offsets and picture positions are engine offsets (Unicode code points), so the text is sliced by code point,
 * never by UTF-16 unit.
 */
export function serializeParagraphRuns(
  text: string,
  runs: Array<{ startOffset: number; endOffset: number }>,
  propsOfRun: (run: { startOffset: number; endOffset: number }) => Record<string, unknown>,
  pictures: PictureSlot[],
): string[] {
  const chars = toCodePoints(text);
  const total = chars.length;
  const pending = pictures
    .map((picture, order) => ({ ...picture, order, position: Math.max(0, Math.min(total, picture.position)) }))
    .sort((a, b) => a.position - b.position || a.order - b.order);
  const out: string[] = [];
  let next = 0;
  const flushPicturesUpTo = (position: number) => {
    while (next < pending.length && pending[next].position <= position) out.push(pending[next++].xml);
  };

  for (const run of runs) {
    const start = Math.max(0, Math.min(total, run.startOffset));
    const end = Math.max(start, Math.min(total, run.endOffset));
    if (end <= start) continue;
    flushPicturesUpTo(start);
    const props = propsOfRun(run);
    let cursor = start;
    while (next < pending.length && pending[next].position < end) {
      const at = pending[next].position;
      if (at > cursor) out.push(serializeTextRun(chars.slice(cursor, at).join(''), props));
      cursor = at;
      flushPicturesUpTo(at);
    }
    out.push(serializeTextRun(chars.slice(cursor, end).join(''), props));
  }
  flushPicturesUpTo(Number.POSITIVE_INFINITY);
  return out.filter(Boolean);
}

/** Runs of one table-cell paragraph, split wherever the character properties change. */
export function serializeCellRuns(
  text: string,
  propsAt: ((offset: number) => Record<string, unknown>) | undefined,
): string {
  if (!text) return '';
  if (!propsAt) return serializeTextRun(text, {});
  const chars = toCodePoints(text);
  // Long cell text: sampling the character properties of every character is not worth it; use the first run.
  if (chars.length > 512) return serializeTextRun(text, propsAt(0));

  let out = '';
  let runStart = 0;
  let runProps = propsAt(0);
  let runSig = serializeRunProps(runProps);
  for (let offset = 1; offset < chars.length; offset += 1) {
    const nextProps = propsAt(offset);
    const nextSig = serializeRunProps(nextProps);
    if (nextSig !== runSig) {
      out += serializeTextRun(chars.slice(runStart, offset).join(''), runProps);
      runStart = offset;
      runProps = nextProps;
      runSig = nextSig;
    }
  }
  out += serializeTextRun(chars.slice(runStart).join(''), runProps);
  return out;
}
