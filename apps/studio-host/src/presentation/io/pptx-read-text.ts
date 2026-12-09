/**
 * Text bodies of DrawingML shapes for the PPTX reader (pure): paragraphs, runs, bullets, indent level, line spacing.
 *
 * Everything the writer emits is read back (fractional sizes, `a:br` line breaks, `a:lnSpc`, fonts, strike/underline),
 * and runs the writer split only to carry a line break are merged again, so a HOP save -> reopen cycle keeps the
 * paragraphs as they were.
 */
import { attr, childElements, firstChild, textContent, type XmlElement } from '../../core/docx/xml';
import type { TextAlign, TextParagraph, TextRun } from '../model/slide-model';
import { resolveColor, type SchemeColors } from './pptx-read-color';
import type { InheritedText, PlaceholderText } from './pptx-read-context';

export interface TextReadStyle {
  scheme: SchemeColors;
  /** Colour of a run that names none (the theme's text colour, or the style font colour of a shape). */
  defaultColor: string;
  /** The `p:ph` of the shape when it is a placeholder, and where its inherited formatting comes from. */
  placeholder?: XmlElement | null;
  inherit?: PlaceholderText;
}

export interface ParsedText {
  paragraphs: TextParagraph[];
  /** Translucency of the first translucent run colour (0..1), used as the element opacity of a fill-less text box. */
  alpha?: number;
}

const DEFAULT_FONT_SIZE = 16;
const DEFAULT_FONT = '맑은 고딕';
const MAX_LEVEL = 8;

const round2 = (value: number): number => Math.round(value * 100) / 100;
export const isOn = (value: string | undefined): boolean => value === '1' || value === 'true';

export function parseAlign(val?: string): TextAlign {
  if (val === 'ctr' || val === 'center') return 'center';
  if (val === 'r' || val === 'right') return 'right';
  return 'left';
}

function fontSizeOf(rPr: XmlElement | null | undefined, fallback = DEFAULT_FONT_SIZE): number {
  const sz = Number(attr(rPr, 'sz'));
  return Number.isFinite(sz) && sz > 0 ? round2(sz / 100) : fallback;
}

/** First usable typeface of the East Asian / Latin font elements (theme references such as `+mn-lt` are not names). */
function fontFamilyOf(rPr: XmlElement | null | undefined): string {
  for (const tag of ['ea', 'latin'] as const) {
    const face = attr(firstChild(rPr, tag), 'typeface');
    if (face && !face.startsWith('+')) return face;
  }
  return DEFAULT_FONT;
}

function readRun(node: XmlElement, text: string, style: TextReadStyle, inherited: InheritedText): { run: TextRun; alpha?: number } {
  const rPr = firstChild(node, 'rPr');
  const color = resolveColor(firstChild(rPr, 'solidFill'), style.scheme);
  const u = attr(rPr, 'u');
  const strike = attr(rPr, 'strike');
  return {
    run: {
      text,
      fontSize: fontSizeOf(rPr, inherited.fontSize),
      fontFamily: fontFamilyOf(rPr),
      bold: attr(rPr, 'b') !== undefined ? isOn(attr(rPr, 'b')) : Boolean(inherited.bold),
      italic: isOn(attr(rPr, 'i')),
      underline: Boolean(u && u !== 'none'),
      strikethrough: Boolean(strike && strike !== 'noStrike'),
      color: color?.hex ?? inherited.color ?? style.defaultColor,
    },
    ...(color?.alpha !== undefined ? { alpha: color.alpha } : {}),
  };
}

function sameFormat(a: TextRun, b: TextRun): boolean {
  return a.fontSize === b.fontSize && a.fontFamily === b.fontFamily && a.bold === b.bold && a.italic === b.italic
    && a.underline === b.underline && a.strikethrough === b.strikethrough && a.color === b.color;
}

/** Runs next to each other with the same formatting are one run (the writer splits a run at every line break). */
function mergeRuns(runs: TextRun[]): TextRun[] {
  const merged: TextRun[] = [];
  for (const run of runs) {
    const last = merged[merged.length - 1];
    if (last && sameFormat(last, run)) last.text += run.text;
    else merged.push({ ...run });
  }
  return merged;
}

function lineHeightOf(pPr: XmlElement | null | undefined, fontSize: number): number | undefined {
  const spacing = firstChild(firstChild(pPr, 'lnSpc'), 'spcPct');
  const pct = Number(attr(spacing, 'val'));
  if (spacing && Number.isFinite(pct) && pct > 0) return round2(pct / 100000);
  const pts = Number(attr(firstChild(firstChild(pPr, 'lnSpc'), 'spcPts'), 'val'));
  if (Number.isFinite(pts) && pts > 0 && fontSize > 0) return round2(Math.min(10, pts / 100 / fontSize));
  return undefined;
}

function bulletOf(pPr: XmlElement | null | undefined): TextParagraph['bullet'] {
  if (firstChild(pPr, 'buChar')) return 'bullet';
  if (firstChild(pPr, 'buAutoNum')) return 'number';
  return 'none';
}

export function readParagraphs(txBody: XmlElement | null | undefined, style: TextReadStyle): ParsedText {
  let alpha: number | undefined;
  const paragraphs = childElements(txBody, 'p').map((pNode): TextParagraph => {
    const pPr = firstChild(pNode, 'pPr');
    const lvl = Number.parseInt(attr(pPr, 'lvl') ?? '', 10);
    const level = Number.isFinite(lvl) && lvl > 0 ? Math.min(MAX_LEVEL, lvl) : 0;
    const inherited = style.inherit?.(style.placeholder, level) ?? {};
    const runs: TextRun[] = [];
    for (const child of childElements(pNode)) {
      if (child.local === 'r' || child.local === 'fld' || child.local === 'br') {
        const read = readRun(child, child.local === 'br' ? '\n' : textContent(firstChild(child, 't')), style, inherited);
        runs.push(read.run);
        if (alpha === undefined && read.alpha !== undefined) alpha = read.alpha;
      }
    }
    const merged = runs.length > 0 ? mergeRuns(runs) : [{ text: '', fontSize: fontSizeOf(firstChild(pNode, 'endParaRPr'), inherited.fontSize) }];
    const lineHeight = lineHeightOf(pPr, merged[0].fontSize ?? DEFAULT_FONT_SIZE);
    return {
      align: attr(pPr, 'algn') !== undefined ? parseAlign(attr(pPr, 'algn')) : inherited.align ?? 'left',
      bullet: bulletOf(pPr),
      ...(lineHeight !== undefined ? { lineHeight } : {}),
      ...(level > 0 ? { level } : {}),
      runs: merged,
    };
  });
  return { paragraphs, ...(alpha !== undefined ? { alpha } : {}) };
}

/** The plain text of one `a:p` (runs, fields and `a:br` as LF). */
export function paragraphText(pNode: XmlElement): string {
  let out = '';
  for (const child of childElements(pNode)) {
    if (child.local === 'r' || child.local === 'fld') out += textContent(firstChild(child, 't'));
    else if (child.local === 'br') out += '\n';
  }
  return out;
}

/** True when the body holds at least one visible character. */
export function hasVisibleText(paragraphs: readonly TextParagraph[]): boolean {
  return paragraphs.some((p) => p.runs.some((run) => run.text.trim() !== ''));
}
