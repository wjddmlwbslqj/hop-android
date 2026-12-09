/**
 * Format painter for slide objects (pure, immutable).
 *
 *   const style = pickElementStyle(selected);          // "copy format"
 *   const next  = applyElementStyle(target, style);    // "paste format": a NEW element, or `target` itself
 *                                                      // when nothing would change / the kinds do not match
 *
 * What travels (and nothing else: text, geometry, rotation, z-order, animation and names never do):
 *  - text box and shape  ->  text box and shape: font family / size / bold / italic / underline / strike /
 *    colour (applied to EVERY run), paragraph align / bullet / line height / indent level (every paragraph),
 *    vertical alignment, opacity, fill, line (stroke + width) and, shape to shape, gradient and shadow.
 *    The copy is literal like PowerPoint's: a text box without fill pasted onto a shape makes it unfilled.
 *    Line / arrow-line shapes only take stroke, stroke width, shadow and opacity (and only when the
 *    source has a visible stroke), because they have no fill and no text.
 *  - table -> table: border colour, header row / striped flags, and the look (fill, colour, bold) of the
 *    header row, the body rows and the alternate (striped) rows, taken from the first cell of that row;
 *    alignment is only taken for the header row. Cell text is untouched.
 *  - picture -> picture: border and opacity.
 *  - chart -> chart: legend flag and the series colours (cycled when the target has more series).
 * Any other pairing (for example table -> text) is refused: `canApplyElementStyle` is false and
 * `applyElementStyle` returns the target unchanged.
 */
import type {
  ChartElement, ImageElement, ShapeElement, SlideElement, SlideTableCell, SlideTableRow, TableElement, TextAlign, TextElement,
  TextParagraph, TextRun, VerticalAlign,
} from './slide-model';

export interface RunStyle {
  fontFamily?: string;
  fontSize?: number;
  color?: string;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strikethrough: boolean;
}

export interface ParagraphStyle { align: TextAlign; bullet: 'none' | 'bullet' | 'number'; lineHeight?: number; level: number }

export interface BoxStyle {
  /** undefined = no fill */
  fill?: string;
  fillGradient?: ShapeElement['fillGradient'];
  /** undefined = no line */
  stroke?: string;
  strokeWidth?: number;
  /** only known when the source is a shape */
  shadow?: boolean;
  verticalAlign: VerticalAlign;
}

export interface CellLook { fill?: string; color?: string; bold: boolean; align?: TextAlign }

export interface TableStyle {
  borderColor: string;
  headerRow: boolean;
  stripedRows: boolean;
  header?: CellLook;
  body?: CellLook;
  stripe?: CellLook;
}

export interface ElementStyle {
  kind: SlideElement['kind'];
  opacity: number;
  box?: BoxStyle;
  run?: RunStyle;
  paragraph?: ParagraphStyle;
  table?: TableStyle;
  image?: { stroke?: string; strokeWidth?: number };
  chart?: { showLegend: boolean; colors: string[] };
}

type TextLike = TextElement | ShapeElement;
const FLAGS = ['bold', 'italic', 'underline', 'strikethrough'] as const;
const isTextLike = (el: SlideElement): el is TextLike => el.kind === 'text' || el.kind === 'shape';
const isLine = (el: SlideElement): boolean => el.kind === 'shape' && (el.preset === 'line' || el.preset === 'arrowLine');
const visible = (color: string | undefined): string | undefined => (color && color !== 'none' ? color : undefined);

/** Copy of `obj` with the given keys set (`undefined` deletes the key); `obj` itself when nothing differs. */
function patch<T extends object>(obj: T, changes: Record<string, unknown>): T {
  const current = obj as Record<string, unknown>;
  let out: Record<string, unknown> | undefined;
  for (const [key, value] of Object.entries(changes)) {
    const old = current[key];
    const same = value !== null && typeof value === 'object' ? JSON.stringify(old) === JSON.stringify(value) : old === value;
    if (same) continue;
    const draft: Record<string, unknown> = out ?? { ...current };
    out = draft;
    if (value === undefined) delete draft[key]; else draft[key] = value;
  }
  return (out ?? obj) as T;
}

function leadParagraph(el: TextLike): TextParagraph | undefined {
  return el.paragraphs.find((p) => p.runs.some((r) => r.text.trim() !== '')) ?? el.paragraphs[0];
}

function leadRun(p: TextParagraph): TextRun | undefined {
  return p.runs.find((r) => r.text.trim() !== '') ?? p.runs[0];
}

function pickBox(el: TextLike): BoxStyle {
  if (el.kind === 'text') {
    const stroke = visible(el.stroke) && (el.strokeWidth ?? 0) > 0 ? el.stroke : undefined;
    return { fill: visible(el.fill), stroke, ...(stroke ? { strokeWidth: el.strokeWidth } : {}), verticalAlign: el.verticalAlign };
  }
  const stroke = visible(el.stroke) && el.strokeWidth > 0 ? el.stroke : undefined;
  return {
    fill: visible(el.fill), ...(el.fillGradient ? { fillGradient: { ...el.fillGradient } } : {}),
    stroke, ...(stroke ? { strokeWidth: el.strokeWidth } : {}), shadow: Boolean(el.shadow), verticalAlign: el.verticalAlign,
  };
}

function look(row: SlideTableRow | undefined): CellLook | undefined {
  const c = row?.cells[0];
  return c ? { fill: c.fill, color: c.color, bold: Boolean(c.bold), align: c.align } : undefined;
}

function pickTable(el: TableElement): TableStyle {
  const headerRow = el.headerRow !== false;
  const first = headerRow ? 1 : 0;
  return {
    borderColor: el.borderColor, headerRow, stripedRows: el.stripedRows !== false,
    header: headerRow ? look(el.rows[0]) : undefined, body: look(el.rows[first]), stripe: look(el.rows[first + 1]),
  };
}

/** The format of `el`, ready for `applyElementStyle`. Never throws; deep-copied (safe to keep across undo). */
export function pickElementStyle(el: SlideElement): ElementStyle {
  const style: ElementStyle = { kind: el.kind, opacity: el.opacity };
  if (isTextLike(el)) {
    style.box = pickBox(el);
    const p = leadParagraph(el);
    const r = p ? leadRun(p) : undefined;
    if (p) style.paragraph = { align: p.align ?? 'left', bullet: p.bullet ?? 'none', lineHeight: p.lineHeight, level: Math.max(0, Math.trunc(p.level ?? 0)) };
    if (r) style.run = { fontFamily: r.fontFamily, fontSize: r.fontSize, color: r.color, bold: Boolean(r.bold), italic: Boolean(r.italic), underline: Boolean(r.underline), strikethrough: Boolean(r.strikethrough) };
  } else if (el.kind === 'table') style.table = pickTable(el);
  else if (el.kind === 'image') style.image = { stroke: visible(el.stroke), strokeWidth: el.strokeWidth };
  else style.chart = { showLegend: el.showLegend, colors: el.series.map((s) => s.color) };
  return JSON.parse(JSON.stringify(style)) as ElementStyle;
}

export function canApplyElementStyle(el: SlideElement, style: ElementStyle): boolean {
  if (isTextLike(el)) return style.kind === 'text' || style.kind === 'shape';
  return el.kind === style.kind;
}

/** Sets a boolean property; `false` removes the key (absent and false mean the same everywhere). */
function setFlag<T extends object>(obj: T, key: string, on: boolean): T {
  return Boolean((obj as Record<string, unknown>)[key]) === on ? obj : patch(obj, { [key]: on ? true : undefined });
}

function applyRun(run: TextRun, s: RunStyle): TextRun {
  let out = patch(run, { fontFamily: s.fontFamily, fontSize: s.fontSize, color: s.color });
  for (const flag of FLAGS) out = setFlag(out, flag, s[flag]);
  return out;
}

function applyParagraph(p: TextParagraph, style: ElementStyle): TextParagraph {
  const runs = style.run ? p.runs.map((r) => applyRun(r, style.run!)) : p.runs;
  const base = runs.some((r, i) => r !== p.runs[i]) ? { ...p, runs } : p;
  const s = style.paragraph;
  return s ? patch(base, { align: s.align, bullet: s.bullet, lineHeight: s.lineHeight, level: s.level > 0 ? s.level : undefined }) : base;
}

function applyTextLike(el: TextLike, style: ElementStyle): TextLike {
  const box = style.box;
  let next: TextLike = el;
  if (el.kind === 'shape' && isLine(el)) {
    const stroke = box?.stroke ? { stroke: box.stroke, strokeWidth: box.strokeWidth ?? el.strokeWidth } : {};
    return patch(el, { ...stroke, opacity: style.opacity, ...(box?.shadow !== undefined ? { shadow: box.shadow } : {}) });
  }
  if (box && el.kind === 'text') {
    next = patch(el, { fill: box.fill, stroke: box.stroke, strokeWidth: box.stroke ? box.strokeWidth : undefined, verticalAlign: box.verticalAlign });
  } else if (box && el.kind === 'shape') {
    next = patch(el, {
      fill: box.fill ?? 'none', fillGradient: box.fillGradient, stroke: box.stroke ?? 'none', strokeWidth: box.stroke ? (box.strokeWidth ?? 1) : 0,
      verticalAlign: box.verticalAlign, ...(box.shadow !== undefined ? { shadow: box.shadow } : {}),
    });
  }
  if (style.run || style.paragraph) {
    const paragraphs = next.paragraphs.map((p) => applyParagraph(p, style));
    if (paragraphs.some((p, i) => p !== next.paragraphs[i])) next = { ...next, paragraphs };
  }
  return patch(next, { opacity: style.opacity });
}

function applyLook(cell: SlideTableCell, l: CellLook, header: boolean): SlideTableCell {
  return setFlag(patch(cell, { fill: l.fill, color: l.color, ...(header && l.align ? { align: l.align } : {}) }), 'bold', l.bold);
}

function rowLook(r: number, s: TableStyle): CellLook | undefined {
  if (s.headerRow && r === 0) return s.header;
  const bodyIndex = r - (s.headerRow ? 1 : 0);
  return s.stripedRows && bodyIndex % 2 === 1 && s.stripe ? s.stripe : s.body;
}

function applyTable(el: TableElement, style: ElementStyle): TableElement {
  const s = style.table;
  if (!s) return el;
  const flags = patch(el, { borderColor: s.borderColor, headerRow: s.headerRow, stripedRows: s.stripedRows, opacity: style.opacity });
  const rows = flags.rows.map((row, r) => {
    const l = rowLook(r, s);
    if (!l) return row;
    const cells = row.cells.map((c) => applyLook(c, l, s.headerRow && r === 0));
    return cells.some((c, i) => c !== row.cells[i]) ? { ...row, cells } : row;
  });
  return rows.some((row, i) => row !== flags.rows[i]) ? { ...flags, rows } : flags;
}

function applyChart(el: ChartElement, style: ElementStyle): ChartElement {
  const s = style.chart;
  if (!s) return el;
  const series = el.series.map((ser, i) => (s.colors.length > 0 ? patch(ser, { color: s.colors[i % s.colors.length] }) : ser));
  const base = patch(el, { showLegend: s.showLegend, opacity: style.opacity });
  return series.some((ser, i) => ser !== el.series[i]) ? { ...base, series } : base;
}

function applyImage(el: ImageElement, style: ElementStyle): ImageElement {
  const s = style.image;
  return patch(el, { stroke: s?.stroke, strokeWidth: s?.stroke ? s.strokeWidth : undefined, opacity: style.opacity });
}

export function applyElementStyle(el: SlideElement, style: ElementStyle): SlideElement {
  if (!canApplyElementStyle(el, style)) return el;
  if (isTextLike(el)) return applyTextLike(el, style);
  if (el.kind === 'table') return applyTable(el, style);
  if (el.kind === 'chart') return applyChart(el, style);
  return applyImage(el, style);
}
