import { attr, childElements, firstChild, parseXml, type XmlElement } from './xml';
import {
  BUILTIN_DOCX_STYLES,
  HALF_PT_TO_HWP,
  HIGHLIGHT_TO_HEX,
  TWIP_TO_HWP,
  normalizeHexColor,
  type DocxAlignment,
  type DocxParagraphStyle,
  type DocxRunStyle,
  type DocxStylePreset,
} from './docx-model';

const decoder = new TextDecoder('utf-8');

export type NumberingKinds = Map<string, 'bullet' | 'number'>;

/** Styles of a document, already resolved through `basedOn` and layered over the document defaults. */
export interface ParsedStyles {
  /** paragraph styles by styleId */
  paragraph: Record<string, DocxStylePreset>;
  /** character styles (`w:rStyle`) by styleId */
  character: Record<string, DocxRunStyle>;
  /** what a paragraph without `w:pStyle` looks like (the default paragraph style over the defaults) */
  defaultParagraph: DocxStylePreset;
  /** `w:docDefaults` layered over the built-in Normal: the base of every run and paragraph */
  defaults: DocxStylePreset;
}

export function intAttr(el: XmlElement | null | undefined, name: string): number | undefined {
  const raw = attr(el, name);
  if (raw === undefined) return undefined;
  const parsed = Number.parseInt(raw, 10);
  return Number.isFinite(parsed) ? parsed : undefined;
}

function parseBoolFlag(el: XmlElement | null): boolean | undefined {
  if (!el) return undefined;
  const val = attr(el, 'val');
  if (val === undefined) return true;
  const lower = val.toLowerCase();
  return lower !== '0' && lower !== 'false' && lower !== 'none';
}

function parseAlignment(val: string | undefined): DocxAlignment | undefined {
  if (!val) return undefined;
  switch (val.toLowerCase()) {
    case 'center':
      return 'center';
    case 'right':
    case 'end':
      return 'right';
    case 'both':
    case 'distribute':
      return 'justify';
    case 'left':
    case 'start':
      return 'left';
    default:
      return undefined;
  }
}

export function parseRunStyle(rPr: XmlElement | null): DocxRunStyle {
  const style: DocxRunStyle = {};
  if (!rPr) return style;

  const fontsEl = firstChild(rPr, 'rFonts');
  const fontName =
    attr(fontsEl, 'eastAsia') ?? attr(fontsEl, 'ascii') ?? attr(fontsEl, 'hAnsi') ?? attr(fontsEl, 'cs');
  if (fontName) style.fontFamily = fontName;

  const sz = intAttr(firstChild(rPr, 'sz'), 'val') ?? intAttr(firstChild(rPr, 'szCs'), 'val');
  if (sz && sz > 0) style.fontSizeHu = sz * HALF_PT_TO_HWP;

  const b = parseBoolFlag(firstChild(rPr, 'b'));
  if (b !== undefined) style.bold = b;
  const i = parseBoolFlag(firstChild(rPr, 'i'));
  if (i !== undefined) style.italic = i;

  const uEl = firstChild(rPr, 'u');
  if (uEl) {
    const uVal = (attr(uEl, 'val') ?? 'single').toLowerCase();
    style.underline = uVal !== 'none';
  }
  const strike = parseBoolFlag(firstChild(rPr, 'strike')) ?? parseBoolFlag(firstChild(rPr, 'dstrike'));
  if (strike !== undefined) style.strikethrough = strike;

  const color = normalizeHexColor(attr(firstChild(rPr, 'color'), 'val'));
  if (color) style.textColor = color;

  const hlVal = attr(firstChild(rPr, 'highlight'), 'val');
  if (hlVal && HIGHLIGHT_TO_HEX[hlVal]) {
    style.highlightColor = HIGHLIGHT_TO_HEX[hlVal];
  } else {
    const shdFill = normalizeHexColor(attr(firstChild(rPr, 'shd'), 'fill'));
    if (shdFill && shdFill !== '#ffffff') style.highlightColor = shdFill;
  }

  const vert = attr(firstChild(rPr, 'vertAlign'), 'val')?.toLowerCase();
  if (vert === 'superscript') style.superscript = true;
  if (vert === 'subscript') style.subscript = true;

  return style;
}

export function parseParaStyle(
  pPr: XmlElement | null,
  numberingMap?: NumberingKinds,
): { style: DocxParagraphStyle; styleId?: string } {
  const style: DocxParagraphStyle = {};
  if (!pPr) return { style };

  const styleId = attr(firstChild(pPr, 'pStyle'), 'val');
  const alignment = parseAlignment(attr(firstChild(pPr, 'jc'), 'val'));
  if (alignment) style.alignment = alignment;

  if (firstChild(pPr, 'pageBreakBefore') && parseBoolFlag(firstChild(pPr, 'pageBreakBefore')) !== false) {
    style.pageBreakBefore = true;
  }

  const numPr = firstChild(pPr, 'numPr');
  if (numPr) {
    const numId = attr(firstChild(numPr, 'numId'), 'val');
    const ilvl = intAttr(firstChild(numPr, 'ilvl'), 'val');
    if (numId && numId !== '0') {
      style.listType = numberingMap?.get(numId) ?? (numId === '1' ? 'bullet' : 'number');
      if (ilvl !== undefined && ilvl >= 0) style.listLevel = Math.min(6, ilvl);
    } else if (numId === '0') {
      // an explicit "no numbering" overrides the list a style would otherwise carry
      style.listType = undefined;
    }
  }

  const spacing = firstChild(pPr, 'spacing');
  if (spacing) {
    const before = intAttr(spacing, 'before');
    const after = intAttr(spacing, 'after');
    const line = intAttr(spacing, 'line');
    const lineRule = attr(spacing, 'lineRule')?.toLowerCase() ?? 'auto';
    if (before !== undefined && before >= 0) style.spacingBeforeHu = before * TWIP_TO_HWP;
    if (after !== undefined && after >= 0) style.spacingAfterHu = after * TWIP_TO_HWP;
    if (line !== undefined && line > 0 && lineRule === 'auto') {
      style.lineSpacingPercent = Math.max(80, Math.min(400, Math.round((line * 100) / 240)));
    }
  }

  const ind = firstChild(pPr, 'ind');
  if (ind) {
    const left = intAttr(ind, 'left') ?? intAttr(ind, 'start');
    const right = intAttr(ind, 'right') ?? intAttr(ind, 'end');
    const firstLine = intAttr(ind, 'firstLine');
    const hanging = intAttr(ind, 'hanging');
    if (left !== undefined && left >= 0) style.marginLeftHu = left * TWIP_TO_HWP;
    if (right !== undefined && right >= 0) style.marginRightHu = right * TWIP_TO_HWP;
    if (firstLine !== undefined) style.indentHu = firstLine * TWIP_TO_HWP;
    else if (hanging !== undefined && hanging > 0) style.indentHu = -hanging * TWIP_TO_HWP;
  }

  return { style, styleId };
}

/** `{...base, ...own}` that ignores explicitly undefined entries of `own` (they mean "not specified"). */
function layer<T extends object>(base: T, own: T): T {
  const merged = { ...base } as Record<string, unknown>;
  for (const [key, value] of Object.entries(own)) {
    if (value !== undefined) merged[key] = value;
    else if (key === 'listType') delete merged[key];
  }
  return merged as T;
}

interface RawStyle {
  type: string;
  basedOn?: string;
  isDefault: boolean;
  run: DocxRunStyle;
  para: DocxParagraphStyle;
}

function readRawStyles(root: XmlElement, numberingMap?: NumberingKinds): Map<string, RawStyle> {
  const raw = new Map<string, RawStyle>();
  for (const styleEl of childElements(root, 'style')) {
    const styleId = attr(styleEl, 'styleId');
    if (!styleId) continue;
    // the built-in presets (Title, Heading 1..3) describe the look HOP gives a style the file leaves unspecified;
    // Normal is the base layer itself, so it must not be layered over the document defaults again
    const builtin = styleId === 'Normal' ? undefined : BUILTIN_DOCX_STYLES[styleId];
    raw.set(styleId, {
      type: attr(styleEl, 'type') ?? 'paragraph',
      basedOn: attr(firstChild(styleEl, 'basedOn'), 'val'),
      isDefault: attr(styleEl, 'default') === '1' || attr(styleEl, 'default') === 'true',
      para: layer(builtin?.para ?? {}, parseParaStyle(firstChild(styleEl, 'pPr'), numberingMap).style),
      run: layer(builtin?.run ?? {}, parseRunStyle(firstChild(styleEl, 'rPr'))),
    });
  }
  return raw;
}

function parseDefaults(root: XmlElement, numberingMap?: NumberingKinds): DocxStylePreset {
  const docDefaults = firstChild(root, 'docDefaults');
  const run = parseRunStyle(firstChild(firstChild(docDefaults, 'rPrDefault'), 'rPr'));
  const para = parseParaStyle(firstChild(firstChild(docDefaults, 'pPrDefault'), 'pPr'), numberingMap).style;
  return {
    run: layer(BUILTIN_DOCX_STYLES.Normal.run, run),
    para: layer(BUILTIN_DOCX_STYLES.Normal.para, para),
  };
}

/** The built-in look of a document that ships no styles.xml (HOP's own Normal / Title / Heading presets). */
export function builtinParsedStyles(): ParsedStyles {
  const defaults: DocxStylePreset = {
    run: { ...BUILTIN_DOCX_STYLES.Normal.run },
    para: { ...BUILTIN_DOCX_STYLES.Normal.para },
  };
  return { paragraph: { ...BUILTIN_DOCX_STYLES }, character: {}, defaultParagraph: defaults, defaults };
}

export function parseStyles(bytes: Uint8Array | undefined, numberingMap?: NumberingKinds): ParsedStyles {
  const result = builtinParsedStyles();
  if (!bytes) return result;
  try {
    const root = parseXml(decoder.decode(bytes));
    const defaults = parseDefaults(root, numberingMap);
    const raw = readRawStyles(root, numberingMap);
    const paragraph = new Map<string, DocxStylePreset>();
    const character = new Map<string, DocxRunStyle>();

    const resolveParagraph = (id: string, trail: Set<string>): DocxStylePreset => {
      const cached = paragraph.get(id);
      if (cached) return cached;
      const own = raw.get(id);
      if (!own || own.type !== 'paragraph' || trail.has(id)) return defaults;
      trail.add(id);
      const base = own.basedOn ? resolveParagraph(own.basedOn, trail) : defaults;
      const resolved = { run: layer(base.run, own.run), para: layer(base.para, own.para) };
      paragraph.set(id, resolved);
      return resolved;
    };
    const resolveCharacter = (id: string, trail: Set<string>): DocxRunStyle => {
      const cached = character.get(id);
      if (cached) return cached;
      const own = raw.get(id);
      if (!own || own.type !== 'character' || trail.has(id)) return {};
      trail.add(id);
      const base = own.basedOn ? resolveCharacter(own.basedOn, trail) : {};
      const resolved = layer(base, own.run);
      character.set(id, resolved);
      return resolved;
    };

    let defaultParagraphId: string | undefined;
    for (const [id, style] of raw) {
      if (style.type === 'paragraph') {
        resolveParagraph(id, new Set());
        if (style.isDefault) defaultParagraphId = id;
      } else if (style.type === 'character') resolveCharacter(id, new Set());
    }
    const normalId = defaultParagraphId ?? (raw.has('Normal') ? 'Normal' : undefined);
    return {
      paragraph: { ...result.paragraph, ...Object.fromEntries(paragraph) },
      character: Object.fromEntries(character),
      defaultParagraph: normalId ? resolveParagraph(normalId, new Set()) : defaults,
      defaults,
    };
  } catch {
    // Ignore malformed optional styles.xml and keep the built-in fallbacks.
    return result;
  }
}
