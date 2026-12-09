import type { DocxParagraphStyle, DocxRunStyle, DocxStylePreset } from './docx-model';
import type { DocxWasmNativeDoc } from './docx-wasm-doc';

/**
 * The engine copies the character and paragraph shape of the previous paragraph into every paragraph it creates,
 * and `applyCharFormat` / `applyParaFormat` only change the properties they are given. A payload that lists just
 * the properties a DOCX run happens to carry therefore leaks the formatting of whatever came before (a Heading 1
 * turns the rest of the document bold and blue). The payloads built here are ABSOLUTE: every property is stated.
 */

const ABSOLUTE_RUN: Required<Pick<DocxRunStyle, 'bold' | 'italic' | 'underline' | 'strikethrough' | 'superscript' | 'subscript'>> &
  DocxRunStyle = {
  fontFamily: '맑은 고딕',
  fontSizeHu: 1100,
  bold: false,
  italic: false,
  underline: false,
  strikethrough: false,
  textColor: '#000000',
  highlightColor: '#ffffff',
  superscript: false,
  subscript: false,
};

const ABSOLUTE_PARA: DocxParagraphStyle = {
  alignment: 'left',
  lineSpacingPercent: 115,
  spacingBeforeHu: 0,
  spacingAfterHu: 0,
  marginLeftHu: 0,
  marginRightHu: 0,
  indentHu: 0,
};

export interface ImportFormatContext {
  doc: DocxWasmNativeDoc;
  defaults: DocxStylePreset;
  fontIdsByName: Map<string, number[]>;
  bulletId?: number;
}

export function createImportFormatContext(doc: DocxWasmNativeDoc, defaults?: DocxStylePreset): ImportFormatContext {
  return { doc, defaults: defaults ?? { run: {}, para: {} }, fontIdsByName: new Map() };
}

function fontIdsFor(ctx: ImportFormatContext, family: string): number[] | undefined {
  const cached = ctx.fontIdsByName.get(family);
  if (cached) return cached;
  const find = ctx.doc.findOrCreateFontIdForLang;
  if (typeof find !== 'function') return undefined;
  const ids = Array.from({ length: 7 }, (_, lang) => find.call(ctx.doc, lang, family));
  ctx.fontIdsByName.set(family, ids);
  return ids;
}

/** Defined entries of `style` over `base` (an entry that is `undefined` means "not specified"). */
function over<T extends object>(base: T, style: T): T {
  const merged = { ...base } as Record<string, unknown>;
  for (const [key, value] of Object.entries(style)) if (value !== undefined) merged[key] = value;
  return merged as T;
}

export function buildCharFormatPayload(ctx: ImportFormatContext, style: DocxRunStyle): Record<string, unknown> {
  const run = over(over(ABSOLUTE_RUN, ctx.defaults.run), style);
  const payload: Record<string, unknown> = {
    fontSize: Math.max(1, Math.round(run.fontSizeHu ?? 1100)),
    bold: run.bold === true,
    italic: run.italic === true,
    underline: run.underline === true,
    strikethrough: run.strikethrough === true,
    textColor: run.textColor ?? '#000000',
    shadeColor: run.highlightColor ?? '#ffffff',
    superscript: run.superscript === true,
    subscript: run.subscript === true,
  };
  const fontIds = run.fontFamily ? fontIdsFor(ctx, run.fontFamily) : undefined;
  if (fontIds) payload.fontIds = fontIds;
  return payload;
}

function listLevel(style: DocxParagraphStyle): number {
  return Math.max(0, Math.min(6, Math.trunc(style.listLevel ?? 0)));
}

export function buildParaFormatPayload(ctx: ImportFormatContext, style: DocxParagraphStyle): Record<string, unknown> {
  const para = over(over(ABSOLUTE_PARA, ctx.defaults.para), style);
  const payload: Record<string, unknown> = {
    alignment: para.alignment ?? 'left',
    lineSpacing: Math.round(para.lineSpacingPercent && para.lineSpacingPercent > 0 ? para.lineSpacingPercent : 115),
    spacingBefore: Math.round(para.spacingBeforeHu ?? 0),
    spacingAfter: Math.round(para.spacingAfterHu ?? 0),
    marginLeft: Math.round((para.marginLeftHu ?? 0) * 2),
    marginRight: Math.round((para.marginRightHu ?? 0) * 2),
    indent: Math.round((para.indentHu ?? 0) * 2),
  };
  if (style.listType === 'bullet') {
    ctx.bulletId ??= typeof ctx.doc.ensureDefaultBullet === 'function' ? ctx.doc.ensureDefaultBullet('●') : 1;
    payload.headType = 'Bullet';
    payload.numberingId = ctx.bulletId;
    payload.paraLevel = listLevel(style);
  } else if (style.listType === 'number') {
    payload.headType = 'Number';
    payload.numberingId = 1;
    payload.paraLevel = listLevel(style);
  } else {
    // a paragraph split off a list item inherits its numbering / bullet: say that this one is not a list
    payload.headType = 'None';
    payload.numberingId = 0;
  }
  return payload;
}
