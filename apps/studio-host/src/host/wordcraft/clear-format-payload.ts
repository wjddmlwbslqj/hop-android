/**
 * What "clear formatting" resets the text to: the character shape of the document's own default style (style 0,
 * "Normal" / 바탕글), not hard-coded Word defaults (doc-06: a Batang 10 pt Hangul document turned into Malgun
 * Gothic 11 pt). Engines or documents that cannot tell fall back to the Word defaults the command always used.
 */
import type { CharProperties } from '@/upstream/core';

export const FALLBACK_FONT_FAMILY = '맑은 고딕';
export const FALLBACK_FONT_SIZE = 1100; // HWPUNIT: 1 pt = 100

export interface ClearFormatWasm {
  findOrCreateFontId?(name: string): number;
  getStyleDetail?(styleId: number): unknown;
}

const HEX_COLOR = /^#[0-9a-f]{6}$/i;

function normalStyleChar(wasm: ClearFormatWasm): Partial<CharProperties> {
  try {
    const raw = wasm.getStyleDetail?.(0);
    const detail = (typeof raw === 'string' ? JSON.parse(raw) : raw) as { charProps?: Partial<CharProperties> } | null;
    return detail?.charProps ?? {};
  } catch {
    return {};
  }
}

export function clearFormattingPayload(wasm: ClearFormatWasm): Partial<CharProperties> {
  const base = normalStyleChar(wasm);
  const size = typeof base.fontSize === 'number' && base.fontSize > 0 ? Math.round(base.fontSize) : FALLBACK_FONT_SIZE;
  const family = typeof base.fontFamily === 'string' && base.fontFamily.trim() ? base.fontFamily : FALLBACK_FONT_FAMILY;
  const payload: Partial<CharProperties> = {
    fontSize: size,
    bold: base.bold === true,
    italic: base.italic === true,
    underline: false,
    strikethrough: false,
    superscript: false,
    subscript: false,
    textColor: typeof base.textColor === 'string' && HEX_COLOR.test(base.textColor) ? base.textColor : '#000000',
    shadeColor: 'none',
  };
  const fontId = wasm.findOrCreateFontId?.(family);
  if (typeof fontId === 'number' && fontId >= 0) payload.fontId = fontId;
  return payload;
}
