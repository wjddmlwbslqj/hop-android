/**
 * doc-06: "clear formatting" resets to the document's OWN default style (real engine), and only falls back to
 * the Word defaults when the engine cannot tell.
 */
import { beforeAll, describe, expect, it } from 'vitest';
import { createBlankDocument, loadRhwp } from '../../test-support/real-rhwp';
import { clearFormattingPayload, FALLBACK_FONT_SIZE } from './clear-format-payload';

describe('clearFormattingPayload', () => {
  beforeAll(async () => {
    await loadRhwp();
  });

  it('takes face and size from the default style of the real document (Batang 10 pt), not Malgun Gothic 11 pt', () => {
    const doc = createBlankDocument();
    try {
      const names: string[] = [];
      const wasm = {
        findOrCreateFontId: (name: string) => {
          names.push(name);
          return doc.findOrCreateFontId(name);
        },
        getStyleDetail: (id: number) => JSON.parse((doc as unknown as { getStyleDetail(id: number): string }).getStyleDetail(id)),
      };
      const payload = clearFormattingPayload(wasm);
      expect(payload.fontSize).toBe(1000);
      expect(names).toEqual(['함초롬바탕']);
      expect(payload).toMatchObject({ bold: false, italic: false, underline: false, strikethrough: false, textColor: '#000000' });
      expect(typeof payload.fontId).toBe('number');
    } finally {
      doc.free();
    }
  });

  it('accepts the raw JSON string of the engine as well', () => {
    const payload = clearFormattingPayload({
      getStyleDetail: () => JSON.stringify({ charProps: { fontFamily: 'Batang', fontSize: 1200, bold: true, textColor: '#112233' } }),
      findOrCreateFontId: () => 7,
    });
    expect(payload).toMatchObject({ fontSize: 1200, bold: true, textColor: '#112233', fontId: 7 });
  });

  it('falls back to the Word defaults when the engine knows no default style', () => {
    const asked: string[] = [];
    const payload = clearFormattingPayload({ findOrCreateFontId: (name) => (asked.push(name), 3) });
    expect(payload.fontSize).toBe(FALLBACK_FONT_SIZE);
    expect(asked).toEqual(['맑은 고딕']);
    const broken = clearFormattingPayload({ getStyleDetail: () => { throw new Error('no style'); } });
    expect(broken.fontSize).toBe(FALLBACK_FONT_SIZE);
    expect(broken.fontId).toBeUndefined();
  });

  it('never trusts a malformed colour or size', () => {
    const payload = clearFormattingPayload({ getStyleDetail: () => ({ charProps: { fontSize: -5, textColor: 'red', fontFamily: '  ' } }) });
    expect(payload).toMatchObject({ fontSize: FALLBACK_FONT_SIZE, textColor: '#000000' });
  });
});
