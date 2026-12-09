import { describe, expect, it } from 'vitest';
import { MAX_FILE_NAME_BYTES, clipUtf8, fileNameWithinLimit, isReservedDeviceName, sanitizeFileBase, utf8ByteLength } from './file-name';
import { safeDeckFileName } from '../../host/doc-to-deck/doc-to-deck-model';

const cp = (code: number): string => String.fromCodePoint(code);
const RLO = cp(0x202e);
const ZWSP = cp(0x200b);
const SUPERSCRIPT_TWO = cp(0xb2);
const LONE_SURROGATE = String.fromCharCode(0xd800);

const wellFormed = (text: string): boolean => !/[\ud800-\udfff]/u.test(text);

describe('Windows device names (wire-06)', () => {
  it('rejects device names with any extension, trailing spaces and the superscript digits', () => {
    for (const name of ['con', 'CON', 'con.report', 'Nul.txt', 'lpt9.x', 'COM1', `com${SUPERSCRIPT_TWO}.txt`, 'aux .txt', 'PRN.tar.gz', 'conin$', 'CLOCK$.x']) {
      expect(isReservedDeviceName(name), name).toBe(true);
      const safe = sanitizeFileBase(name, 'f');
      expect(isReservedDeviceName(safe), safe).toBe(false);
      expect(safe).toContain(name.trim());
    }
    for (const name of ['console', 'communication', 'com10', 'lpt', 'a.con', 'my con']) expect(isReservedDeviceName(name), name).toBe(false);
  });

  it('one sanitizer behind safeDeckFileName: device names, bidi overrides and double extensions', () => {
    expect(safeDeckFileName('con.report')).toBe('_con.report.pptx');
    expect(safeDeckFileName('Nul.txt')).toBe('_Nul.txt.pptx');
    expect(safeDeckFileName('lpt9.x')).toBe('_lpt9.x.pptx');
    expect(safeDeckFileName(`x${RLO}exe.pptx`)).toBe('x_exe.pptx');
    expect(safeDeckFileName('name.pptx')).toBe('name.pptx');
    expect(safeDeckFileName('name.PPT')).toBe('name.pptx');
    expect(safeDeckFileName(`a${ZWSP}b\u0007c`)).toBe('a_b_c.pptx');
  });
});

describe('byte limit (wire-07)', () => {
  it('clipUtf8 never splits a code point and honours both limits', () => {
    expect(clipUtf8('가나다', 7)).toBe('가나');
    expect(clipUtf8('😀😀😀', 9)).toBe('😀😀');
    expect(clipUtf8('abcdef', 3)).toBe('abc');
    expect(clipUtf8('abcdef', 100, 2)).toBe('ab');
    expect(clipUtf8('', 5)).toBe('');
  });

  it('a Korean / emoji / ASCII title always yields a name of at most 255 bytes for every extension', () => {
    for (const title of ['가'.repeat(300), '😀'.repeat(300), 'a'.repeat(1000), '한'.repeat(84) + '😀'.repeat(3)]) {
      for (const [ext, suffix] of [['pptx', ''], ['docx', '-유인물'], ['zip', '-슬라이드'], ['md', '']] as const) {
        const name = fileNameWithinLimit(title, 'fallback', ext, suffix);
        expect(utf8ByteLength(name), `${title.slice(0, 4)} ${ext}`).toBeLessThanOrEqual(MAX_FILE_NAME_BYTES);
        expect(wellFormed(name)).toBe(true);
        expect(name.endsWith(`${suffix}.${ext}`)).toBe(true);
      }
    }
    expect(utf8ByteLength(safeDeckFileName('가'.repeat(300)))).toBeLessThanOrEqual(255);
    expect(safeDeckFileName('가'.repeat(300)).length).toBeGreaterThan(80);
  });

  it('keeps short names untouched and decomposed Hangul in composed form (byte budget on HFS+/APFS)', () => {
    expect(sanitizeFileBase('2026 사업 계획', 'x')).toBe('2026 사업 계획');
    const decomposed = '한글'.normalize('NFD');
    expect(sanitizeFileBase(decomposed, 'x')).toBe('한글');
    expect(utf8ByteLength(sanitizeFileBase('한'.normalize('NFD').repeat(100), 'x'))).toBeLessThanOrEqual(255);
  });
});

describe('hostile input', () => {
  it('lone surrogates, trailing dots / spaces and path parts never survive', () => {
    expect(wellFormed(sanitizeFileBase(`a${LONE_SURROGATE}b`, 'f'))).toBe(true);
    expect(sanitizeFileBase(`a${LONE_SURROGATE}b`, 'f')).toBe('a_b');
    expect(sanitizeFileBase('Report. . ', 'f')).toBe('Report');
    expect(sanitizeFileBase(['..', '..', 'win', 'ini'].join('/'), 'f')).toBe('_.._win_ini');
    expect(sanitizeFileBase('', 'fallback')).toBe('fallback');
    expect(sanitizeFileBase('???', 'fallback')).toBe('fallback');
    expect(fileNameWithinLimit('...', '', 'pptx')).toBe('');
    expect(fileNameWithinLimit('', 'presentation', 'pptx')).toBe('presentation.pptx');
  });
});
