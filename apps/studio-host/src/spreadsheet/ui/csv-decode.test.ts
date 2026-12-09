import { describe, expect, it } from 'vitest';
import { decodeCsvAs, decodeCsvBytes, encodeCsvText } from './csv-decode';

// "이름,금액\n한글,1" in CP949 (EUC-KR) bytes
const CP949 = new Uint8Array([0xc0, 0xcc, 0xb8, 0xa7, 0x2c, 0xb1, 0xdd, 0xbe, 0xd7, 0x0a, 0xc7, 0xd1, 0xb1, 0xdb, 0x2c, 0x31]);

describe('decodeCsvBytes', () => {
  it('reads UTF-8 with and without BOM', () => {
    const plain = new TextEncoder().encode('이름,금액');
    expect(decodeCsvBytes(plain)).toEqual({ text: '이름,금액', encoding: 'utf-8', ambiguous: false });
    expect(decodeCsvBytes(encodeCsvText('이름,금액', true)).text).toBe('이름,금액');
  });

  it('falls back to CP949 for legacy Korean files instead of U+FFFD garbage', () => {
    expect(decodeCsvBytes(CP949)).toEqual({ text: '이름,금액\n한글,1', encoding: 'cp949', ambiguous: false });
  });

  it('flags bytes valid in neither encoding as ambiguous (lossy UTF-8)', () => {
    const decoded = decodeCsvBytes(new Uint8Array([0x41, 0xff, 0xff, 0x42]));
    expect(decoded.ambiguous).toBe(true);
    expect(decoded.text).toContain('�');
  });

  it('decodes with a manual choice', () => {
    expect(decodeCsvAs(CP949, 'cp949').startsWith('이름')).toBe(true);
  });
});

describe('encodeCsvText', () => {
  it('prefixes the UTF-8 BOM only when asked', () => {
    expect([...encodeCsvText('a', true)]).toEqual([0xef, 0xbb, 0xbf, 0x61]);
    expect([...encodeCsvText('a', false)]).toEqual([0x61]);
  });
});
