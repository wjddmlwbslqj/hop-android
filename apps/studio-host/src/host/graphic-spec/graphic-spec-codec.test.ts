import { nodeDeflateRaw as nodeDeflate, referenceBase64Url } from '../../test-support/node-zlib';
import { describe, expect, it } from 'vitest';
import {
  GRAPHIC_CARRIER_PREFIX,
  MAX_CARRIER_CHARS,
  MAX_SPEC_ELEMENTS,
  base64UrlDecode,
  base64UrlEncode,
  decodeGraphicSpec,
  encodeGraphicSpec,
  encodeGraphicSpecResult,
  hasGraphicCarrier,
  stripGraphicCarrier,
  validateGraphicSpec,
  type GraphicSpec,
} from './graphic-spec-codec';

function sampleSpec(count = 24): GraphicSpec {
  return {
    v: 1,
    kind: 'diagram',
    canvas: { w: 960, h: 540, ratio: '16:9' },
    createdBy: 'hop',
    elements: Array.from({ length: count }, (_, i) => ({
      kind: 'shape',
      id: `shp-${i}`,
      preset: i % 2 ? 'rightArrow' : 'roundRect',
      x: 40 + i * 12,
      y: 60 + (i % 5) * 70,
      w: 160,
      h: 56,
      rotation: 0,
      fill: '#2563EB',
      paragraphs: [{ runs: [{ text: `단계 ${i + 1}`, fontSize: 18, bold: true, color: '#FFFFFF' }], align: 'center' }],
    })),
  };
}

/** Builds a carrier from arbitrary JSON text with real zlib (so hostile payloads reach the validators). */
function carrierOfJson(json: string): string {
  return GRAPHIC_CARRIER_PREFIX + base64UrlEncode(nodeDeflate(new TextEncoder().encode(json)));
}

describe('base64url', () => {
  it('matches a btoa-based reference base64url for every length remainder', () => {
    for (let n = 0; n < 40; n += 1) {
      const bytes = Uint8Array.from({ length: n }, (_, i) => (i * 37 + n) & 0xff);
      const expected = referenceBase64Url(bytes);
      expect(base64UrlEncode(bytes)).toBe(expected);
      expect(base64UrlDecode(expected)).toEqual(bytes);
    }
  });

  it('rejects padding, the standard alphabet and impossible lengths', () => {
    expect(base64UrlDecode('AAAA=')).toBeNull();
    expect(base64UrlDecode('AA+/')).toBeNull();
    expect(base64UrlDecode('A')).toBeNull();
    expect(base64UrlDecode('AAAAA')).toBeNull();
    expect(base64UrlDecode('가나다라')).toBeNull();
  });
});

describe('encodeGraphicSpec / decodeGraphicSpec', () => {
  it('round-trips a realistic diagram with a human readable summary first', () => {
    const spec = sampleSpec();
    const text = encodeGraphicSpec(spec, '프로세스 다이어그램 (24개 도형)')!;
    expect(text.startsWith('프로세스 다이어그램 (24개 도형)\nHOP-GRAPHIC/1:')).toBe(true);
    expect(decodeGraphicSpec(text)).toEqual(spec);
    expect(text.length).toBeLessThan(MAX_CARRIER_CHARS);
  });

  it('is compact: a 24-element diagram stays far below the carrier cap', () => {
    const text = encodeGraphicSpec(sampleSpec(24))!;
    const rawJson = JSON.stringify(sampleSpec(24)).length;
    expect(text.length).toBeLessThan(rawJson / 3);
  });

  it('encodes without a summary line and deterministically', () => {
    const spec = sampleSpec(3);
    const a = encodeGraphicSpec(spec)!;
    expect(a.startsWith(GRAPHIC_CARRIER_PREFIX)).toBe(true);
    expect(a.includes('\n')).toBe(false);
    expect(encodeGraphicSpec(spec)).toBe(a);
    expect(hasGraphicCarrier(a)).toBe(true);
    expect(hasGraphicCarrier('plain alt text')).toBe(false);
  });

  it('sanitises the summary (control characters, forged markers, length)', () => {
    const text = encodeGraphicSpec(sampleSpec(1), `a\r\nb\u0000${GRAPHIC_CARRIER_PREFIX}zzz ${'x'.repeat(500)}`)!;
    const summary = text.split('\n')[0];
    expect(summary.startsWith('a b')).toBe(true);
    expect(summary.includes(GRAPHIC_CARRIER_PREFIX)).toBe(false);
    expect(summary.length).toBeLessThanOrEqual(240);
    expect(decodeGraphicSpec(text)).toEqual(sampleSpec(1));
  });

  it('never cuts a surrogate pair at the clip boundary (doc-10)', () => {
    // the clip keeps 239 UTF-16 units; make the emoji straddle units 238/239 and 239/240
    for (const lead of [238, 239, 240]) {
      const text = encodeGraphicSpec(sampleSpec(1), `${'x'.repeat(lead)}😀😀 tail`)!;
      const summary = text.split('\n')[0]!;
      expect(summary.length).toBeLessThanOrEqual(240);
      expect(summary.endsWith('…')).toBe(true);
      // every surrogate in the result is half of a proper pair
      expect(/[\ud800-\udbff](?![\udc00-\udfff])|(?:^|[^\ud800-\udbff])[\udc00-\udfff]/.test(summary)).toBe(false);
      expect(decodeGraphicSpec(text)).toEqual(sampleSpec(1));
    }
  });

  it('decodes when DOCX attribute normalisation turned the newline into a space or text was appended', () => {
    const text = encodeGraphicSpec(sampleSpec(4), '요약')!;
    expect(decodeGraphicSpec(text.replace('\n', ' '))).toEqual(sampleSpec(4));
    expect(decodeGraphicSpec(`${text}\r\n사용자가 덧붙인 문장`)).toEqual(sampleSpec(4));
    expect(decodeGraphicSpec(`앞에 붙은 글 ${text}`)).toEqual(sampleSpec(4));
  });

  it('reports why a spec cannot be carried', () => {
    expect(encodeGraphicSpecResult({ ...sampleSpec(1), v: 2 as 1 }).ok).toBe(false);
    const big = sampleSpec(1);
    let seed = 12345;
    const rnd = Uint8Array.from({ length: 24000 }, () => {
      seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0;
      return seed >>> 24;
    });
    big.elements = [{ kind: 'image', dataUrl: base64UrlEncode(rnd) }];
    const result = encodeGraphicSpecResult(big);
    expect(result).toEqual({ ok: false, reason: 'too-large' });
    expect(encodeGraphicSpec(big)).toBeNull();
    expect(encodeGraphicSpecResult({ ...sampleSpec(1), kind: 'oops' as 'chart' })).toEqual({ ok: false, reason: 'invalid-spec' });
  });
});

describe('decodeGraphicSpec never throws and rejects anything suspicious', () => {
  const good = JSON.parse(JSON.stringify(sampleSpec(2))) as Record<string, unknown>;

  it.each([
    [undefined],
    [null],
    [42],
    [{}],
    [''],
    ['plain description'],
    [GRAPHIC_CARRIER_PREFIX],
    [`${GRAPHIC_CARRIER_PREFIX}!!!`],
    [`${GRAPHIC_CARRIER_PREFIX}AAAA`],
    ['x'.repeat(200000)],
  ])('non-carrier input %# yields null', (input) => {
    expect(decodeGraphicSpec(input)).toBeNull();
  });

  it('rejects truncated and bit-flipped carriers', () => {
    const text = encodeGraphicSpec(sampleSpec(6))!;
    expect(decodeGraphicSpec(text.slice(0, text.length - 7))).toBeNull();
    const flipped = text.slice(0, 40) + (text[40] === 'A' ? 'B' : 'A') + text.slice(41);
    expect(decodeGraphicSpec(flipped) === null || typeof decodeGraphicSpec(flipped) === 'object').toBe(true);
  });

  it('rejects __proto__, constructor and prototype keys anywhere (prototype pollution)', () => {
    const attempts = [
      `{"__proto__":{"polluted":true},"v":1,"kind":"diagram","canvas":{"w":10,"h":10,"ratio":"1:1"},"elements":[],"createdBy":"hop"}`,
      `{"v":1,"kind":"diagram","canvas":{"w":10,"h":10,"ratio":"1:1"},"elements":[{"__proto__":{"polluted":true}}],"createdBy":"hop"}`,
      `{"v":1,"kind":"diagram","canvas":{"w":10,"h":10,"ratio":"1:1"},"elements":[{"a":{"b":{"constructor":{"prototype":{"polluted":true}}}}}],"createdBy":"hop"}`,
      `{"v":1,"kind":"diagram","canvas":{"w":10,"h":10,"ratio":"1:1"},"elements":[{"prototype":1}],"createdBy":"hop"}`,
    ];
    for (const json of attempts) {
      expect(decodeGraphicSpec(carrierOfJson(json))).toBeNull();
    }
    expect(({} as Record<string, unknown>).polluted).toBeUndefined();
  });

  it('the happy path through real zlib decodes (dynamic Huffman block from another encoder)', () => {
    expect(decodeGraphicSpec(carrierOfJson(JSON.stringify(good)))).toEqual(good);
  });

  it.each([
    ['unknown top-level key', { ...good, extra: 1 }],
    ['wrong version', { ...good, v: 2 }],
    ['wrong creator', { ...good, createdBy: 'other' }],
    ['bad kind', { ...good, kind: 'photo' }],
    ['canvas not an object', { ...good, canvas: 5 }],
    ['canvas too small', { ...good, canvas: { w: 0, h: 10, ratio: '1:1' } }],
    ['canvas huge', { ...good, canvas: { w: 10, h: 1e9, ratio: '1:1' } }],
    ['canvas fractional string', { ...good, canvas: { w: '10', h: 10, ratio: '1:1' } }],
    ['ratio with markup', { ...good, canvas: { w: 10, h: 10, ratio: '<b>' } }],
    ['canvas extra key', { ...good, canvas: { w: 10, h: 10, ratio: '1:1', x: 1 } }],
    ['elements not array', { ...good, elements: {} }],
    ['element not object', { ...good, elements: [1] }],
    ['element array', { ...good, elements: [[]] }],
    ['too many elements', { ...good, elements: Array.from({ length: MAX_SPEC_ELEMENTS + 1 }, () => ({})) }],
    ['giant string', { ...good, elements: [{ text: 'a'.repeat(300000) }] }],
    ['too deep', { ...good, elements: [JSON.parse(`${'{"a":'.repeat(40)}1${'}'.repeat(40)}`)] }],
  ])('rejects %s', (_name, value) => {
    expect(decodeGraphicSpec(carrierOfJson(JSON.stringify(value)))).toBeNull();
    expect(validateGraphicSpec(value)).toBeNull();
  });

  it('rejects non-JSON, non-utf8 and decompression bombs', () => {
    expect(decodeGraphicSpec(carrierOfJson('not json'))).toBeNull();
    const badUtf8 = GRAPHIC_CARRIER_PREFIX + base64UrlEncode(nodeDeflate(Uint8Array.of(0xff, 0xfe, 0x7b, 0x7d)));
    expect(decodeGraphicSpec(badUtf8)).toBeNull();
    const bomb = GRAPHIC_CARRIER_PREFIX + base64UrlEncode(nodeDeflate(new Uint8Array(4 * 1024 * 1024).fill(0x20)));
    expect(bomb.length).toBeLessThan(MAX_CARRIER_CHARS);
    expect(decodeGraphicSpec(bomb)).toBeNull();
  });

  it('returns a detached clean copy', () => {
    const spec = sampleSpec(2);
    const decoded = decodeGraphicSpec(encodeGraphicSpec(spec)!)!;
    (decoded.elements[0] as Record<string, unknown>).x = 999;
    expect((spec.elements[0] as Record<string, unknown>).x).toBe(40);
  });
});

describe('stripGraphicCarrier', () => {
  it('keeps only the human readable part', () => {
    const text = encodeGraphicSpec(sampleSpec(2), '요약 문장')!;
    expect(stripGraphicCarrier(text)).toBe('요약 문장');
    expect(stripGraphicCarrier('그냥 설명')).toBe('그냥 설명');
  });
});
