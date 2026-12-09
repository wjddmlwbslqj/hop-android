import { describe, expect, it } from 'vitest';
import { escapeXml, parseXml, stripIllegalXmlChars } from './xml';

describe('shared XML 1.0 sanitizer', () => {
  it('strips C0 controls, the U+FFFE/U+FFFF noncharacters and lone surrogates', () => {
    expect(stripIllegalXmlChars('a\u0000b\u0008c\u000bd\u000ce\u001ff')).toBe('abcdef');
    expect(stripIllegalXmlChars('a\uFFFEb\uFFFFc')).toBe('abc');
    expect(stripIllegalXmlChars('a\uD800b\uDC00c')).toBe('abc');
    // a high surrogate at the very end and a reversed pair are lone surrogates too
    expect(stripIllegalXmlChars('x\uD83D')).toBe('x');
    expect(stripIllegalXmlChars('\uDE00\uD83D')).toBe('');
  });

  it('keeps everything the XML 1.0 Char production allows', () => {
    const legal = 'tab\there\nline\rend 한글 😀 \u{1F600}\u{20000} \u007f\u0085 �';
    expect(stripIllegalXmlChars(legal)).toBe(legal);
  });

  it('escapeXml applies the same strict sanitizing before escaping', () => {
    expect(escapeXml('a\uFFFF<b>&"\'\uD800')).toBe('a&lt;b&gt;&amp;&quot;&apos;');
  });

  it('produces text the project XML parser reads back', () => {
    const text = 'Q&A <1> "2" \'3\' 😀';
    const r = parseXml(`<r a="${escapeXml(text)}">${escapeXml(text)}</r>`);
    expect(r.attrs.a).toBe(text);
    expect(r.children).toEqual([text]);
  });
});
