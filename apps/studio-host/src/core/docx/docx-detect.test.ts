import { zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { convertDocxToHwpx, convertHwpxToDocx, DOCX_MIME, isDocxBytes, isDocxFileName } from './index';
import { buildDocx, paragraph, run } from './test-support/docx-fixture';
import { attr, childElements, parseXml, textContent } from './xml';
import { serializeXml } from './xml-writer';

const encode = (text: string) => new TextEncoder().encode(text);

describe('DOCX detection', () => {
  it('matches .docx names case-insensitively', () => {
    expect(isDocxFileName('report.docx')).toBe(true);
    expect(isDocxFileName('보고서.DOCX')).toBe(true);
    expect(isDocxFileName('C:\\docs\\Plan.DocX')).toBe(true);
    expect(isDocxFileName('report.docx?download=1')).toBe(true);
    expect(isDocxFileName('report.doc')).toBe(false);
    expect(isDocxFileName('report.hwpx')).toBe(false);
    expect(isDocxFileName('docx')).toBe(false);
    expect(DOCX_MIME).toBe('application/vnd.openxmlformats-officedocument.wordprocessingml.document');
  });

  it('detects ZIP packages that contain word/document.xml', () => {
    expect(isDocxBytes(buildDocx({ body: paragraph(run('x')) }))).toBe(true);
    expect(isDocxBytes(zipSync({ 'Contents/section0.xml': encode('<x/>') }))).toBe(false);
    expect(isDocxBytes(encode('PK not really a zip'))).toBe(false);
    expect(isDocxBytes(new Uint8Array())).toBe(false);
  });

  it('rejects input that is not DOCX (import) or HWPX (export)', () => {
    expect(() => convertDocxToHwpx(encode('plain text'))).toThrow();
    expect(() => convertHwpxToDocx(new Uint8Array())).toThrow('ZIP_INVALID');
    expect(() => convertHwpxToDocx(buildDocx({ body: paragraph(run('x')) }))).toThrow('HWPX_INVALID');
  });
});

describe('XML parser', () => {
  it('canonicalizes namespace prefixes and decodes entities', () => {
    const root = parseXml(
      '<?xml version="1.0"?><!-- c --><x:doc xmlns:x="urn:main" xmlns:y="urn:other"><x:p y:a="1 &amp; 2">A&lt;B&#xAC00;<![CDATA[<raw>]]></x:p><x:e></x:e></x:doc>',
      { canonicalPrefixes: { 'urn:main': 'w' } },
    );
    expect(root.name).toBe('w:doc');
    const [p, e] = childElements(root);
    expect(p?.name).toBe('w:p');
    expect(attr(p!, 'y:a')).toBe('1 & 2');
    expect(textContent(p!)).toBe('A<B가<raw>');
    expect(e?.expanded).toBe(true);
  });

  it('throws on malformed XML and round-trips through the serializer', () => {
    expect(() => parseXml('<a><b></a>')).toThrow('XML_MALFORMED');
    const root = parseXml('<a k="&quot;q&quot;"><b>x &amp; y</b><c/><d></d></a>');
    expect(serializeXml(root, false)).toBe('<a k="&quot;q&quot;"><b>x &amp; y</b><c/><d></d></a>');
  });
});
