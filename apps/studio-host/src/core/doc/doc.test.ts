import { describe, expect, it } from 'vitest';
import { findOleStream, parseOleDirectory } from '../ole2';
import { writeOle2 } from '../ole2-write';
import { parseDocxBytes } from '../docx';
import { writeDocParagraphsAsDocx } from './doc-docx-write';
import { isDocBytes, readDoc } from './doc-read';
import { splitDocText } from './doc-text';
import { writeDoc } from './doc-write';
import { docToDocx, docxToDoc } from './index';
import type { DocParagraph } from './doc-model';

const SAMPLE: DocParagraph[] = [
  { runs: [{ text: 'Hello ' }, { text: 'bold', bold: true }, { text: ' and ' }, { text: 'italic', italic: true }] },
  { runs: [{ text: '한글 문단입니다.', underline: true }] },
  { runs: [] },
  { runs: [{ text: 'After break' }], pageBreakBefore: true },
];

function filled(length: number, seed: number): Uint8Array {
  return Uint8Array.from({ length }, (_, i) => (i * 31 + seed) & 0xff);
}

describe('writeOle2', () => {
  it('round-trips mini-stream and regular-sector streams through the OLE2 reader', () => {
    const streams = [
      { name: 'Small', data: filled(100, 1) },
      { name: 'Large', data: filled(70_000, 2) },
      { name: 'Edge', data: filled(4096, 3) },
      { name: 'Empty', data: new Uint8Array() },
    ];
    const ole = parseOleDirectory(writeOle2(streams));
    expect(ole).not.toBeNull();
    for (const stream of streams) expect(findOleStream(ole!, stream.name)).toEqual(stream.data);
  });
});

describe('splitDocText', () => {
  it('keeps field results, drops instructions, and counts tables and pictures', () => {
    const text = 'A\x13 PAGE \x141\x15 b\r\x01x\rc1\x07c2\x07\x07\x0cNext\r';
    const { paragraphs, stats } = splitDocText(text);
    expect(paragraphs.map((p) => p.runs.map((r) => r.text).join(''))).toEqual(['A1 b', 'x', 'c1\tc2', 'Next']);
    expect(paragraphs[3]!.pageBreakBefore).toBe(true);
    expect(stats).toEqual({ tableCells: 2, pictures: 1, fields: 1, noteReferences: 0 });
  });
});

describe('writeDoc / readDoc', () => {
  it('writes a Word 97 binary that the piece-table reader reads back', () => {
    const bytes = writeDoc(SAMPLE);
    expect(isDocBytes(bytes)).toBe(true);
    const word = findOleStream(parseOleDirectory(bytes)!, 'WordDocument')!;
    expect(new DataView(word.buffer, word.byteOffset).getUint16(0, true)).toBe(0xa5ec);
    const { paragraphs } = readDoc(bytes);
    expect(paragraphs.map((p) => p.runs.map((r) => r.text).join(''))).toEqual(['Hello bold and italic', '한글 문단입니다.', '', 'After break']);
    expect(paragraphs[3]!.pageBreakBefore).toBe(true);
  });

  it('rejects OLE2 files without a WordDocument stream', () => {
    const notDoc = writeOle2([{ name: 'FileHeader', data: filled(256, 0) }]);
    expect(isDocBytes(notDoc)).toBe(false);
  });
});

describe('docToDocx / docxToDoc', () => {
  it('converts DOCX to DOC keeping text and emphasis, and back to DOCX keeping text', async () => {
    const docx = await writeDocParagraphsAsDocx(SAMPLE);
    const parsed = await parseDocxBytes(docx);
    const boldRun = parsed.blocks[0]!.kind === 'paragraph' ? parsed.blocks[0]!.runs[1] : undefined;
    expect(boldRun?.style.bold).toBe(true);

    const toDoc = await docxToDoc(docx, 'report.docx');
    expect(toDoc.fileName).toBe('report.doc');
    expect(toDoc.notices.map((n) => n.key)).toEqual(['hop.docLegacy.writeKeepsTextAndEmphasis']);

    const back = await docToDocx(toDoc.bytes, toDoc.fileName);
    expect(back.fileName).toBe('report.docx');
    expect(back.notices.map((n) => n.key)).toContain('hop.docLegacy.readKeepsTextOnly');
    const reparsed = await parseDocxBytes(back.bytes);
    const texts = reparsed.blocks.map((b) => (b.kind === 'paragraph' ? b.runs.map((r) => r.text).join('') : ''));
    expect(texts).toEqual(['Hello bold and italic', '한글 문단입니다.', '', 'After break']);
  });
});
