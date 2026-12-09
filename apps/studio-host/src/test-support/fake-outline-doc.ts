/**
 * A tiny in-memory stand-in for the engine surface that `doc-outline-source` reads (test-only).
 * Methods answer like the real engine: character / paragraph properties are JSON strings.
 */
import type { DocOutlineWasmLike } from '../host/bridges/doc-outline-source';

export interface FakeParagraph {
  text: string;
  /** hundredths of a point, as the engine reports (1800 = 18 pt) */
  fontSize?: number;
  bold?: boolean;
  headType?: 'None' | 'Bullet' | 'Number' | 'Outline';
  paraLevel?: number;
}

export interface FakeOutlineDoc extends DocOutlineWasmLike {
  fileName: string;
  /** number of getTextRange calls so far (cap tests) */
  textReads: number;
}

export const H1: Pick<FakeParagraph, 'fontSize' | 'bold'> = { fontSize: 2000, bold: true };
export const H2: Pick<FakeParagraph, 'fontSize' | 'bold'> = { fontSize: 1600, bold: true };
export const H3: Pick<FakeParagraph, 'fontSize' | 'bold'> = { fontSize: 1300, bold: true };

export function para(text: string, extra: Partial<FakeParagraph> = {}): FakeParagraph {
  return { text, fontSize: 1100, ...extra };
}

export function fakeOutlineDoc(sections: FakeParagraph[][], fileName = 'Fake.docx'): FakeOutlineDoc {
  const doc: FakeOutlineDoc = {
    fileName,
    textReads: 0,
    pageCount: sections.some((s) => s.length > 0) ? 1 : 0,
    getSectionCount: () => sections.length,
    getParagraphCount: (sec) => sections[sec]?.length ?? 0,
    getParagraphLength: (sec, p) => sections[sec]?.[p]?.text.length ?? 0,
    getTextRange(sec, p, start, count) {
      doc.textReads += 1;
      const item = sections[sec]?.[p];
      if (!item) throw new Error('paragraph out of range');
      return item.text.slice(start, start + count);
    },
    getCharPropertiesAt: (sec, p) => JSON.stringify({ fontSize: sections[sec]?.[p]?.fontSize ?? 1100, bold: sections[sec]?.[p]?.bold === true }),
    getParaPropertiesAt: (sec, p) =>
      JSON.stringify({ headType: sections[sec]?.[p]?.headType ?? 'None', paraLevel: sections[sec]?.[p]?.paraLevel ?? 0 }),
  };
  return doc;
}
