/**
 * Regression tests for the DOCX <-> engine codec with the REAL rhwp WASM engine (docx-01..06).
 * Engine offsets are Unicode code points; JS string offsets are UTF-16 units; character formatting must never
 * leak from one paragraph into the next; several inline pictures keep their order.
 */
import type { HwpDocument } from '@wasm/rhwp.js';
import { afterEach, beforeAll, describe, expect, it } from 'vitest';
import {
  BULLET_NUMBERING,
  WORD_LIKE_STYLES,
  buildMiniDocx,
  makeDocxTarget,
  paragraphXml,
} from '../../test-support/docx-fixtures';
import { createBlankDocument, createBridgeLike, loadRhwp, makePng } from '../../test-support/real-rhwp';
import { collectDocOutlineSourceSync, type DocOutlineWasmLike } from '../../host/bridges/doc-outline-source';
import { buildHandoutModel, handoutToDocxDocument } from '../../presentation/pure';
import { sampleDeck } from '../../presentation/test-support/deck-fixtures';
import { exportWasmToDocx, hydrateDocxDocumentIntoWasm, loadDocxIntoWasm, parseDocxBytes } from './index';
import type { DocxExportWasm } from './index';
import type { DocxParagraph, DocxTable } from './docx-model';

const opened: HwpDocument[] = [];
const blank = () => {
  const doc = createBlankDocument();
  opened.push(doc);
  return doc;
};
const parse = <T>(raw: string): T => JSON.parse(raw) as T;
const cps = (text: string) => Array.from(text);
const exportBridge = (doc: HwpDocument) =>
  ({ ...createBridgeLike(doc), doc }) as unknown as DocxExportWasm;

async function load(bytes: Uint8Array): Promise<HwpDocument> {
  const doc = blank();
  await loadDocxIntoWasm(makeDocxTarget(doc), bytes, 'fidelity.docx');
  return doc;
}

function paragraphText(doc: HwpDocument, para: number): string {
  const len = doc.getParagraphLength(0, para);
  return len > 0 ? doc.getTextRange(0, para, 0, len) : '';
}

function charProps(doc: HwpDocument, para: number, offset: number): Record<string, unknown> {
  return parse(doc.getCharPropertiesAt(0, para, offset));
}

async function firstParagraphRuns(bytes: Uint8Array): Promise<Array<{ text: string; bold?: boolean }>> {
  const parsed = await parseDocxBytes(bytes);
  const first = parsed.blocks[0] as DocxParagraph;
  return first.runs.map((run) => ({ text: run.text, bold: run.style.bold }));
}

afterEach(() => {
  while (opened.length > 0) opened.pop()!.free();
});

describe('DOCX codec fidelity with the real engine', () => {
  beforeAll(async () => {
    await loadRhwp();
  });

  describe('docx-01 export keeps characters outside the BMP', () => {
    it('does not drop a trailing character per emoji', async () => {
      const doc = blank();
      doc.insertText(0, 0, 0, 'a😀b"c');
      const exported = await exportWasmToDocx(exportBridge(doc));
      const runs = await firstParagraphRuns(exported);
      expect(runs.map((r) => r.text).join('')).toBe('a😀b"c');
    });

    it('keeps every character across a two-run paragraph with astral Hanja and combining marks', async () => {
      const doc = blank();
      const text = '𠮷野家 😀😀😀 é end';
      doc.insertText(0, 0, 0, text);
      const bold = cps(text).indexOf('😀');
      doc.applyCharFormat(0, 0, bold, bold + 3, JSON.stringify({ bold: true }));
      const exported = await exportWasmToDocx(exportBridge(doc));
      const runs = await firstParagraphRuns(exported);
      expect(runs.map((r) => r.text).join('')).toBe(text);
      expect(runs.find((r) => r.bold)?.text).toBe('😀😀😀');
    });

    it('keeps emoji and the following text inside table cells', async () => {
      const doc = blank();
      const table = parse<{ paraIdx: number; controlIdx: number }>(doc.createTable(0, 0, 0, 1, 1));
      doc.insertTextInCell(0, table.paraIdx, table.controlIdx, 0, 0, 0, '😀 cell 😀 tail');
      doc.applyCharFormatInCell(0, table.paraIdx, table.controlIdx, 0, 0, 9, 13, JSON.stringify({ italic: true }));
      const parsed = await parseDocxBytes(await exportWasmToDocx(exportBridge(doc)));
      const tbl = parsed.blocks.find((b): b is DocxTable => b.kind === 'table');
      const runs = tbl!.rows[0].cells[0].paragraphs[0].runs;
      expect(runs.map((r) => r.text).join('')).toBe('😀 cell 😀 tail');
      expect(runs.find((r) => r.style.italic)?.text).toBe('tail');
    });
  });

  describe('docx-04 import applies run formatting at code point offsets', () => {
    it('bolds exactly the bold run after emoji', async () => {
      const bytes = await buildMiniDocx({
        body: paragraphXml(['😀😀😀 plain ', ['BOLDTEXT', '<w:b/>'], ' tail end']),
      });
      const doc = await load(bytes);
      const text = paragraphText(doc, 0);
      expect(text).toBe('😀😀😀 plain BOLDTEXT tail end');
      const boldFlags = cps(text).map((_, i) => charProps(doc, 0, i).bold === true);
      const boldText = cps(text).filter((_, i) => boldFlags[i]).join('');
      expect(boldText).toBe('BOLDTEXT');
    });

    it('formats runs after emoji inside table cells at code point offsets', async () => {
      const cell = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${paragraphXml(['😀😀 ', ['BOLD', '<w:b/>'], ' end'])}</w:tc></w:tr></w:tbl>`;
      const doc = await load(await buildMiniDocx({ body: `${cell}${paragraphXml(['after'])}` }));
      const table = parse<Array<{ type: string; paraIdx: number; controlIdx: number }>>(
        JSON.stringify(parse<{ controls: Array<{ type: string; paraIdx: number; controlIdx: number }> }>(doc.getPageControlLayout(0)).controls),
      ).find((c) => c.type === 'table')!;
      const text = doc.getTextInCell(0, table.paraIdx, table.controlIdx, 0, 0, 0, 20);
      expect(text).toBe('😀😀 BOLD end');
      const boldAt = cps(text).map((_, i) =>
        parse<{ bold?: boolean }>(doc.getCellCharPropertiesAt(0, table.paraIdx, table.controlIdx, 0, 0, i)).bold === true,
      );
      expect(cps(text).filter((_, i) => boldAt[i]).join('')).toBe('BOLD');
    });
  });

  describe('docx-02 / docx-03 character formatting does not bleed across paragraphs', () => {
    it('keeps body paragraphs plain after a Heading 1 and an emphasised run', async () => {
      const body = [
        paragraphXml(['Heading One'], '<w:pStyle w:val="Heading1"/>'),
        paragraphXml(['Normal after heading']),
        paragraphXml([['bold italic run', '<w:b/><w:i/>']]),
        paragraphXml(['Normal after bold-italic']),
        paragraphXml(['list item'], '<w:pStyle w:val="ListBullet"/>'),
        paragraphXml(['Normal after list']),
      ].join('');
      const doc = await load(await buildMiniDocx({ body, styles: WORD_LIKE_STYLES, numbering: BULLET_NUMBERING }));
      expect(charProps(doc, 0, 0).bold).toBe(true);
      expect(charProps(doc, 0, 0).textColor).toBe('#365f91');
      for (const para of [1, 3, 4, 5]) {
        const props = charProps(doc, para, 0);
        expect(props.bold, `paragraph ${para} bold`).toBe(false);
        expect(props.italic, `paragraph ${para} italic`).toBe(false);
        expect(String(props.textColor).toLowerCase(), `paragraph ${para} colour`).toBe('#000000');
      }
      expect(charProps(doc, 2, 0).italic).toBe(true);
    });

    it('re-exports a hydrated handout-shaped document without leaking title formatting', async () => {
      const body = [
        paragraphXml(['Deck title'], '<w:pStyle w:val="Heading1"/>'),
        paragraphXml(['Body text one']),
        paragraphXml(['Body text two']),
      ].join('');
      const doc = await load(await buildMiniDocx({ body, styles: WORD_LIKE_STYLES }));
      const reparsed = await parseDocxBytes(await exportWasmToDocx(exportBridge(doc)));
      const paragraphs = reparsed.blocks.filter((b): b is DocxParagraph => b.kind === 'paragraph');
      expect(paragraphs[0].runs[0].style.bold).toBe(true);
      for (const para of paragraphs.slice(1, 3)) {
        expect(para.runs[0].style.bold).toBeUndefined();
        expect(para.runs[0].style.textColor).toBeUndefined();
      }
    });
  });

  describe('docx-05 several inline pictures in one paragraph keep their order', () => {
    it('keeps P1..P4 in document order after hydrating the DOCX', async () => {
      const png = makePng(8, 6);
      const drawing = (i: number, widthEmu: number) =>
        `<w:r><w:drawing><wp:inline><wp:extent cx="${widthEmu}" cy="635000"/><wp:docPr id="${i}" name="Picture ${i}" descr="alt-${i}"/>` +
        `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
        `<pic:blipFill><a:blip r:embed="rIdImg${i}"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
      const widths = [952500, 1016000, 1079500, 1143000];
      const body = `<w:p>${widths.map((w, i) => drawing(i + 1, w)).join('')}</w:p>`;
      const media = widths.map((_, i) => ({ name: `image${i + 1}.png`, bytes: png }));
      const doc = await load(await buildMiniDocx({ body, media }));
      const pictures = pictureDescriptions(doc);
      expect(pictures).toEqual(['alt-1', 'alt-2', 'alt-3', 'alt-4']);
    });

    it('interleaves pictures with text in source order', async () => {
      const png = makePng(8, 6);
      const drawing = (i: number) =>
        `<w:r><w:drawing><wp:inline><wp:extent cx="952500" cy="635000"/><wp:docPr id="${i}" name="P" descr="alt-${i}"/>` +
        `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
        `<pic:blipFill><a:blip r:embed="rIdImg${i}"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
      const body = `<w:p><w:r><w:t>A</w:t></w:r>${drawing(1)}<w:r><w:t>B</w:t></w:r>${drawing(2)}${drawing(3)}<w:r><w:t>C</w:t></w:r></w:p>`;
      const media = [1, 2, 3].map((i) => ({ name: `image${i}.png`, bytes: png }));
      const doc = await load(await buildMiniDocx({ body, media }));
      expect(paragraphText(doc, 0)).toBe('ABC');
      expect(pictureDescriptions(doc)).toEqual(['alt-1', 'alt-2', 'alt-3']);
      // the first two controls are the section / column definitions; the pictures follow 'A', 'AB' and 'AB'
      const positions = parse<number[]>(doc.getControlTextPositions(0, 0)).slice(2);
      expect(positions).toEqual([1, 2, 2]);
    });
  });

  describe('docx-06 no invented alt text', () => {
    it('leaves the description empty when the picture has no descr', async () => {
      const png = makePng(8, 6);
      const body =
        '<w:p><w:r><w:drawing><wp:inline><wp:extent cx="952500" cy="635000"/><wp:docPr id="1" name="image5.png"/>' +
        '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
        '<pic:blipFill><a:blip r:embed="rIdImg1"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
      const parsed = await parseDocxBytes(await buildMiniDocx({ body, media: [{ name: 'image5.png', bytes: png }] }));
      const image = (parsed.blocks[0] as DocxParagraph).runs.find((r) => r.image)?.image;
      expect(image?.alt).toBe('');
      const doc = await load(await buildMiniDocx({ body, media: [{ name: 'image5.png', bytes: png }] }));
      expect(pictureDescriptions(doc)).toEqual(['']);
    });
  });
});

const drawingXml = (i: number, widthEmu = 952500, descr = `alt-${i}`) =>
  `<w:r><w:drawing><wp:inline><wp:extent cx="${widthEmu}" cy="635000"/><wp:docPr id="${i}" name="Picture ${i}" descr="${descr}"/>` +
  '<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
  `<pic:blipFill><a:blip r:embed="rIdImg${i}"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;

function sequenceOf(paragraph: DocxParagraph): string[] {
  return paragraph.runs.map((run) => (run.image ? `[${run.image.alt}]` : run.text));
}

describe('DOCX save + reopen keeps the order of text and pictures (docx-05)', () => {
  beforeAll(async () => {
    await loadRhwp();
  });

  it('round-trips A [p1] B [p2] [p3] C in order', async () => {
    const png = makePng(8, 6);
    const body = `<w:p><w:r><w:t>A</w:t></w:r>${drawingXml(1)}<w:r><w:t>B</w:t></w:r>${drawingXml(2)}${drawingXml(3)}<w:r><w:t>C</w:t></w:r></w:p>`;
    const media = [1, 2, 3].map((i) => ({ name: `image${i}.png`, bytes: png }));
    const first = await load(await buildMiniDocx({ body, media }));
    const saved = await exportWasmToDocx(exportBridge(first));
    const reparsed = await parseDocxBytes(saved);
    expect(sequenceOf(reparsed.blocks[0] as DocxParagraph)).toEqual(['A', '[alt-1]', 'B', '[alt-2]', '[alt-3]', 'C']);
    // and once more through the engine
    const second = await load(saved);
    expect(pictureDescriptions(second)).toEqual(['alt-1', 'alt-2', 'alt-3']);
    const again = await parseDocxBytes(await exportWasmToDocx(exportBridge(second)));
    expect(sequenceOf(again.blocks[0] as DocxParagraph)).toEqual(['A', '[alt-1]', 'B', '[alt-2]', '[alt-3]', 'C']);
  });

  it('keeps six pictures of a picture-only paragraph (with carrier-sized descriptions) in order', async () => {
    const png = makePng(8, 6);
    const widths = [952500, 1016000, 1079500, 1143000, 1206500, 1270000];
    const descrs = widths.map((_, i) => `HOP-GRAPHIC/1:${'x'.repeat(40 * (i + 1))}-${i + 1}`);
    const body = `<w:p>${widths.map((w, i) => drawingXml(i + 1, w, descrs[i])).join('')}</w:p>`;
    const media = widths.map((_, i) => ({ name: `image${i + 1}.png`, bytes: png }));
    const first = await load(await buildMiniDocx({ body, media }));
    expect(pictureDescriptions(first)).toEqual(descrs);
    const saved = await exportWasmToDocx(exportBridge(first));
    const second = await load(saved);
    expect(pictureDescriptions(second)).toEqual(descrs);
    const widthsAfter = await parseDocxBytes(saved).then((doc) =>
      (doc.blocks[0] as DocxParagraph).runs.map((run) => run.image?.widthHu),
    );
    expect(widthsAfter).toEqual(widths.map((w) => Math.round(w / 127)));
  });
});

describe('docx-03 the slide handout keeps its own formatting through the engine', () => {
  beforeAll(async () => {
    await loadRhwp();
  });

  it('body, list, note and table text is not bold / coloured like the headings before it', async () => {
    const deck = sampleDeck();
    const blocks = buildHandoutModel(deck, {
      labels: { notes: 'Notes', slide: (i: number) => `Slide ${i}` },
      includeNotes: true,
      includeThumbnails: false,
    });
    const docx = handoutToDocxDocument(blocks, { images: new Map() });
    const doc = blank();
    hydrateDocxDocumentIntoWasm(makeDocxTarget(doc), docx, 'handout.docx');

    let paraIdx = 0;
    let checked = 0;
    for (const block of docx.blocks) {
      if (block.kind === 'table') {
        paraIdx += 1;
        continue;
      }
      const first = block.runs.find((run) => run.text.length > 0);
      if (first) {
        const props = charProps(doc, paraIdx, 0);
        const label = `paragraph ${paraIdx} '${first.text.slice(0, 20)}'`;
        expect(props.bold, `${label} bold`).toBe(first.style.bold === true);
        expect(props.italic, `${label} italic`).toBe(first.style.italic === true);
        expect(String(props.textColor), `${label} colour`).toBe(first.style.textColor ?? '#000000');
        expect(props.fontSize, `${label} size`).toBe(first.style.fontSizeHu ?? 1100);
        checked += 1;
      }
      paraIdx += 1;
    }
    expect(checked).toBeGreaterThan(8);
  });
});

describe('doc-05 DOCX list items stay bullets in the document outline', () => {
  beforeAll(async () => {
    await loadRhwp();
  });

  it('does not turn bold bullet items into headings of their own', async () => {
    const bold = '<w:b/>';
    const body = [
      paragraphXml(['Project plan'], '<w:pStyle w:val="Heading1"/>'),
      paragraphXml([['Schedule', bold]], '<w:pStyle w:val="ListBullet"/>'),
      paragraphXml([['Budget', bold]], '<w:pStyle w:val="ListBullet"/>'),
      paragraphXml(['Plain sentence that ends with a period.']),
      paragraphXml([['Standalone bold line', bold]]),
    ].join('');
    const doc = await load(await buildMiniDocx({ body, styles: WORD_LIKE_STYLES, numbering: BULLET_NUMBERING }));
    const source = collectDocOutlineSourceSync({ pageCount: doc.pageCount(), doc } as unknown as DocOutlineWasmLike);
    expect(source.entries.map((e) => `${e.kind === 'heading' ? 'H' : e.listed ? 'L' : 'P'}:${e.text}`)).toEqual([
      'H:Project plan',
      'L:Schedule',
      'L:Budget',
      'P:Plain sentence that ends with a period.',
      'H:Standalone bold line',
    ]);
  });
});

function pictureDescriptions(doc: HwpDocument): string[] {
  const out: string[] = [];
  const layout = parse<{ controls?: Array<{ type: string; paraIdx: number; controlIdx: number }> }>(doc.getPageControlLayout(0));
  const pics = (layout.controls ?? []).filter((c) => c.type === 'image');
  pics.sort((a, b) => a.paraIdx - b.paraIdx || a.controlIdx - b.controlIdx);
  for (const pic of pics) {
    out.push(String(parse<{ description?: string }>(doc.getPictureProperties(0, pic.paraIdx, pic.controlIdx)).description ?? ''));
  }
  return out;
}
