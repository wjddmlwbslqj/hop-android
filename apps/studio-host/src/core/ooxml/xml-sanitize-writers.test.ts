import { describe, expect, it } from 'vitest';
import { createBlankDeck, createTextElement } from '../../presentation/model/slide-model';
import { writePptxBytes } from '../../presentation/io/pptx-write';
import { createEmptySheet, createWorkbook } from '../../spreadsheet/engine/workbook-model';
import { writeXlsxBytes } from '../../spreadsheet/io/xlsx-write';
import { readZipEntries } from '../docx/zip';
import { xmlText } from './chart-xml-primitives';

const decoder = new TextDecoder('utf-8');
// eslint-disable-next-line no-control-regex
const ILLEGAL = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/;

async function assertNoIllegalChars(bytes: Uint8Array): Promise<void> {
  const entries = await readZipEntries(bytes);
  for (const [name, data] of entries) {
    if (!/\.(xml|rels)$/.test(name)) continue;
    expect(ILLEGAL.test(decoder.decode(data)), name).toBe(false);
  }
}

describe('every OOXML writer strips characters that are illegal in XML 1.0', () => {
  it('XLSX: cell text, formula string results, sheet names and number formats', async () => {
    const sheet = createEmptySheet('Data\uFFFEsheet', 's1');
    sheet.cells['0:0'] = { raw: 'a\uFFFEb\uFFFFc\uD800d', value: 'a\uFFFEb\uFFFFc\uD800d' };
    sheet.cells['0:1'] = { raw: '="x"', value: 'x\uFFFFy' };
    sheet.cells['0:2'] = { raw: '1', value: 1, note: 'n\uFFFFote', style: { numFmt: '0\uFFFE0', fontFamily: 'F\uFFFFont' } };
    await assertNoIllegalChars(await writeXlsxBytes(createWorkbook('t.xlsx', [sheet])));
  });

  it('PPTX: text boxes carry no U+FFFF / lone surrogates', async () => {
    const deck = createBlankDeck('ko');
    deck.slides[0].elements.push(createTextElement({ x: 10, y: 10, w: 100, h: 40, text: 'a\uFFFFb\uFFFEc\uDC00d' }));
    await assertNoIllegalChars(await writePptxBytes(deck));
  });

  it('chart parts: xmlText is the same sanitizer', () => {
    expect(xmlText('a\uFFFFb\uD800c')).toBe('abc');
  });
});
