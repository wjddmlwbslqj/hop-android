import { describe, expect, it } from 'vitest';
import { childElements, findDescendants, parseXml, textContent } from '../../core/docx/xml';
import { readZipEntries } from '../../core/docx/zip';
import { validateWorksheetOrder } from '../../test-support/ooxml-order';
import { recalculateWorkbook } from '../engine/calc-engine';
import { createEmptySheet, createWorkbook, type CellData, type Workbook } from '../engine/workbook-model';
import { readXlsx } from './xlsx-read';
import { writeXlsx } from './xlsx-write';
import { MAX_CELL_TEXT } from './xlsx-cell-write';

const decoder = new TextDecoder('utf-8');

function sheetWith(cells: Record<string, CellData>): Workbook {
  const sheet = createEmptySheet('Data', 's1');
  Object.assign(sheet.cells, cells);
  const wb = createWorkbook('t.xlsx', [sheet]);
  recalculateWorkbook(wb);
  return wb;
}

async function written(wb: Workbook): Promise<{ entries: Map<string, Uint8Array>; sheet: string; report: Awaited<ReturnType<typeof writeXlsx>>['report'] }> {
  const { bytes, report } = await writeXlsx(wb);
  const entries = await readZipEntries(bytes);
  return { entries, sheet: decoder.decode(entries.get('xl/worksheets/sheet1.xml')), report };
}

/** `<c>` element of the sheet by reference. */
function cellOf(sheetXml: string, ref: string) {
  return findDescendants(parseXml(sheetXml), 'c').find((c) => c.attrs.r === ref);
}

describe('sh-08: formulas keep the _xlfn. spelling Excel needs', () => {
  it('writes newer functions with the prefix and reads Excel spellings back without it', async () => {
    const wb = sheetWith({
      '0:0': { raw: 'a', value: 'a' },
      '0:1': { raw: 'b', value: 'b' },
      '0:2': { raw: '=CONCAT(A1,B1)', value: null },
      '0:3': { raw: '=IFS(1>2,"x",TRUE,"y")', value: null },
      '0:4': { raw: '=XLOOKUP("a",A1:B1,A1:B1)', value: null },
    });
    const { sheet, entries } = await written(wb);
    expect(textContent(cellOf(sheet, 'C1')!.children.find((c) => typeof c !== 'string' && c.local === 'f') as never)).toBe('_xlfn.CONCAT(A1,B1)');
    expect(sheet).toContain('<f>_xlfn.IFS(1&gt;2,&quot;x&quot;,TRUE,&quot;y&quot;)</f>');
    expect(sheet).toContain('<f>_xlfn.XLOOKUP(&quot;a&quot;,A1:B1,A1:B1)</f>');
    // and back: the HOP engine knows these functions, so the values evaluate
    const again = (await readXlsx(await (await writeXlsx(wb)).bytes, 'again.xlsx')).workbook.sheets[0];
    expect(again.cells['0:2']).toMatchObject({ raw: '=CONCAT(A1,B1)', value: 'ab' });
    expect(again.cells['0:3']).toMatchObject({ raw: '=IFS(1>2,"x",TRUE,"y")', value: 'y' });
    expect(entries.has('xl/worksheets/sheet1.xml')).toBe(true);
  });
});

describe('sh-11: nothing Excel cannot parse reaches <f>', () => {
  it('stores malformed formulas as text and counts them', async () => {
    const wb = sheetWith({
      '0:0': { raw: '=SUM(A1:)', value: null },
      '0:1': { raw: '=1+', value: null },
      '0:2': { raw: '=SUM((1,2)', value: null },
      '0:3': { raw: '=FOO(1)', value: null },
      '0:4': { raw: '=SUM(1;2)', value: null },
    });
    const { sheet, report, entries } = await written(wb);
    const shared = findDescendants(parseXml(decoder.decode(entries.get('xl/sharedStrings.xml'))), 't').map((t) => textContent(t));
    expect(shared).toEqual(['=SUM(A1:)', '=1+', '=SUM((1,2)']);
    for (const ref of ['A1', 'B1', 'C1']) {
      const cell = cellOf(sheet, ref)!;
      expect(cell.attrs.t).toBe('s');
      expect(findDescendants(cell, 'f')).toHaveLength(0);
    }
    // =FOO(1) is valid syntax (Excel stores unknown functions and shows #NAME?); `;` becomes `,`
    expect(sheet).toContain('<f>FOO(1)</f>');
    expect(sheet).toContain('<f>SUM(1,2)</f>');
    expect(report.invalidFormulas).toBe(3);
  });

  it('keeps the typed text recoverable after a save and re-open', async () => {
    const wb = sheetWith({ '0:0': { raw: '=SUM(A1:)', value: null } });
    const reopened = (await readXlsx((await writeXlsx(wb)).bytes, 'x.xlsx')).workbook.sheets[0];
    expect(reopened.cells['0:0'].value).toBe('=SUM(A1:)');
  });

  it('formulas into parts HOP does not write (external workbook, table) are stored as their last value', async () => {
    const wb = sheetWith({
      '0:0': { raw: "='[1]Sheet1'!A1+1", value: 42 },
      '0:1': { raw: '=SUM(Table1[Sales])', value: 7 },
    });
    const { sheet, report } = await written(wb);
    expect(sheet).not.toContain('[1]');
    expect(sheet).not.toContain('Table1');
    expect(cellOf(sheet, 'A1')!.children.some((c) => typeof c !== 'string' && c.local === 'v')).toBe(true);
    expect(report.valueOnlyFormulas).toBe(2);
  });

  it('rejects formulas beyond Excel\'s 8192 character limit', async () => {
    const wb = sheetWith({ '0:0': { raw: `="${'a'.repeat(8200)}"`, value: 'a' } });
    const { sheet, report } = await written(wb);
    expect(sheet).not.toContain('<f>');
    expect(report.invalidFormulas).toBe(1);
  });

  it('every worksheet it writes keeps the CT_Worksheet element order', async () => {
    const { sheet } = await written(sheetWith({ '0:0': { raw: '=SUM(A1:)', value: null } }));
    expect(validateWorksheetOrder(sheet)).toEqual([]);
  });
});

describe('xlsx-03: circular references write a valid error literal', () => {
  it('maps #CIRC! to #VALUE! and never emits an unknown error code', async () => {
    const wb = sheetWith({ '7:3': { raw: '=D8+1', value: null }, '8:0': { raw: '=A9', value: null } });
    const cell = wb.sheets[0].cells['7:3'];
    expect(cell.value).toEqual({ error: '#CIRC!' });
    const { sheet, report } = await written(wb);
    const c = cellOf(sheet, 'D8')!;
    expect(c.attrs.t).toBe('e');
    expect(textContent(findDescendants(c, 'v')[0])).toBe('#VALUE!');
    expect(sheet).not.toContain('#CIRC!');
    expect(report.circularReferences).toBe(2);
    for (const el of findDescendants(parseXml(sheet), 'c').filter((e) => e.attrs.t === 'e')) {
      expect(['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A']).toContain(textContent(findDescendants(el, 'v')[0]));
    }
  });
});

describe('xlsx-04: text above 32,767 characters is clamped and reported', () => {
  it('clamps cell text and cached formula strings, never splitting a surrogate pair', async () => {
    const long = 'x'.repeat(40000);
    const emoji = `${'y'.repeat(MAX_CELL_TEXT - 1)}😀tail`;
    const wb = sheetWith({
      '0:0': { raw: long, value: long },
      '0:1': { raw: '="a"&A1', value: null },
      '0:2': { raw: emoji, value: emoji },
    });
    const { entries, sheet, report } = await written(wb);
    const strings = findDescendants(parseXml(decoder.decode(entries.get('xl/sharedStrings.xml'))), 't').map((t) => textContent(t));
    expect(Math.max(...strings.map((s) => s.length))).toBeLessThanOrEqual(MAX_CELL_TEXT);
    expect(strings[0]).toHaveLength(MAX_CELL_TEXT);
    expect(strings[1]).toHaveLength(MAX_CELL_TEXT - 1); // the emoji pair would have been cut in half
    const cached = textContent(findDescendants(cellOf(sheet, 'B1')!, 'v')[0]);
    expect(cached.length).toBeLessThanOrEqual(MAX_CELL_TEXT);
    expect(report.truncatedTexts).toBe(3);
    // the workbook in memory is untouched
    expect(wb.sheets[0].cells['0:0'].raw).toHaveLength(40000);
  });

  it('short text produces an empty report', async () => {
    const { report } = await written(sheetWith({ '0:0': { raw: 'hello', value: 'hello' }, '0:1': { raw: '=A1', value: null } }));
    expect(report).toEqual({ truncatedTexts: 0, invalidFormulas: 0, valueOnlyFormulas: 0, circularReferences: 0 });
  });
});

describe('workbook.xml', () => {
  it('asks Excel to recalculate on open and parses as the CT_Workbook sequence', async () => {
    const { entries } = await written(sheetWith({ '0:0': { raw: '1', value: 1 } }));
    const wbXml = parseXml(decoder.decode(entries.get('xl/workbook.xml')));
    expect(childElements(wbXml).map((c) => c.local)).toEqual(['bookViews', 'sheets', 'calcPr']);
    expect(childElements(wbXml, 'calcPr')[0].attrs.fullCalcOnLoad).toBe('1');
  });
});
