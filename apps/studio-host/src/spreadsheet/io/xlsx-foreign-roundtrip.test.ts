import { describe, expect, it } from 'vitest';
import { buildForeignXlsx, type ForeignPackage } from '../../test-support/xlsx-foreign-fixture';
import type { Workbook, Worksheet } from '../engine/workbook-model';
import { readXlsx } from './xlsx-read';
import { writeXlsx } from './xlsx-write';

/** Foreign `.xlsx` shapes (sh-08 / sh-12 / xlsx-01 / xlsx-02): what the reader keeps, what survives a save. */

async function open(pkg: ForeignPackage) {
  return readXlsx(await buildForeignXlsx(pkg), 'foreign.xlsx');
}

async function roundTrip(pkg: ForeignPackage): Promise<{ first: Workbook; second: Workbook }> {
  const first = (await open(pkg)).workbook;
  const second = (await readXlsx((await writeXlsx(first)).bytes, 'again.xlsx')).workbook;
  return { first, second };
}

const sheetOf = (wb: Workbook): Worksheet => wb.sheets[0];

describe('sh-08: Excel spellings of newer functions', () => {
  it('reads _xlfn. and _xlws. prefixes as the plain function names and evaluates them', async () => {
    const { workbook } = await open({
      sharedStrings: ['a', 'b'],
      sheets: [
        {
          name: 'S',
          body:
            '<sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c>' +
            '<c r="C1" t="str"><f>_xlfn.CONCAT(A1,B1)</f><v>stale</v></c>' +
            '<c r="D1"><f>_xlfn.IFS(1&gt;2,"x",TRUE,"y")</f><v>0</v></c>' +
            '<c r="E1"><f>_xlfn._xlws.SORT(F1:F2)</f><v>0</v></c></row></sheetData>',
        },
      ],
    });
    const s = sheetOf(workbook);
    expect(s.cells['0:2'].raw).toBe('=CONCAT(A1,B1)');
    expect(s.cells['0:2'].value).toBe('ab');
    expect(s.cells['0:3'].raw).toBe('=IFS(1>2,"x",TRUE,"y")');
    expect(s.cells['0:3'].value).toBe('y');
    expect(s.cells['0:4'].raw).toBe('=SORT(F1:F2)');
  });
});

describe('shared formulas, error constants and text that looks like a formula', () => {
  it('expands shared formulas into one formula per cell', async () => {
    const { workbook } = await open({
      sheets: [
        {
          name: 'S',
          body:
            '<sheetData>' +
            '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f t="shared" ref="B1:B3" si="0">A1*2</f><v>2</v></c></row>' +
            '<row r="2"><c r="A2"><v>5</v></c><c r="B2"><f t="shared" si="0"/><v>10</v></c></row>' +
            '<row r="3"><c r="A3"><v>7</v></c><c r="B3"><f t="shared" si="0"/><v>14</v></c></row>' +
            '</sheetData>',
        },
      ],
    });
    const s = sheetOf(workbook);
    expect([s.cells['0:1'].raw, s.cells['1:1'].raw, s.cells['2:1'].raw]).toEqual(['=A1*2', '=A2*2', '=A3*2']);
    expect([s.cells['0:1'].value, s.cells['1:1'].value, s.cells['2:1'].value]).toEqual([2, 10, 14]);
  });

  it('reads error constants as errors and `=...` text as text', async () => {
    const { workbook } = await open({
      sharedStrings: ['=1+1'],
      sheets: [
        {
          name: 'S',
          body: '<sheetData><row r="1"><c r="A1" t="e"><v>#DIV/0!</v></c><c r="B1" t="s"><v>0</v></c></row></sheetData>',
        },
      ],
    });
    const s = sheetOf(workbook);
    expect(s.cells['0:0'].value).toEqual({ error: '#DIV/0!' });
    // text stays text: it is neither evaluated nor written back as a formula
    expect(s.cells['0:1'].raw).toBe("'=1+1");
    expect(s.cells['0:1'].value).toBe('=1+1');
  });
});

describe('xlsx-02: hidden rows and columns survive', () => {
  const pkg: ForeignPackage = {
    sheets: [
      {
        name: 'S',
        body:
          '<cols><col min="2" max="2" width="10" hidden="1" customWidth="1"/><col min="3" max="3" width="20" customWidth="1"/></cols>' +
          '<sheetData>' +
          '<row r="1"><c r="A1"><v>1</v></c></row>' +
          '<row r="2" hidden="1"><c r="A2"><v>2</v></c></row>' +
          '<row r="3" ht="30" customHeight="1"><c r="A3"><v>3</v></c></row>' +
          '</sheetData>',
      },
    ],
  };

  it('reads them as zero-size rows/columns', async () => {
    const s = sheetOf((await open(pkg)).workbook);
    expect(s.rowHeights[1]).toBe(0);
    expect(s.colWidths[1]).toBe(0);
    expect(s.rowHeights[2]).toBe(40);
    expect(s.colWidths[2]).toBe(160);
  });

  it('writes them as hidden and reads them back the same', async () => {
    const { first, second } = await roundTrip(pkg);
    const a = sheetOf(first);
    const b = sheetOf(second);
    expect(b.rowHeights[1]).toBe(0);
    expect(b.colWidths[1]).toBe(0);
    expect(b.rowHeights[2]).toBe(a.rowHeights[2]);
    expect(b.colWidths[2]).toBe(a.colWidths[2]);
  });

  it('keeps a hidden row that holds no cells', async () => {
    const s = sheetOf((await roundTrip({ sheets: [{ name: 'S', body: '<sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="5" hidden="1"/></sheetData>' }] })).second);
    expect(s.rowHeights[4]).toBe(0);
  });
});

describe('xlsx-01: conditional formatting', () => {
  const dxfStyles =
    '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
    '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>' +
    '<dxfs count="1"><dxf><font><color rgb="FF9C0006"/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs>';

  const cfBody =
    '<sheetData><row r="1"><c r="A1"><v>5</v></c><c r="A2"><v>15</v></c></row></sheetData>' +
    '<conditionalFormatting sqref="A1:A9"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>10</formula></cfRule></conditionalFormatting>' +
    '<conditionalFormatting sqref="B1:B9"><cfRule type="colorScale" priority="2"><colorScale><cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/><color rgb="FFF8696B"/><color rgb="FFFFEB84"/><color rgb="FF63BE7B"/></colorScale></cfRule></conditionalFormatting>' +
    '<conditionalFormatting sqref="C1:C9"><cfRule type="dataBar" priority="3"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule></conditionalFormatting>' +
    '<conditionalFormatting sqref="D1:D9"><cfRule type="duplicateValues" dxfId="0" priority="4"/></conditionalFormatting>' +
    '<conditionalFormatting sqref="E1:E9"><cfRule type="containsText" dxfId="0" priority="5" operator="containsText" text="err"><formula>NOT(ISERROR(SEARCH("err",E1)))</formula></cfRule></conditionalFormatting>' +
    '<conditionalFormatting sqref="F1:F9"><cfRule type="top10" dxfId="0" priority="6" rank="3"/></conditionalFormatting>';

  it('reads the five UI kinds and counts the unsupported one', async () => {
    const { workbook, dropped } = await open({ styles: dxfStyles, sheets: [{ name: 'S', body: cfBody }] });
    const rules = sheetOf(workbook).conditionalRules ?? [];
    expect(rules.map((r) => r.kind)).toEqual(['gt', 'colorScale', 'dataBar', 'duplicate', 'contains']);
    expect(rules[0]).toMatchObject({ kind: 'gt', operand: '10', bg: '#FFC7CE', color: '#9C0006' });
    expect(dropped).toContainEqual({ kind: 'conditionalFormat', count: 1 });
  });

  it('writes them back so that a second open yields the same rules', async () => {
    const { first, second } = await roundTrip({ styles: dxfStyles, sheets: [{ name: 'S', body: cfBody }] });
    const strip = (wb: Workbook) => (sheetOf(wb).conditionalRules ?? []).map(({ id: _id, ...rest }) => rest);
    expect(strip(second)).toEqual(strip(first));
  });
});

describe('xlsx-01: data validation', () => {
  const body =
    '<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>' +
    '<dataValidations count="2">' +
    '<dataValidation type="whole" operator="between" allowBlank="1" showErrorMessage="1" errorTitle="Bad" error="1 to 10" sqref="A1:A9"><formula1>1</formula1><formula2>10</formula2></dataValidation>' +
    '<dataValidation type="list" allowBlank="1" sqref="B1:B9"><formula1>"x,y,z"</formula1></dataValidation>' +
    '</dataValidations>';

  it('keeps the rules through open and save', async () => {
    const { first, second } = await roundTrip({ sheets: [{ name: 'S', body }] });
    expect(sheetOf(first).validations).toHaveLength(2);
    expect(sheetOf(second).validations).toEqual(sheetOf(first).validations);
    expect(sheetOf(second).validations?.[0]).toMatchObject({ attrs: { type: 'whole', sqref: 'A1:A9', errorTitle: 'Bad' }, formula1: '1', formula2: '10' });
    expect(sheetOf(second).validations?.[1].formula1).toBe('"x,y,z"');
  });
});

describe('xlsx-01: comments and defined names', () => {
  const pkg: ForeignPackage = {
    workbookExtra: '<definedNames><definedName name="Total">S!$A$1:$A$3</definedName><definedName name="Local" localSheetId="0">S!$B$1</definedName></definedNames>',
    sheets: [
      {
        name: 'S',
        body: '<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><legacyDrawing r:id="rId1"/>',
        rels: [
          ['rId1', 'vmlDrawing', '../drawings/vmlDrawing1.vml'],
          ['rId2', 'comments', '../comments1.xml'],
        ],
      },
    ],
    parts: {
      'xl/comments1.xml':
        '<?xml version="1.0" encoding="UTF-8"?><comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Kim</author></authors>' +
        '<commentList><comment ref="A1" authorId="0"><text><r><t>check this &amp; that</t></r></text></comment></commentList></comments>',
      'xl/drawings/vmlDrawing1.vml': '<xml xmlns:v="urn:schemas-microsoft-com:vml"></xml>',
    },
    contentTypeOverrides: ['<Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>'],
  };

  it('reads the comment as a note and the names as defined names', async () => {
    const { workbook } = await open(pkg);
    expect(sheetOf(workbook).cells['0:0'].note).toBe('check this & that');
    expect(workbook.definedNames?.map((n) => n.name)).toEqual(['Total', 'Local']);
    expect(workbook.definedNames?.find((n) => n.name === 'Local')?.sheetId).toBe(sheetOf(workbook).id);
  });

  it('survives a save', async () => {
    const { second } = await roundTrip(pkg);
    expect(sheetOf(second).cells['0:0'].note).toBe('check this & that');
    expect(second.definedNames?.map((n) => `${n.name}=${n.ref}`)).toEqual(['Total=S!$A$1:$A$3', 'Local=S!$B$1']);
  });
});

describe('xlsx-02 / sh-12: what HOP cannot keep is counted, once per kind', () => {
  it('reports nothing for a plain workbook', async () => {
    const { dropped } = await open({ sheets: [{ name: 'S', body: '<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>' }] });
    expect(dropped).toEqual([]);
  });

  it('reports hyperlinks, tables, protection, hidden sheets, pivot tables and external links', async () => {
    const { dropped, workbook } = await open({
      workbookExtra: '<workbookProtection lockStructure="1"/>',
      sheets: [
        {
          name: 'S',
          body:
            '<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><sheetProtection sheet="1"/>' +
            '<hyperlinks><hyperlink ref="A1" r:id="rId1"/><hyperlink ref="A2" location="S!B1"/></hyperlinks><tableParts count="1"><tablePart r:id="rId2"/></tableParts>',
          rels: [['rId1', 'hyperlink', 'https://example.com/']],
        },
        { name: 'H', state: 'hidden', body: '<sheetData/>' },
      ],
      parts: { 'xl/pivotTables/pivotTable1.xml': '<pivotTableDefinition/>', 'xl/externalLinks/externalLink1.xml': '<externalLink/>' },
    });
    const byKind = Object.fromEntries(dropped.map((d) => [d.kind, d.count]));
    expect(byKind).toEqual({ table: 1, hyperlink: 2, pivotTable: 1, externalLink: 1, protection: 2, hiddenSheet: 1 });
    expect(workbook.source).toEqual({ fileName: 'foreign.xlsx', dropped });
    // the hidden sheet is still opened (it is shown: HOP has no hidden sheets)
    expect(workbook.sheets.map((s) => s.name)).toEqual(['S', 'H']);
  });

  it('keeps the cell content of dropped features (nothing silently disappears from the grid)', async () => {
    const { second } = await roundTrip({
      sheets: [{ name: 'S', body: '<sheetData><row r="1"><c r="A1"><v>7</v></c></row></sheetData><hyperlinks><hyperlink ref="A1" location="S!B1"/></hyperlinks>' }],
    });
    expect(sheetOf(second).cells['0:0'].raw).toBe('7');
  });
});
