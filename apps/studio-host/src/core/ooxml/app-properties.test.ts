import { describe, expect, it } from 'vitest';
import { createBlankDeck } from '../../presentation/model/slide-model';
import { writePptxBytes } from '../../presentation/io/pptx-write';
import { createWorkbook } from '../../spreadsheet/engine/workbook-model';
import { writeXlsxBytes } from '../../spreadsheet/io/xlsx-write';
import { readZipEntries } from '../docx/zip';
import { buildAppPropertiesXml, formatAppVersion } from './app-properties';

const decoder = new TextDecoder('utf-8');

describe('docProps/app.xml metadata', () => {
  it('formats HOP versions as the ECMA-376 XX.YYYY form', () => {
    expect(formatAppVersion('0.5.4')).toBe('00.0504');
    expect(formatAppVersion('1.12.30')).toBe('01.1230');
    expect(formatAppVersion('2.0')).toBe('02.0000');
    expect(formatAppVersion('nope')).toBeNull();
    expect(formatAppVersion(undefined)).toBeNull();
  });

  it('names HOP, never a vendor build number', () => {
    const xml = buildAppPropertiesXml({}, '0.5.4');
    expect(xml).toContain('<Application>HOP</Application>');
    expect(xml).toContain('<AppVersion>00.0504</AppVersion>');
    expect(xml).not.toContain('16.0000');
    expect(buildAppPropertiesXml({ slides: 3 }, undefined)).toContain('<Slides>3</Slides>');
    expect(buildAppPropertiesXml({}, undefined)).not.toContain('AppVersion');
  });

  it('XLSX and PPTX writers use the same Application name', async () => {
    const xlsx = await readZipEntries(await writeXlsxBytes(createWorkbook('a.xlsx')));
    const pptx = await readZipEntries(await writePptxBytes(createBlankDeck('ko')));
    const xlsxApp = decoder.decode(xlsx.get('docProps/app.xml'));
    const pptxApp = decoder.decode(pptx.get('docProps/app.xml'));
    expect(xlsxApp).toContain('<Application>HOP</Application>');
    expect(pptxApp).toContain('<Application>HOP</Application>');
    expect(pptxApp).not.toContain('16.0000');
    expect(pptxApp).toContain('<Slides>');
  });
});
