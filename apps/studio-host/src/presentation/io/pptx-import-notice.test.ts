import { afterEach, describe, expect, it } from 'vitest';
import { setLocale } from '@/upstream/i18n';
import hopEn from '../../hop-i18n/locales/en';
import hopKo from '../../hop-i18n/locales/ko';
import { buildImportNotice, buildSkippedImagesNotice } from './pptx-import-notice';
import { emptyImportReport, type PptxImportReport } from './pptx-read-context';

const report = (patch: Partial<PptxImportReport>): PptxImportReport => ({ ...emptyImportReport(), ...patch });

afterEach(() => setLocale('ko'));

describe('PPTX import notice (pptx-03): ONE message for everything that was approximated', () => {
  it('is null for a clean import', () => {
    expect(buildImportNotice(emptyImportReport())).toBeNull();
    expect(buildSkippedImagesNotice(0)).toBeNull();
  });

  it('is a single message however many things were approximated (3 radar charts + shapes + SmartArt = one string)', () => {
    setLocale('en');
    const notice = buildImportNotice(report({ approximatedCharts: 3, approximatedShapes: 2, skippedObjects: 1 }));
    expect(notice).toBeTypeOf('string');
    expect(notice).toContain('3 charts');
    expect(notice).toContain('2 shapes');
    expect(notice).toContain('1 unsupported object was');
    expect(notice!.split('\n')).toHaveLength(1);
    expect(notice!.match(/The file was opened/g)).toHaveLength(1);
  });

  it('only mentions the categories that occurred', () => {
    setLocale('en');
    const notice = buildImportNotice(report({ approximatedCharts: 1 }))!;
    expect(notice).toContain('1 chart shown');
    expect(notice).not.toMatch(/shape|table|picture|unsupported/);
  });

  it('is written in Korean for the Korean UI and in English for the English UI', () => {
    const input = report({ approximatedCharts: 2, mergedTables: 1, unrenderableImages: 4 });
    setLocale('ko');
    const ko = buildImportNotice(input)!;
    expect(ko).toContain('차트 2개');
    expect(ko).toContain('표 1개');
    expect(ko).toContain('이미지 4개');
    expect(ko).not.toMatch(/[A-Za-z]{4,}/);
    setLocale('en');
    const en = buildImportNotice(input)!;
    expect(en).toContain('2 charts');
    expect(en).toContain('4 pictures');
    expect(en).not.toMatch(/[가-힣]/);
  });

  it('reports pictures that could not be stored on export', () => {
    setLocale('en');
    expect(buildSkippedImagesNotice(2)).toContain('2 pictures');
    setLocale('ko');
    expect(buildSkippedImagesNotice(2)).toContain('이미지 2개');
  });

  it('accepts an injected translator (pure)', () => {
    const keys: string[] = [];
    const text = buildImportNotice(report({ approximatedCharts: 1, mergedTables: 1 }), (key) => {
      keys.push(key);
      return key;
    });
    expect(text).toBe('hop.pptxIo.noticeSummary');
    expect(keys).toEqual(['hop.pptxIo.clauseCharts', 'hop.pptxIo.clauseTables', 'hop.pptxIo.clauseSeparator', 'hop.pptxIo.noticeSummary']);
  });

  it('has a Korean and an English string for every key, with the same placeholders and no vendor product names', () => {
    const keys = Object.keys(hopKo).filter((key) => key.startsWith('hop.pptxIo.'));
    expect(keys.length).toBeGreaterThanOrEqual(8);
    for (const key of keys) {
      const ko = hopKo[key];
      const en = hopEn[key];
      expect(en, key).toBeTypeOf('string');
      expect([...ko.matchAll(/\{(\w+)\}/g)].map((m) => m[1]).sort(), key).toEqual([...en.matchAll(/\{(\w+)\}/g)].map((m) => m[1]).sort());
      expect(`${ko} ${en}`, key).not.toMatch(/PowerPoint|Microsoft|Office|파워\s*포인트|오피스/i);
    }
  });
});
