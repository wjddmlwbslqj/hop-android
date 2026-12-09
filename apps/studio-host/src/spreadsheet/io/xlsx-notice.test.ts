import { setLocale } from '@/upstream/i18n';
import { afterEach, describe, expect, it } from 'vitest';
import { t } from '../../hop-i18n';
import { DROPPED_KIND_ORDER } from './xlsx-features';
import { buildOpenNotice, buildSaveCopyPrompt, buildWriteReportNotice, copyFileName, describeDropped } from './xlsx-notice';
import { createWriteReport } from './xlsx-write-report';

afterEach(() => setLocale('ko'));

describe('xlsx notices (sh-12 / xlsx-02)', () => {
  it('names every dropped kind in both languages, with its count and no raw key', () => {
    const all = DROPPED_KIND_ORDER.map((kind, i) => ({ kind, count: i + 1 }));
    for (const lang of ['ko', 'en'] as const) {
      setLocale(lang);
      const text = describeDropped(all, t);
      expect(text).not.toContain('hop.xlsxIo');
      expect(text).not.toContain('{n}');
      for (const item of all) expect(text).toContain(String(item.count));
    }
  });

  it('builds ONE open notice that lists the dropped kinds and offers a copy', () => {
    setLocale('en');
    const notice = buildOpenNotice([{ kind: 'picture', count: 2 }, { kind: 'pivotTable', count: 1 }], t);
    expect(notice).toContain('Pictures: 2; Pivot tables: 1');
    expect(notice).toContain('save a copy');
    setLocale('ko');
    expect(buildOpenNotice([{ kind: 'picture', count: 2 }], t)).toContain('그림 2개');
  });

  it('says nothing when the file loses nothing', () => {
    expect(buildOpenNotice([], t)).toBeNull();
    expect(buildWriteReportNotice(createWriteReport(), t)).toBeNull();
  });

  it('ignores kinds it has no wording for instead of printing a key', () => {
    expect(describeDropped([{ kind: 'somethingNew', count: 1 }], t)).toBe('');
  });

  it('names the copy so the original is never the target', () => {
    setLocale('en');
    expect(copyFileName('budget.xlsx', t)).toBe('budget (HOP copy).xlsx');
    expect(copyFileName('budget', t)).toBe('budget (HOP copy).xlsx');
    expect(copyFileName('budget (HOP copy).xlsx', t)).toBe('budget (HOP copy).xlsx');
    setLocale('ko');
    expect(copyFileName('예산.XLSX', t)).toBe('예산 (HOP 사본).XLSX');
    const prompt = buildSaveCopyPrompt('a.xlsx', [{ kind: 'picture', count: 1 }], t);
    expect(prompt.copyName).toBe('a (HOP 사본).xlsx');
    expect(prompt.message).toContain(prompt.copyName);
    expect(prompt.message).toContain('그림 1개');
  });

  it('reports what the writer changed, one line per kind', () => {
    setLocale('en');
    const notice = buildWriteReportNotice({ truncatedTexts: 2, invalidFormulas: 1, valueOnlyFormulas: 0, circularReferences: 3 }, t) ?? '';
    const lines = notice.split('\n');
    expect(lines).toHaveLength(4);
    expect(lines[1]).toContain('32,767');
    expect(lines[1]).toContain('2');
    expect(lines[3]).toContain('#VALUE!');
  });
});
