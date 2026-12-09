import { describe, expect, it } from 'vitest';
import { en, ko } from '../../hop-i18n/locales/features/sheet-limits';
import { gridOverflow, overflowSignature } from '../engine/grid-overflow';
import { GRID_MAX_COLS, GRID_MAX_ROWS } from '../engine/size-caps';
import { gridOverflowMessage, limitsNoticeFor, type NoticeTranslate } from './sheet-limits-notice';

const translator = (catalog: Record<string, string>): NoticeTranslate => (key, params = {}) =>
  (catalog[key] ?? key).replace(/\{(\w+)\}/g, (_, name: string) => String(params[name] ?? `{${name}}`));

const used = (endRow: number, endCol: number) => ({ startRow: 0, startCol: 0, endRow, endCol });

describe('gridOverflow (sh-06)', () => {
  it('is null for an empty sheet and for content inside the grid', () => {
    expect(gridOverflow(null)).toBeNull();
    expect(gridOverflow(used(GRID_MAX_ROWS - 1, GRID_MAX_COLS - 1))).toBeNull();
  });

  it('counts the rows and columns past the grid caps', () => {
    expect(gridOverflow(used(GRID_MAX_ROWS + 499, 10))).toEqual({ rows: 500, cols: 0, usedRows: GRID_MAX_ROWS + 500, usedCols: 11 });
    expect(gridOverflow(used(5, GRID_MAX_COLS + 2))).toMatchObject({ rows: 0, cols: 3 });
    expect(gridOverflow(used(GRID_MAX_ROWS, GRID_MAX_COLS))).toMatchObject({ rows: 1, cols: 1 });
  });

  it('is honest about the former 500 x 52 limit: a 5,000-row sheet now fits the grid', () => {
    expect(gridOverflow(used(4999, 51))).toBeNull();
    expect(gridOverflow(used(4999, 51), { rows: 500, cols: 52 })).toMatchObject({ rows: 4500, cols: 0 });
  });

  it('only changes its signature when the hidden amount changes', () => {
    const a = gridOverflow(used(GRID_MAX_ROWS + 10, 3));
    expect(overflowSignature(a)).toBe(overflowSignature(gridOverflow(used(GRID_MAX_ROWS + 10, 3))));
    expect(overflowSignature(a)).not.toBe(overflowSignature(gridOverflow(used(GRID_MAX_ROWS + 11, 3))));
    expect(overflowSignature(null)).toBe('');
  });
});

describe('grid overflow notice', () => {
  it('has the same placeholders in ko and en', () => {
    for (const key of Object.keys(ko) as Array<keyof typeof ko>) {
      const names = (text: string) => [...text.matchAll(/\{(\w+)\}/g)].map((m) => m[1]).sort();
      expect(names(ko[key]), key).toEqual(names(en[key]));
    }
  });

  it('names the numbers in both languages and never leaves a placeholder behind', () => {
    for (const [catalog, locale] of [[ko, 'ko'], [en, 'en']] as const) {
      const translate = translator(catalog);
      const rows = limitsNoticeFor(used(GRID_MAX_ROWS + 99, 3), translate, locale).text;
      const cols = limitsNoticeFor(used(3, GRID_MAX_COLS + 4), translate, locale).text;
      const both = limitsNoticeFor(used(GRID_MAX_ROWS + 99, GRID_MAX_COLS + 4), translate, locale).text;
      for (const text of [rows, cols, both]) expect(text).not.toMatch(/[{}]/);
      expect(rows).toContain('100');
      expect(cols).toContain('5');
      expect(both).toContain('100');
      expect(both).toContain(GRID_MAX_COLS.toLocaleString(locale));
    }
  });

  it('is empty when nothing is hidden', () => {
    expect(limitsNoticeFor(used(10, 10), translator(en))).toEqual({ text: '', signature: '' });
    expect(gridOverflowMessage({ rows: 1, cols: 0, usedRows: GRID_MAX_ROWS + 1, usedCols: 1 }, translator(en))).toContain(GRID_MAX_ROWS.toLocaleString('en'));
  });
});
