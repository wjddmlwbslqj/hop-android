import { afterEach, describe, expect, it } from 'vitest';
import { setLocale } from '@/upstream/i18n';
import { slideChartToPartModel } from '../presentation/io/pptx-chart-xml';
import {
  createChartElement,
  createShapeElement,
  createSlideFromLayout,
  createTableElement,
  createTextElement,
  type TextElement,
} from '../presentation/model/slide-model';
import { getSlideTheme } from '../presentation/model/themes';
import { readTextFile } from '../test-support/read-text-file';
import hopEn from './locales/en';
import hopKo from './locales/ko';

/**
 * UI text that used to be written in one language no matter what the UI language was ("열", "항목", "새 텍스트
 * 상자", "계열 1", "상단 강조선", "Wipe"). It now comes from `hop.brandingLeaks.*`.
 */
const theme = getSlideTheme('clean');
const text = (el: { kind: string; paragraphs?: TextElement['paragraphs'] }) => el.paragraphs?.[0]?.runs[0]?.text;

describe('hop.brandingLeaks catalog', () => {
  it('has the same keys and placeholders in both languages and no empty text', () => {
    const keys = (catalog: Record<string, string>) => Object.keys(catalog).filter((key) => key.startsWith('hop.brandingLeaks.')).sort();
    expect(keys(hopKo).length).toBeGreaterThan(20);
    expect(keys(hopEn)).toEqual(keys(hopKo));
    for (const key of keys(hopKo)) {
      expect(hopKo[key as keyof typeof hopKo].trim(), key).not.toBe('');
      expect(hopEn[key as keyof typeof hopEn].trim(), key).not.toBe('');
      expect(hopEn[key as keyof typeof hopEn].match(/\{\w+\}/g) ?? [], key).toEqual(hopKo[key as keyof typeof hopKo].match(/\{\w+\}/g) ?? []);
    }
  });
});

describe('defaults follow the UI language', () => {
  afterEach(() => setLocale('ko'));

  it('English UI: default element names, table content and placeholder text are English', () => {
    setLocale('en');
    expect(createTextElement({}).name).toBe('Text box');
    expect(text(createTextElement({}))).toBe('Type your text');
    expect(createShapeElement('rect', theme).name).toBe('Shape (rect)');
    const table = createTableElement([], theme);
    expect(table.name).toBe('Table');
    expect(table.rows.map((row) => row.cells.map((cell) => cell.text))).toEqual([
      ['Item', 'Value', 'Note'],
      ['Q1', '120', 'Done'],
      ['Q2', '155', 'In progress'],
    ]);
    const accent = createSlideFromLayout('title', theme, 'en').elements.find((el) => el.kind === 'shape');
    expect(accent?.name).toBe('Top accent bar');
  });

  it('Korean UI keeps the Korean wording', () => {
    setLocale('ko');
    expect(createTextElement({}).name).toBe('텍스트 상자');
    expect(createTableElement([], theme).rows[0]?.cells.map((cell) => cell.text)).toEqual(['항목', '수치', '비고']);
    expect(createSlideFromLayout('title', theme, 'ko').elements.find((el) => el.kind === 'shape')?.name).toBe('상단 강조선');
  });

  it('an unnamed chart series and an empty category list get a numbered name in the UI language', () => {
    const empty = createChartElement('column', theme, 'en', { categories: [], series: [] });
    setLocale('en');
    expect(slideChartToPartModel(empty).series[0]?.name).toBe('Series 1');
    expect(slideChartToPartModel(empty).categories?.labels).toEqual(['Item 1']);
    setLocale('ko');
    expect(slideChartToPartModel(empty).series[0]?.name).toBe('계열 1');
    expect(slideChartToPartModel(empty).categories?.labels).toEqual(['항목 1']);
  });
});

describe('no fixed-language UI literals are left in the edited sources', () => {
  const pinned: Array<[string, string[]]> = [
    ['../presentation/ui/slide-host-format.ts', [`'열'`]],
    ['../presentation/ui/slide-host-edit.ts', ['새 텍스트 상자', 'New text box']],
    ['../presentation/ui/slide-ribbon.ts', [`'Wipe'`, `'Morph'`]],
    ['../presentation/ui/slide-inspector.ts', ['(${item.kind})']],
    ['../presentation/model/slide-model.ts', [`'상단 강조선'`, `'텍스트 상자'`, `'이미지'`, `'표'`, `'항목'`]],
    ['../presentation/io/pptx-chart-xml.ts', ['계열', '항목']],
    ['../presentation/io/pptx-read.ts', [`'텍스트'`, '슬라이드 ${']],
    ['../presentation/io/ppt-legacy-read.ts', [`'제목'`, `'본문'`, '슬라이드 ${']],
    ['../core/document-tabs.ts', [`'새 탭'`, `'열기'`, `'파일 열기'`, '닫기`']],
  ];

  it.each(pinned)('%s', (file, literals) => {
    const source = readTextFile(new URL(file, import.meta.url));
    for (const literal of literals) expect(source.includes(literal), `${file} still contains ${literal}`).toBe(false);
  });
});
