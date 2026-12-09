import { describe, expect, it } from 'vitest';
import studioHtml from '../../index.html?raw';
import { DESIGN_THEMES } from '../host/deckcraft/deckcraft-themes';
import { SLIDE_THEMES } from '../presentation/model/themes';
import { listFilesRecursive, readTextFile } from '../test-support/read-text-file';
import hopEn from './locales/en';
import hopKo from './locales/ko';

/**
 * Brand guard. HOP shows its own product names only:
 *  - the old internal feature names (Word/Deck/Grid/ShowCraft) never reach the UI, a theme id or a string literal;
 *  - other vendors' product names (Microsoft Office apps) do not appear in UI text. File formats stay (DOCX, PPTX,
 *    XLSX). The workspace names 한글 / 워드 / 시트 / 슬라이드 and the Tell Me command search are HOP's own.
 */
const CRAFT_NAMES = /(?:word|deck|grid|show)[\s_-]?craft|워드\s*크래프트|데크\s*크래프트|그리드\s*크래프트|쇼\s*크래프트|크래프트/i;
const VENDOR_NAMES = /\bMicrosoft\b|\bPowerPoint\b|\bExcel\b|\bWord\s*\(DOCX\)|\bWord\s+(?:document|DOCX)|파워\s*포인트|엑셀|오피스|Word\s*(?:문서|리본|단계)|\bWord\s+Steps?\b|\bOffice\b/;

const srcDir = new URL('../', import.meta.url);

function uiTexts(): string[] {
  return [
    ...Object.values(hopKo),
    ...Object.values(hopEn),
    studioHtml.replace(/<!--[\s\S]*?-->/g, ''),
    ...SLIDE_THEMES.flatMap((theme) => [theme.id, theme.nameKo, theme.nameEn]),
    ...DESIGN_THEMES.flatMap((theme) => [theme.id, theme.nameKo, theme.nameEn]),
  ];
}

/** String literals of a source line (comment lines and module paths are skipped). */
function literalsOf(line: string): string[] {
  const trimmed = line.trim();
  if (/^(?:\/\/|\*|\/\*|import\s|@import|\}?\s*from\s)/.test(trimmed)) return [];
  return [...line.matchAll(/(['"`])(?:\\.|(?!\1).)*\1/g)].map((match) => match[0]);
}

describe('product branding', () => {
  it('has no old feature names in catalogs, the studio HTML or theme labels and ids', () => {
    expect(uiTexts().filter((text) => CRAFT_NAMES.test(text))).toEqual([]);
  });

  it('has no other vendor product names in catalogs, the studio HTML or theme labels', () => {
    expect(uiTexts().filter((text) => VENDOR_NAMES.test(text))).toEqual([]);
  });

  it('the patterns catch the strings they were written for', () => {
    for (const bad of ['DeckCraft Classic', '데크크래프트 클래식', 'wordcraft', 'Show Craft', 'GRID_CRAFT']) expect(CRAFT_NAMES.test(bad), bad).toBe(true);
    const vendor = ['새 Word(DOCX) 문서', 'Word 리본 UI로 문서 만들기', 'Word DOCX', 'Word documents (DOCX)', 'Increase Font Size (Word Steps)', 'PowerPoint', '파워포인트에서 열기', '엑셀', '오피스 자동화', 'Microsoft Excel'];
    for (const bad of vendor) expect(VENDOR_NAMES.test(bad), bad).toBe(true);
    for (const fine of ['DOCX 문서', 'Search commands (e.g. table, word count)', '단어 수', 'Open the PPTX in other apps', '워드']) expect(VENDOR_NAMES.test(fine) || CRAFT_NAMES.test(fine), fine).toBe(false);
  });

  it('keeps the product names of the workspaces and the classic theme names', () => {
    expect(SLIDE_THEMES[0]?.nameEn).toBe('HOP Classic');
    expect(DESIGN_THEMES[0]?.nameEn).toBe('HOP Classic');
    expect(DESIGN_THEMES[0]?.id).toBe('hop-classic');
    expect(hopKo['hop.menu.newDocx']).toBe('새 DOCX 문서');
    expect(hopEn['hop.menu.newDocx']).toBe('New DOCX Document');
    // the native save dialog shows the filter name: only the format
    expect(hopEn['hop.save.filterDocx']).toBe('DOCX documents');
    expect(hopKo['hop.save.filterDocx']).toBe('DOCX 문서');
  });

  it('has no old feature names in string literals of the sources', () => {
    const hits: string[] = [];
    for (const url of listFilesRecursive(srcDir, ['.ts'])) {
      if (url.pathname.endsWith('.test.ts')) continue;
      readTextFile(url)
        .split('\n')
        .forEach((line, index) => {
          for (const literal of literalsOf(line)) {
            if (CRAFT_NAMES.test(literal)) hits.push(`${url.pathname.split('/src/')[1]}:${index + 1} ${literal}`);
          }
        });
    }
    expect(hits).toEqual([]);
  });
});
