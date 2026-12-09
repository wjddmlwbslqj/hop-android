import { describe, expect, it } from 'vitest';
import { createSampleDeck } from '../model/sample-decks';
import { createTextElement } from '../model/slide-model';
import { collectPrintFonts, slidePrintCss } from './slide-print-dom';

describe('slidePrintCss', () => {
  const css = slidePrintCss({ pageWidthMm: 297, pageHeightMm: 210 });
  it('prints backgrounds exactly and never splits a page box', () => {
    expect(css).toContain('print-color-adjust: exact');
    expect(css).toContain('-webkit-print-color-adjust: exact');
    expect(css).toContain('break-inside: avoid');
    expect(css).toContain('page-break-inside: avoid');
    expect(css).toContain('break-after: page');
    expect(css).toMatch(/\.hop-sp-page:last-child\s*\{[^}]*break-after: auto/);
  });
  it('the page box is the paper width and a hair under its height (no trailing blank page)', () => {
    expect(css).toContain('width: 297mm');
    expect(css).toContain('height: 209.4mm');
  });
  it('is scoped to the print container', () => {
    for (const line of css.split('\n').filter((l) => l.includes('{'))) expect(line.trim().startsWith('#hop-print-root')).toBe(true);
  });
});

describe('collectPrintFonts', () => {
  it('collects the families and the text of the printed slides only', () => {
    const deck = createSampleDeck('pitch', 'ko');
    deck.slides[0].elements.push(createTextElement({
      id: 'extra-1',
      paragraphs: [{ align: 'left', bullet: 'none', runs: [{ text: '특수글꼴 ABC', fontFamily: 'D2Coding', fontSize: 20 }] }],
    }));
    deck.slides[1].notes = '두번째 노트';
    const first = collectPrintFonts(deck, [0]);
    expect(first.families.has('D2Coding')).toBe(true);
    expect(first.families.has('맑은 고딕')).toBe(true);
    expect(first.text).toContain('특수글꼴 ABC');
    expect(first.text).not.toContain('두번째 노트');
    const second = collectPrintFonts(deck, [1]);
    expect(second.families.has('D2Coding')).toBe(false);
    expect(second.text).toContain('두번째 노트');
    expect(collectPrintFonts(deck, [99]).text).toBe('');
  });
});
