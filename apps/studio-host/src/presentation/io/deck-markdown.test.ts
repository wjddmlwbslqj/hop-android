import { describe, expect, it } from 'vitest';
import { deckToMarkdown, type DeckMarkdownOptions } from './deck-markdown';
import {
  escapeMarkdownAlt, escapeMarkdownBlockStart, escapeMarkdownCell, escapeMarkdownHeading, escapeMarkdownInline,
  escapeMarkdownParagraph, safeMarkdownImageUrl,
} from './markdown-escape';
import { bodyBox, chartEl, deckOf, para, sampleDeck, slideOf, tableEl, textBox, titleBox } from '../test-support/deck-fixtures';
import { createImageElement } from '../model/slide-model';

const base: DeckMarkdownOptions = { includeNotes: true, labels: { notes: '노트', slide: (n) => `슬라이드 ${n}` } };

describe('markdown escaping', () => {
  it('escapes inline syntax but keeps normal Korean text readable', () => {
    expect(escapeMarkdownInline('*굵게* _기울임_ `코드` [링크](x) <b>html</b> a\\b')).toBe('\\*굵게\\* \\_기울임\\_ \\`코드\\` \\[링크\\](x) \\<b>html\\</b> a\\\\b');
    expect(escapeMarkdownInline('snake_case_name 2_000')).toBe('snake_case_name 2_000');
    expect(escapeMarkdownInline('3~5개')).toBe('3~5개');
    expect(escapeMarkdownInline('~~지움~~')).toBe('\\~\\~지움\\~\\~');
    expect(escapeMarkdownInline('R&D &amp; &copy; AT&T')).toBe('R&D \\&amp; \\&copy; AT&T');
    expect(escapeMarkdownInline('\u0000제어​문자')).toBe('제어문자');
  });

  it('neutralises block-level syntax at the start of a line', () => {
    for (const [src, out] of [
      ['# 제목', '\\# 제목'],
      ['> 인용', '\\> 인용'],
      ['- 항목', '\\- 항목'],
      ['+ 항목', '\\+ 항목'],
      ['1. 항목', '1\\. 항목'],
      ['2) 항목', '2\\) 항목'],
      ['---', '\\---'],
      ['===', '\\==='],
      ['#태그', '#태그'],
      ['3.5%', '3.5%'],
    ] as const) expect(escapeMarkdownBlockStart(src), src).toBe(out);
    expect(escapeMarkdownParagraph('# a\n\n> b\n- c')).toBe('\\# a  \n\\> b  \n\\- c');
  });

  it('escapes pipes and line breaks in table cells, trailing # in headings, and alt text', () => {
    expect(escapeMarkdownCell('a|b\nc')).toBe('a\\|b<br>c');
    expect(escapeMarkdownHeading('Step #')).toBe('Step \\#');
    expect(escapeMarkdownHeading('C#')).toBe('C#');
    expect(escapeMarkdownAlt('그림 [1]!')).toBe('그림 \\[1\\]\\!');
  });

  it('accepts only safe image URLs', () => {
    expect(safeMarkdownImageUrl('data:image/png;base64,AAAA')).toBe('data:image/png;base64,AAAA');
    expect(safeMarkdownImageUrl('images/slide 1 (a).png')).toBe('images/slide%201%20%28a%29.png');
    expect(safeMarkdownImageUrl('https://example.com/a.png')).toBe('https://example.com/a.png');
    for (const bad of ['javascript:alert(1)', 'data:text/html;base64,AAAA', 'data:image/svg+xml;base64,AAAA', 'vbscript:x', '//evil.com/x.png', '', 'a\nb', 'file:///etc/passwd']) {
      expect(safeMarkdownImageUrl(bad), bad).toBeNull();
    }
  });
});

describe('deckToMarkdown', () => {
  it('renders title, numbered headings, paragraphs, tables, charts, notes and separators', () => {
    const md = deckToMarkdown(sampleDeck(), base);
    expect(md).toBe([
      '# 테스트',
      '',
      '## 1. 2026 사업 계획',
      '',
      '발표자 홍길동 · 2026.01',
      '',
      '> **노트**',
      '>',
      '> 인사말을 합니다. 올해 목표를 소개합니다.',
      '',
      '---',
      '',
      '## 2. 시장 현황',
      '',
      '- 시장 규모는 3.5조 원입니다.',
      '- 경쟁사는 5곳이며, 점유율은 상위 3사가 70%입니다.',
      '- e.g. 해외 시장은 별도입니다.',
      '',
      '| 분기 | 매출 |',
      '| :---: | :---: |',
      '| 1분기 | 120 |',
      '| 2분기 | 155 |',
      '',
      '> **노트**',
      '>',
      '> 핵심은 점유율 확대입니다.',
      '> 둘째 줄 노트.',
      '',
      '---',
      '',
      '## 3. 성과 요약',
      '',
      '핵심 성과',
      '',
      '**분기 실적**',
      '',
      '|   | 목표 | 실적 |',
      '| :--- | ---: | ---: |',
      '| 1분기 | 10 | 12 |',
      '| 2분기 | 20.5 | 18 |',
      '',
    ].join('\n'));
  });

  it('can omit notes, numbers, separators and the deck title; headingLevel 1 drops the deck title', () => {
    const md = deckToMarkdown(sampleDeck(), { ...base, includeNotes: false, slideNumbers: false, separators: false, includeDeckTitle: false });
    expect(md.startsWith('## 2026 사업 계획')).toBe(true);
    expect(md).not.toContain('노트');
    expect(md).not.toContain('---\n');
    const h1 = deckToMarkdown(sampleDeck(), { ...base, headingLevel: 1 });
    expect(h1.startsWith('# 1. 2026 사업 계획')).toBe(true);
    expect(h1.split('\n').filter((l) => l.startsWith('# '))).toHaveLength(3);
  });

  it('numbers and nests lists using paragraph levels, never producing indented code blocks', () => {
    const slide = slideOf('s', 'x', [
      titleBox('t', '목록'),
      textBox('b', [
        para('하나', { bullet: 'number' }), para('둘', { bullet: 'number' }), para('둘-가', { bullet: 'bullet', level: 1 }),
        para('둘-나', { bullet: 'number', level: 1 }), para('셋', { bullet: 'number' }), para('깊이', { bullet: 'bullet', level: 5 }),
      ], { zIndex: 2 }),
    ]);
    const md = deckToMarkdown(deckOf([slide]), { ...base, includeDeckTitle: false });
    expect(md).toContain('1. 하나\n2. 둘\n    - 둘-가\n    1. 둘-나\n3. 셋\n    - 깊이');
  });

  it('thumbnails go right after the heading, only when the URL is safe', () => {
    const deck = sampleDeck();
    const md = deckToMarkdown(deck, { ...base, thumbnails: { s1: 'data:image/png;base64,iVBOR', s2: 'javascript:alert(1)', s3: 'images/slide-003.png' } });
    expect(md).toContain('## 1. 2026 사업 계획\n\n![2026 사업 계획](data:image/png;base64,iVBOR)\n\n발표자');
    expect(md).not.toContain('javascript');
    expect(md).toContain('## 3. 성과 요약\n\n![성과 요약](images/slide-003.png)');
  });

  it('escapes hostile slide text everywhere and keeps one table row per row', () => {
    const slide = slideOf('s', '<script>alert(1)</script> | # *', [
      textBox('t', ['# 큰 제목\n> 인용 | 파이프'], { name: 'Title 1', zIndex: 1 }),
      bodyBox('b', ['**bold** [x](javascript:alert(1)) ![img](http://e/x.png)', '- 가짜 항목', '`코드` <img src=x onerror=alert(1)>'], 2),
      tableEl('tb', [['a|b', 'c\nd'], ['<b>', '`']], 3),
    ], '노트 *강조*\n# 노트 제목\n---');
    const md = deckToMarkdown(deckOf([slide]), base);
    expect(md).not.toMatch(/(^|\n)#{1,6} # 큰/);
    expect(md).toContain('## 1. # 큰 제목'); // not at the start of the heading content, so literal text
    expect(md).toContain('\\> 인용 | 파이프');
    expect(md).toContain('\\*\\*bold\\*\\* \\[x\\](javascript:alert(1)) !\\[img\\](http://e/x.png)');
    expect(md).toContain('- \\- 가짜 항목');
    expect(md).toContain('\\<img src=x onerror=alert(1)>');
    expect(md).toContain('| a\\|b | c<br>d |');
    expect(md).toContain('| \\<b> | \\` |');
    expect(md).toContain('> 노트 \\*강조\\*\n> \\# 노트 제목\n> \\---');
    expect(md.match(/^\| /gm)).toHaveLength(3);
  });

  it('handles empty decks, untitled slides, images and charts without series', () => {
    expect(deckToMarkdown(deckOf([]), base)).toBe('# 테스트\n');
    const untitled = slideOf('u', '', [createImageElement('data:image/png;base64,AAAA', 'image/png', { id: 'im', alt: '사진 [a]' })]);
    const md = deckToMarkdown(deckOf([untitled]), { ...base, imagePath: (_s, e) => `media/${e}.png` });
    expect(md).toContain('## 1. 슬라이드 1');
    expect(md).toContain('![사진 \\[a\\]](media/im.png)');
    const noSeries = chartEl('c');
    if (noSeries.kind === 'chart') noSeries.series = [];
    expect(deckToMarkdown(deckOf([slideOf('c', 'c', [noSeries])]), base)).toContain('**분기 실적**');
    const noLabelFallback = deckToMarkdown(deckOf([slideOf('u', '', [])]), { includeNotes: false, labels: { notes: 'n' }, includeDeckTitle: false });
    expect(noLabelFallback.trim()).toBe('## 1.');
  });

  it('every output ends with a single newline and has no trailing spaces on blank lines', () => {
    const md = deckToMarkdown(sampleDeck(), base);
    expect(md.endsWith('\n')).toBe(true);
    expect(md.endsWith('\n\n')).toBe(false);
    expect(md.split('\n').some((l) => /^\s+$/.test(l))).toBe(false);
  });
});
