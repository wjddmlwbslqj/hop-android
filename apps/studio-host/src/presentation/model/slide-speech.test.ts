import { describe, expect, it } from 'vitest';
import { buildSlideSpeechSegments, buildSlideSpeechUnits, formatSpeechNumber, type SlideSpeechLabels } from './slide-speech';
import { createImageElement } from './slide-model';
import { bodyBox, chartEl, para, run, sampleDeck, shapeEl, slideOf, tableEl, textBox, titleBox } from '../test-support/deck-fixtures';

const labels: SlideSpeechLabels = {
  notes: '발표자 노트', table: '표', chart: '차트', image: '그림',
  row: (n) => `${n}행`, slide: (i, total) => `슬라이드 ${i} / ${total}`,
};

describe('buildSlideSpeechUnits', () => {
  it('reads title, body by reading order, table rows, chart summary and notes last', () => {
    const slide = sampleDeck().slides[1];
    const units = buildSlideSpeechUnits(slide, { includeNotes: true, labels });
    expect(units).toEqual([
      '시장 현황',
      '시장 규모는 3.5조 원입니다.',
      '경쟁사는 5곳이며, 점유율은 상위 3사가 70%입니다.',
      'e.g. 해외 시장은 별도입니다.',
      '표',
      '1행: 분기, 매출',
      '2행: 1분기, 120',
      '3행: 2분기, 155',
      '발표자 노트',
      '핵심은 점유율 확대입니다.',
      '둘째 줄 노트.',
    ]);
  });

  it('leaves notes out when asked and omits the notes label', () => {
    const units = buildSlideSpeechUnits(sampleDeck().slides[1], { includeNotes: false, labels });
    expect(units.some((u) => u.includes('노트'))).toBe(false);
  });

  it('summarises charts per series; pie charts only read the first series', () => {
    const slide = sampleDeck().slides[2];
    const units = buildSlideSpeechUnits(slide, { includeNotes: true, labels });
    expect(units).toEqual(['성과 요약', '핵심 성과', '차트, 분기 실적', '목표: 1분기 10, 2분기 20.5', '실적: 1분기 12, 2분기 18']);
    const pie = chartEl('p');
    if (pie.kind === 'chart') pie.chartType = 'pie';
    const pieUnits = buildSlideSpeechUnits(slideOf('x', '', [pie]), { includeNotes: false, labels });
    expect(pieUnits).toEqual(['차트, 분기 실적', '목표: 1분기 10, 2분기 20.5']);
  });

  it('strips bullet glyphs, control characters and silent punctuation-only units', () => {
    const slide = slideOf('x', '', [textBox('b', [para('• 첫째 항목', { bullet: 'none' }), para('—'), para('\u0007둘째​ 항목'), para('-5도 하락')])]);
    expect(buildSlideSpeechUnits(slide, { includeNotes: false, labels })).toEqual(['첫째 항목', '둘째 항목', '-5도 하락']);
  });

  it('splits long text into sentence-sized units no longer than maxUnitChars', () => {
    const long = `${'가나다라마바사 '.repeat(60)}끝.`;
    const slide = slideOf('x', '', [bodyBox('b', [long, '짧은 문장. 또 하나.'])]);
    const units = buildSlideSpeechUnits(slide, { includeNotes: false, labels, maxUnitChars: 80 });
    expect(units.every((u) => u.length <= 80)).toBe(true);
    expect(units.slice(-2)).toEqual(['짧은 문장.', '또 하나.']);
    expect(units.join(' ').replace(/\s/g, '')).toContain('가나다라마바사'.repeat(3));
  });

  it('adds the optional slide label, image alt text, caps units, and never speaks placeholder titles', () => {
    const img = createImageElement('data:image/png;base64,AAAA', 'image/png', { id: 'i', alt: '매출 그래프 사진', zIndex: 2 });
    const slide = slideOf('x', '슬라이드 4', [img, bodyBox('b', ['내용'], 3)]);
    const units = buildSlideSpeechUnits(slide, { includeNotes: false, labels, slideNumber: { index1: 4, total: 9 } });
    expect(units).toEqual(['슬라이드 4 / 9', '그림: 매출 그래프 사진', '내용']);
    const many = slideOf('x', '', [bodyBox('b', Array.from({ length: 50 }, (_v, i) => `문장 ${i + 1}`))]);
    expect(buildSlideSpeechUnits(many, { includeNotes: false, labels, maxUnits: 7 })).toHaveLength(7);
  });

  it('uses a real (non-placeholder) Slide.title label when the slide has no title element', () => {
    const slide = slideOf('x', '개요 라벨', [bodyBox('b', ['내용'])]);
    expect(buildSlideSpeechUnits(slide, { includeNotes: false, labels })).toEqual(['개요 라벨', '내용']);
  });

  it('exposes source element ids so the UI can highlight what is read', () => {
    const slide = sampleDeck().slides[1];
    const segs = buildSlideSpeechSegments(slide, { includeNotes: true, labels });
    expect(segs[0]).toMatchObject({ part: 'title', elementId: 't2' });
    expect(segs.find((s) => s.part === 'table')?.elementId).toBe('tbl2');
    expect(segs.filter((s) => s.part === 'notes').every((s) => s.elementId === null)).toBe(true);
    expect(segs.find((s) => s.text.startsWith('시장 규모'))?.elementId).toBe('b2');
  });

  it('keeps subtitle lines of the title box and handles an empty slide', () => {
    const slide = slideOf('x', '', [textBox('t', [para([run('큰 제목', { fontSize: 40 })]), para('부제목 줄')], { name: '제목' })]);
    expect(buildSlideSpeechUnits(slide, { includeNotes: false, labels })).toEqual(['큰 제목', '부제목 줄']);
    expect(buildSlideSpeechUnits(slideOf('x', '', []), { includeNotes: true, labels })).toEqual([]);
    expect(buildSlideSpeechUnits(slideOf('x', '', [shapeEl('s', '')]), { includeNotes: true, labels })).toEqual([]);
  });

  it('formats numbers for speech', () => {
    expect(formatSpeechNumber(3)).toBe('3');
    expect(formatSpeechNumber(3.14159)).toBe('3.14');
    expect(formatSpeechNumber(-0.5)).toBe('-0.5');
    expect(formatSpeechNumber(Number.NaN)).toBe('');
    expect(formatSpeechNumber(Number.POSITIVE_INFINITY)).toBe('');
  });

  it('tables without labels or with empty rows stay silent about structure', () => {
    const slide = slideOf('x', '', [tableEl('tb', [['a', 'b'], ['', ''], ['c', 'd']]), titleBox('t', '제목', 9)]);
    expect(buildSlideSpeechUnits(slide, { includeNotes: false, labels: { notes: 'n' } })).toEqual(['제목', 'a, b', 'c, d']);
  });
});
