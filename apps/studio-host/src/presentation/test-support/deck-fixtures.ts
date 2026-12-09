/** TEST ONLY: small deterministic deck builders for the pure presentation modules. */
import {
  createBlankDeck,
  createChartElement,
  createShapeElement,
  createTableElement,
  createTextElement,
  type PresentationDeck,
  type Slide,
  type SlideElement,
  type TextParagraph,
  type TextRun,
} from '../model/slide-model';
import { getSlideTheme } from '../model/themes';

export const THEME = getSlideTheme('clean');

export function run(text: string, extra: Partial<TextRun> = {}): TextRun {
  return { text, fontSize: 18, fontFamily: '맑은 고딕', color: '#334155', ...extra };
}

export function para(text: string | TextRun[], extra: Partial<TextParagraph> = {}): TextParagraph {
  return { align: 'left', bullet: 'none', lineHeight: 1.25, runs: typeof text === 'string' ? [run(text)] : text, ...extra };
}

export function textBox(id: string, paragraphs: Array<string | TextParagraph>, extra: Record<string, unknown> = {}): SlideElement {
  return createTextElement({ id, zIndex: 1, ...extra, paragraphs: paragraphs.map((p) => (typeof p === 'string' ? para(p) : p)) });
}

export function titleBox(id: string, text: string, z = 1): SlideElement {
  return createTextElement({
    id, name: '제목', x: 60, y: 30, w: 800, h: 60, zIndex: z,
    paragraphs: [para([run(text, { fontSize: 32, bold: true, color: '#0F172A' })])],
  });
}

export function bodyBox(id: string, lines: string[], z = 3, bullet: 'bullet' | 'number' | 'none' = 'bullet'): SlideElement {
  return createTextElement({
    id, name: '본문', x: 60, y: 120, w: 800, h: 360, zIndex: z,
    paragraphs: lines.map((l) => para(l, { bullet })),
  });
}

export function tableEl(id: string, rows: string[][], z = 4): SlideElement {
  return { ...createTableElement(rows, THEME, { id }), zIndex: z };
}

export function chartEl(id: string, z = 5): SlideElement {
  return createChartElement('column', THEME, 'ko', {
    id, zIndex: z, title: '분기 실적', categories: ['1분기', '2분기'],
    series: [{ name: '목표', color: '#D97706', values: [10, 20.5] }, { name: '실적', color: '#2563EB', values: [12, 18] }],
  });
}

export function shapeEl(id: string, text: string, z = 2): SlideElement {
  return createShapeElement('rightArrow', THEME, { id, zIndex: z, text });
}

export function slideOf(id: string, title: string, elements: SlideElement[], notes = ''): Slide {
  return { id, title, layout: 'title-content', transition: 'fade', transitionMs: 350, notes, elements };
}

export function deckOf(slides: Slide[], title = '테스트.pptx'): PresentationDeck {
  return { ...createBlankDeck('ko', title), slides, activeSlideIndex: 0 };
}

/** A realistic three-slide Korean deck used by several suites. */
export function sampleDeck(): PresentationDeck {
  return deckOf([
    slideOf('s1', '표지', [
      titleBox('t1', '2026 사업 계획', 1),
      textBox('sub1', ['발표자 홍길동 · 2026.01'], { name: '부제목', zIndex: 2 }),
    ], '인사말을 합니다. 올해 목표를 소개합니다.'),
    slideOf('s2', '시장 현황', [
      titleBox('t2', '시장 현황', 1),
      bodyBox('b2', ['시장 규모는 3.5조 원입니다.', '경쟁사는 5곳이며, 점유율은 상위 3사가 70%입니다.', 'e.g. 해외 시장은 별도입니다.'], 3),
      tableEl('tbl2', [['분기', '매출'], ['1분기', '120'], ['2분기', '155']], 4),
    ], '핵심은 점유율 확대입니다.\n둘째 줄 노트.'),
    slideOf('s3', '성과', [
      titleBox('t3', '성과 요약', 1),
      shapeEl('shp3', '핵심 성과', 2),
      chartEl('cht3', 3),
    ]),
  ]);
}
