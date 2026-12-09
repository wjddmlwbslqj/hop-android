import { describe, expect, it } from 'vitest';
import { readZipEntries } from '../../core/docx/zip';
import {
  createChartElement,
  createImageElement,
  createShapeElement,
  createSlideFromLayout,
  createTableElement,
  createTextElement,
  type PresentationDeck,
} from '../model/slide-model';
import { getSlideTheme } from '../model/themes';
import { normalizeDeck } from '../test-support/deck-normalize';
import { readPptxBytes, readPptxWithReport } from './pptx-read';
import { writePptxBytes } from './pptx-write';

const PNG = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';
const THEME = getSlideTheme('midnight');

/** A deck that uses every feature the writer emits and the reader must read back (pptx-05, slide-01). */
function richDeck(): PresentationDeck {
  const slide = (layout: Parameters<typeof createSlideFromLayout>[0]) => createSlideFromLayout(layout, THEME, 'en');
  const first = slide('two-column');
  first.title = 'Rich <slide> & more';
  first.bg = '#112233';
  first.bgGradient = { from: '#112233', to: '#445566', angleDeg: 200 };
  first.transition = 'morph';
  first.transitionMs = 777;
  first.notes = 'Line one\nLine two';
  first.elements = [
    createShapeElement('roundRect', THEME, {
      x: 10.5, y: 20, w: 200, h: 80, zIndex: 1, rotation: 30, opacity: 0.5, animation: 'flyIn', locked: true,
      fill: '#FF0000', fillGradient: { from: '#FF0000', to: '#0000FF', angleDeg: 45 }, stroke: '#00FF00', strokeWidth: 2.5,
      shadow: true, verticalAlign: 'bottom',
      paragraphs: [{ align: 'right', bullet: 'none', lineHeight: 1.5, runs: [{ text: 'Shape text', fontSize: 14.5, fontFamily: 'Arial', bold: true, italic: true, underline: true, strikethrough: true, color: '#ABCDEF' }] }],
    }),
    createShapeElement('arrowLine', THEME, { x: 300, y: 40, w: 120, h: 1, zIndex: 2, stroke: '#123456', strokeWidth: 3 }),
    createShapeElement('rect', THEME, { x: 300, y: 80, w: 50, h: 6, zIndex: 3, fill: 'none', stroke: 'none', strokeWidth: 0 }),
    createTextElement({
      x: 40, y: 200, w: 300, h: 120, zIndex: 4, verticalAlign: 'middle', fill: '#EEEEEE', stroke: '#999999', strokeWidth: 1, animation: 'zoomIn',
      paragraphs: [
        { align: 'center', bullet: 'number', lineHeight: 1.2, level: 2, runs: [{ text: 'first\nsecond line', fontSize: 18, fontFamily: '맑은 고딕', color: '#111111' }, { text: ' tail', fontSize: 12, fontFamily: '맑은 고딕', bold: true, color: '#222222' }] },
        { align: 'left', bullet: 'bullet', runs: [{ text: '', fontSize: 18, fontFamily: '맑은 고딕', color: '#111111' }] },
      ],
    }),
    createImageElement(PNG, 'image/png', { x: 500, y: 200, w: 120, h: 80, zIndex: 5, alt: 'A "tiny" image & <alt>', stroke: '#FF00FF', strokeWidth: 4, opacity: 0.25, rotation: 10 }),
    createTableElement([['H1', 'H2', 'H3'], ['a\nb', '2', ''], ['x']], THEME, { x: 40, y: 340, w: 450, zIndex: 6, headerRow: false, stripedRows: false, borderColor: '#778899' }),
    createChartElement('column', THEME, 'en', { x: 520, y: 300, w: 400, h: 220, zIndex: 7, grouping: 'stacked', gapWidth: 80, overlap: 40 }),
  ];
  const second = slide('blank');
  second.bg = '#FFEEDD';
  const third = slide('section');
  return {
    title: 'Rich.pptx', aspectRatio: '16:9', slideWidthPt: 960, slideHeightPt: 540, themeId: 'midnight', activeSlideIndex: 0,
    slides: [first, second, third],
  };
}

describe('PPTX round trip keeps everything the writer emits', () => {
  it('reopens a deck that uses every feature exactly as it was saved', async () => {
    const deck = richDeck();
    const restored = await readPptxBytes(await writePptxBytes(deck), deck.title);
    expect(normalizeDeck(restored)).toEqual(normalizeDeck(deck));
  });

  it('keeps the slide background, theme and layout when a HOP deck is reopened (slide-01)', async () => {
    const restored = await readPptxBytes(await writePptxBytes(richDeck()), 'Rich.pptx');
    expect(restored.themeId).toBe('midnight');
    const [first, second, third] = restored.slides;
    expect(first.bgGradient).toEqual({ from: '#112233', to: '#445566', angleDeg: 200 });
    expect(first.layout).toBe('two-column');
    expect(second.bg).toBe('#FFEEDD');
    expect(second.bgGradient).toBeUndefined();
    expect(third.layout).toBe('section');
    // no own background: the slide follows the theme, as it did before it was saved
    expect(third.bg).toBeUndefined();
  });

  it('writes the gradient angle in DrawingML terms (CSS 90deg = to the right = a:lin ang 0)', async () => {
    const deck = richDeck();
    deck.slides[0].bgGradient = { from: '#000000', to: '#FFFFFF', angleDeg: 90 };
    const entries = await readZipEntries(await writePptxBytes(deck));
    const xml = new TextDecoder().decode(entries.get('ppt/slides/slide1.xml'));
    expect(xml).toMatch(/<p:bg><p:bgPr><a:gradFill[^>]*>.*<a:lin ang="0" scaled="0"\/>/);
    // the shape gradient is CSS 45deg (to the top right) = DrawingML 315deg
    expect(xml).toContain('<a:lin ang="18900000" scaled="0"/>');
  });

  it('reports nothing for a deck HOP wrote itself', async () => {
    const deck = richDeck();
    const chart = deck.slides[0].elements.find((el) => el.kind === 'chart');
    if (chart?.kind === 'chart') delete chart.grouping;
    const { report } = await readPptxWithReport(await writePptxBytes(deck), 'Rich.pptx');
    expect(report).toEqual({ approximatedCharts: 0, approximatedShapes: 0, skippedObjects: 0, unrenderableImages: 0, mergedTables: 0 });
  });

  it('mentions a stacked chart once: its data and stacking are kept, the slide renderer draws it side by side', async () => {
    const { report } = await readPptxWithReport(await writePptxBytes(richDeck()), 'Rich.pptx');
    expect(report).toEqual({ approximatedCharts: 1, approximatedShapes: 0, skippedObjects: 0, unrenderableImages: 0, mergedTables: 0 });
  });
});
