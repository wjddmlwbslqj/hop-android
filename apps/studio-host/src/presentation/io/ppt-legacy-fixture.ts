import { createImageElement, createShapeElement, createTextElement, type PresentationDeck, type Slide } from '../model/slide-model';
import { getSlideTheme } from '../model/themes';

function slide(id: string, elements: Slide['elements']): Slide {
  return { id, title: id, layout: 'blank', transition: 'none', transitionMs: 0, notes: '', elements };
}

/** Test deck for the .ppt conversion: plain text, a shape with text, and a picture the writer cannot store. */
export function legacyConversionDeck(): PresentationDeck {
  const theme = getSlideTheme('clean');
  return {
    title: 'sample.pptx', aspectRatio: '16:9', slideWidthPt: 960, slideHeightPt: 540, themeId: theme.id, activeSlideIndex: 0,
    slides: [
      slide('a', [
        createTextElement({ x: 64, y: 40, w: 800, h: 60, zIndex: 1, text: '분기 보고서' }),
        createTextElement({ x: 64, y: 140, w: 800, h: 300, zIndex: 2, text: 'First point\nSecond point' }),
      ]),
      slide('b', [
        createShapeElement('ellipse', theme, { x: 100, y: 100, w: 200, h: 120, zIndex: 1, text: 'Shape text' }),
        createImageElement('data:image/png;base64,iVBORw0KGgo=', 'image/png', { x: 400, y: 100, w: 100, h: 100, zIndex: 2 }),
      ]),
    ],
  };
}
