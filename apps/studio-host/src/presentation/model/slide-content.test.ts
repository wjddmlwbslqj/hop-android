import { describe, expect, it } from 'vitest';
import { createSlideFromLayout, createTextElement, type Slide, type TextParagraph } from './slide-model';
import { slideToContent } from './slide-content';
import { THEME, para } from '../test-support/deck-fixtures';

function slideWithTitleLines(paragraphs: TextParagraph[]): Slide {
  const slide = createSlideFromLayout('blank', THEME, 'en');
  slide.elements = [
    createTextElement({ id: 'title', name: 'Title', x: 60, y: 30, w: 800, h: 200, zIndex: 1, paragraphs }),
  ];
  return slide;
}

describe('slideToContent: lines below the title keep what they are (pptx-09)', () => {
  it('keeps bulleted and numbered paragraphs of the title element as list items with their level', () => {
    const slide = slideWithTitleLines([
      para('Agenda', { runs: [{ text: 'Agenda', fontSize: 32, bold: true }] }),
      para('First point', { bullet: 'bullet' }),
      para('Nested point', { bullet: 'bullet', level: 1 }),
      para('Step one', { bullet: 'number' }),
      para('A closing remark'),
    ]);
    const content = slideToContent(slide);
    expect(content.headline).toBe('Agenda');
    expect(content.blocks).toEqual([
      { kind: 'listItem', text: 'First point', level: 0, ordered: false, elementId: 'title' },
      { kind: 'listItem', text: 'Nested point', level: 1, ordered: false, elementId: 'title' },
      { kind: 'listItem', text: 'Step one', level: 0, ordered: true, elementId: 'title' },
      { kind: 'paragraph', text: 'A closing remark', elementId: 'title' },
    ]);
  });

  it('still turns the extra lines of a plain multi-line title into one paragraph block per line', () => {
    const slide = slideWithTitleLines([
      { align: 'left', bullet: 'none', runs: [{ text: 'Title\nSubtitle one\n\nSubtitle two' }] },
    ]);
    expect(slideToContent(slide).blocks.map((block) => (block.kind === 'paragraph' ? block.text : block.kind))).toEqual([
      'Subtitle one',
      'Subtitle two',
    ]);
  });

  it('drops only the headline line, never a bulleted line that follows a bulleted headline', () => {
    const slide = slideWithTitleLines([para('Headline', { bullet: 'bullet' }), para('Second', { bullet: 'bullet' })]);
    const { blocks } = slideToContent(slide);
    expect(blocks).toHaveLength(1);
    expect(blocks[0]).toMatchObject({ kind: 'listItem', text: 'Second' });
  });
});
