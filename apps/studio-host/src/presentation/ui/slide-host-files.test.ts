/**
 * "Insert slide into document" (doc-09): the picture's alt text is the slide's own headline, never the deck file
 * name that the heading line of a newly created document uses.
 */
import { describe, expect, it, vi } from 'vitest';
import { slideOf, textBox, titleBox } from '../test-support/deck-fixtures';
import { createBlankDeck, type PresentationDeck, type Slide } from '../model/slide-model';

vi.mock('./slide-shapes-svg', () => ({
  renderSlideToPngBytes: async () => ({ bytes: new Uint8Array([1, 2, 3]), dataUrl: 'data:image/png;base64,AQID' }),
}));
vi.mock('@/upstream/ui', () => ({ showToast: vi.fn() }));

const { createSlideFiles } = await import('./slide-host-files');

async function inserted(deck: PresentationDeck, slide: Slide) {
  const onInsertSlideIntoDocument = vi.fn();
  const files = createSlideFiles({
    state: { getDeck: () => deck, getSlide: () => slide } as never,
    lang: () => 'ko',
    show: () => undefined,
    sync: () => undefined,
    options: { onInsertSlideIntoDocument },
  });
  await files.insertSlideIntoDocument();
  return onInsertSlideIntoDocument.mock.calls[0]![0] as { title: string; altText?: string };
}

describe('slide to document: alt text of the inserted picture', () => {
  const deck = { ...createBlankDeck('en', 'proposal.pptx'), activeSlideIndex: 0 };

  it('uses the slide headline, not the deck file name', async () => {
    const payload = await inserted(deck, slideOf('s1', 'Label', [titleBox('t', 'Quarterly results'), textBox('b', ['Body text'])]));
    expect(payload.altText).toBe('Quarterly results');
    expect(payload.altText).not.toContain('proposal');
    // the heading line of a document created from the slide keeps naming the deck
    expect(payload.title).toBe('proposal.pptx (1)');
  });

  it('falls back to the first text line when the slide has no title element', async () => {
    const payload = await inserted(deck, slideOf('s2', 'Slide 2', [textBox('b', ['First line', 'Second line'])]));
    expect(payload.altText).toBe('First line');
  });

  it('is empty for a slide without any text instead of a generated label or the file name', async () => {
    const payload = await inserted(deck, slideOf('s3', 'Slide 3', []));
    expect(payload.altText).toBe('');
  });
});
