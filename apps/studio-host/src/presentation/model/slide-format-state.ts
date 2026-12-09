/**
 * What the format surfaces that are NOT the ribbon (mobile action bar, Tell Me) need to know about the current
 * selection: which toggles are on, which actions apply (pure; the host feeds it the live deck).
 */
import { canDeleteSlide } from './slide-edit-ops';
import type { PresentationDeck } from './slide-model';
import { isTextStyled, readTextStyle, type TextStyleState } from './slide-text-style';

export interface SlideFormatState {
  hasSelection: boolean;
  /** kind of the selected element, null without a selection */
  kind: 'text' | 'shape' | 'image' | 'table' | 'chart' | null;
  /** text / shape only */
  text: TextStyleState | null;
  /** the first paragraph of a text box is a bullet / numbered list item (shapes have no list formatting) */
  bullet: boolean;
  numbered: boolean;
  /** bullets apply to text boxes only */
  canBullet: boolean;
  canUndo: boolean;
  canRedo: boolean;
  canDeleteSlide: boolean;
  slideIndex: number;
  slideCount: number;
  painterArmed: boolean;
}

export interface FormatStateFlags {
  canUndo: boolean;
  canRedo: boolean;
  painterArmed: boolean;
}

export function describeFormatState(deck: PresentationDeck, selectedId: string | null, flags: FormatStateFlags): SlideFormatState {
  const slideCount = deck.slides.length;
  const slideIndex = Math.min(Math.max(deck.activeSlideIndex, 0), Math.max(slideCount - 1, 0));
  const slide = deck.slides[slideIndex];
  const el = slide && selectedId ? slide.elements.find((item) => item.id === selectedId) ?? null : null;
  const textBox = el && el.kind === 'text' ? el : null;
  const firstBullet = textBox?.paragraphs[0]?.bullet;
  return {
    hasSelection: Boolean(el),
    kind: el ? el.kind : null,
    text: isTextStyled(el) ? readTextStyle(el) : null,
    bullet: firstBullet === 'bullet',
    numbered: firstBullet === 'number',
    canBullet: Boolean(textBox),
    canUndo: flags.canUndo,
    canRedo: flags.canRedo,
    canDeleteSlide: slideCount > 0 && canDeleteSlide(deck, slideIndex),
    slideIndex,
    slideCount,
    painterArmed: flags.painterArmed,
  };
}
