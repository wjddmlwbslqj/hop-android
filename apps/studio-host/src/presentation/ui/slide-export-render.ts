/**
 * Renders every slide of a deck snapshot to PNG for the exports (all-slides ZIP, Markdown with images, handout).
 *
 * Sequential on purpose: one canvas at a time keeps memory flat on a phone, gives the dialog a progress value and a
 * place to cancel between slides. A slide that fails is skipped (the caller decides whether that is fatal); the byte
 * budget stops the loop before a huge deck can take the WebView down.
 */
import type { PresentationDeck, Slide } from '../model/slide-model';
import { renderSlideToPngBytes, type SlidePngResult } from './slide-shapes-svg';

export interface RenderedSlide {
  index1: number;
  slideId: string;
  bytes: Uint8Array;
  widthPx: number;
  heightPx: number;
}

export interface RenderSlidesOptions {
  /** a snapshot: the live deck can change while the (async) rendering runs */
  deck: PresentationDeck;
  scale: number;
  /** total PNG bytes allowed; the loop stops with `overBudget` once the next image would not fit */
  maxBytes: number;
  isCancelled(): boolean;
  onProgress(done: number, total: number): void;
  /** test seam */
  render?: (deck: PresentationDeck, slide: Slide, scale: number) => Promise<Pick<SlidePngResult, 'bytes' | 'pixelWidth' | 'pixelHeight'>>;
  /** test seam: let the UI breathe between slides */
  yieldToUi?: () => Promise<void>;
}

export interface RenderSlidesResult {
  images: RenderedSlide[];
  /** 1-based indexes of the slides that could not be rendered */
  failed: number[];
  cancelled: boolean;
  overBudget: boolean;
  totalBytes: number;
}

const defaultYield = (): Promise<void> => new Promise((resolve) => globalThis.setTimeout(resolve, 0));

export async function renderSlideImages(o: RenderSlidesOptions): Promise<RenderSlidesResult> {
  const render = o.render ?? renderSlideToPngBytes;
  const pause = o.yieldToUi ?? defaultYield;
  const total = o.deck.slides.length;
  const result: RenderSlidesResult = { images: [], failed: [], cancelled: false, overBudget: false, totalBytes: 0 };
  o.onProgress(0, total);
  for (let i = 0; i < total; i += 1) {
    if (o.isCancelled()) {
      result.cancelled = true;
      return result;
    }
    const slide = o.deck.slides[i];
    try {
      const png = await render(o.deck, slide, o.scale);
      if (result.totalBytes + png.bytes.length > o.maxBytes) {
        result.overBudget = true;
        return result;
      }
      result.totalBytes += png.bytes.length;
      result.images.push({ index1: i + 1, slideId: slide.id, bytes: png.bytes, widthPx: png.pixelWidth, heightPx: png.pixelHeight });
    } catch {
      result.failed.push(i + 1);
    }
    o.onProgress(i + 1, total);
    await pause();
  }
  if (o.isCancelled()) result.cancelled = true;
  return result;
}
