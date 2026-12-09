/**
 * Slide print pages as static markup built from the MODEL (never the live editor DOM): one `.hop-sp-page` per sheet of
 * paper holding the slides the plan placed on it, drawn by the same `renderStaticSlideDom` the filmstrip and the
 * presenter use, scaled into their millimetre boxes. Text stays text (selectable in a PDF); only shadows / opacity
 * are the browser's own business.
 *
 *   buildSlidePrintPages   fills the print container
 *   slidePrintCss          the `@media print` rules (page boxes never split, backgrounds printed)
 *   waitForPrintAssets     fonts and images are ready before the print dialog opens
 */
import type { PresentationDeck } from '../model/slide-model';
import { getSlideTheme } from '../model/themes';
import type { SlidePrintPlan } from '../model/slide-print-model';
import { renderStaticSlideDom } from './slide-canvas';
import { familiesOfParagraphs, preloadFonts } from './raster-text';

/** The page box is a hair shorter than the paper so rounding never pushes a blank page behind it. */
const PAGE_HEIGHT_SLACK_MM = 0.6;

export function slidePrintCss(plan: Pick<SlidePrintPlan, 'pageWidthMm' | 'pageHeightMm'>): string {
  const h = Math.round((plan.pageHeightMm - PAGE_HEIGHT_SLACK_MM) * 100) / 100;
  return `
    #hop-print-root, #hop-print-root * {
      -webkit-print-color-adjust: exact;
      print-color-adjust: exact;
    }
    #hop-print-root .hop-sp-doc { display: block; }
    #hop-print-root .hop-sp-page {
      position: relative;
      box-sizing: border-box;
      width: ${plan.pageWidthMm}mm;
      height: ${h}mm;
      overflow: hidden;
      background: #fff;
      break-after: page;
      page-break-after: always;
      break-inside: avoid;
      page-break-inside: avoid;
    }
    #hop-print-root .hop-sp-page:last-child {
      break-after: auto;
      page-break-after: auto;
    }
    #hop-print-root .hop-sp-pic {
      position: absolute;
      overflow: hidden;
      background: #fff;
      break-inside: avoid;
      page-break-inside: avoid;
    }
    #hop-print-root .hop-sp-pic.is-framed { box-shadow: 0 0 0 0.25mm #94a3b8; }
    #hop-print-root .hop-sp-pic > .hop-sl-stage {
      position: absolute;
      left: 0;
      top: 0;
      transform-origin: 0 0;
      box-shadow: none;
    }
    #hop-print-root .hop-sp-notes {
      position: absolute;
      overflow: hidden;
      box-sizing: border-box;
      white-space: pre-wrap;
      word-break: break-word;
      line-height: 1.4;
      color: #111827;
    }
  `;
}

const mm = (value: number): string => `${value}mm`;

function placeBox(el: HTMLElement, box: { x: number; y: number; w: number; h: number }): void {
  el.style.left = mm(box.x);
  el.style.top = mm(box.y);
  el.style.width = mm(box.w);
  el.style.height = mm(box.h);
}

/** Fills the (empty) print container. `plan` decides everything geometric; `deck` supplies the content. */
export function buildSlidePrintPages(root: HTMLElement, deck: PresentationDeck, plan: SlidePrintPlan): void {
  root.textContent = '';
  const doc = document.createElement('div');
  doc.className = 'hop-sp-doc';
  doc.dataset.orientation = plan.orientation;
  doc.dataset.perPage = String(plan.perPage);
  doc.dataset.pageCount = String(plan.pageCount);
  plan.pages.forEach((pagePlan, pageIndex) => {
    const page = document.createElement('section');
    page.className = 'hop-sp-page';
    page.dataset.page = String(pageIndex + 1);
    for (const slot of pagePlan.slots) {
      const slide = deck.slides[slot.slideIndex];
      if (!slide) continue;
      const pic = document.createElement('div');
      pic.className = `hop-sp-pic${plan.perPage > 1 ? ' is-framed' : ''}`;
      pic.dataset.slide = String(slot.slideIndex + 1);
      placeBox(pic, slot.box);
      const stage = document.createElement('div');
      stage.className = 'hop-sl-stage';
      renderStaticSlideDom(stage, deck, slide, `sp-${slot.slideIndex}`);
      stage.style.transform = `scale(${slot.cssScale})`;
      pic.appendChild(stage);
      page.appendChild(pic);
      if (slot.notes) {
        const notes = document.createElement('div');
        notes.className = 'hop-sp-notes';
        notes.dataset.slide = String(slot.slideIndex + 1);
        placeBox(notes, slot.notes);
        notes.style.fontSize = `${slot.notes.fontPt}pt`;
        notes.textContent = slot.notes.text;
        page.appendChild(notes);
      }
    }
    doc.appendChild(page);
  });
  root.appendChild(doc);
}

/** Font families and a character sample of the printed slides (what `preloadFonts` needs). */
export function collectPrintFonts(deck: PresentationDeck, slideIndices: readonly number[]): { families: Set<string>; text: string } {
  const theme = getSlideTheme(deck.themeId);
  const families = new Set<string>(['맑은 고딕', theme.headingFont, theme.bodyFont]);
  let text = '';
  for (const index of slideIndices) {
    const slide = deck.slides[index];
    if (!slide) continue;
    text += slide.notes;
    for (const el of slide.elements) {
      if (el.kind === 'text' || el.kind === 'shape') {
        familiesOfParagraphs(el.paragraphs, families);
        text += el.paragraphs.map((p) => p.runs.map((r) => r.text).join('')).join('');
      } else if (el.kind === 'table') {
        text += el.rows.map((r) => r.cells.map((c) => c.text).join('')).join('');
      } else if (el.kind === 'chart') {
        text += `${el.title}${el.categories.join('')}${el.series.map((s) => s.name).join('')}0123456789`;
      }
    }
  }
  return { families, text };
}

function waitFor(promise: Promise<unknown>, ms: number): Promise<void> {
  return new Promise((resolve) => {
    const timer = setTimeout(resolve, ms);
    promise.then(
      () => { clearTimeout(timer); resolve(); },
      () => { clearTimeout(timer); resolve(); },
    );
  });
}

const nextFrame = (): Promise<void> => new Promise((resolve) => requestAnimationFrame(() => resolve()));

/**
 * Print needs every web font and picture on hand when the dialog opens: the page is laid out once, there is no second
 * chance after "Print". Never rejects (a missing font falls back to the next family, like on screen).
 */
export async function waitForPrintAssets(root: HTMLElement, deck: PresentationDeck, slideIndices: readonly number[]): Promise<void> {
  const { families, text } = collectPrintFonts(deck, slideIndices);
  const images = Array.from(root.querySelectorAll('img')).map((img) => (typeof img.decode === 'function' ? img.decode().catch(() => undefined) : Promise.resolve()));
  await Promise.all([preloadFonts(families, text, 6000), waitFor(Promise.all(images), 6000)]);
  await nextFrame();
  await nextFrame();
}
