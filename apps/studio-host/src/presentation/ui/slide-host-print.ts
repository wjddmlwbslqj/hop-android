/**
 * Print / "Save as PDF" of the slide workspace: the options dialog, the print job and Ctrl/Cmd+P.
 *
 *  - the pages are rebuilt from the deck MODEL inside the shared print container (`ui/print-job.ts`), never from the live
 *    editor DOM; the platform call is `options.print` (desktop webview print, Android print service, `window.print`);
 *  - Ctrl/Cmd+P is claimed only while the slide workspace is on screen (the document-level shortcut policy ignores
 *    `file:print` there), and never inside dialogs, the side sheet or the presenter, which own their keys.
 */
import { showToast } from '@/upstream/ui';
import { t } from '../../hop-i18n';
import { runPrintJob } from '../../ui/print-job';
import { DEFAULT_PRINT_CHOICE, planSlidePrint, resolvePrintChoice, type SlidePrintChoice } from '../model/slide-print-model';
import { deckTitleWithoutExtension } from '../model/slide-text';
import type { SlideHostState } from './slide-host-state';
import type { PresentationHostOptions } from './slide-host-types';
import { isComposingKeyEvent } from './slide-key-guard';
import { openSlidePrintDialog } from './slide-print-dialog';
import { buildSlidePrintPages, slidePrintCss, waitForPrintAssets } from './slide-print-dom';
import type { SlideRibbonCallbacks } from './slide-ribbon';

export interface SlidePrintDeps {
  state: Pick<SlideHostState, 'getDeck'>;
  options: Pick<PresentationHostOptions, 'print' | 'onStatusMessage'>;
  /** workspace visible and no presenter open */
  isActive: () => boolean;
}

export interface SlidePrint {
  /** options dialog, then the print job; true when the job reached the platform print call */
  open(): Promise<boolean>;
  isBusy(): boolean;
  ribbon: Pick<SlideRibbonCallbacks, 'onPrint'>;
  mount(): void;
  destroy(): void;
}

/** Dialogs and the side sheet own their keys (Ctrl+P inside them is theirs). */
const KEY_OWNERS = '.hop-ts-pane, .hop-sl-modal-backdrop, [role="dialog"], [aria-modal="true"], #hop-slide-presenter';

export function createSlidePrint(deps: SlidePrintDeps): SlidePrint {
  let busy = false;
  let remembered: SlidePrintChoice = { ...DEFAULT_PRINT_CHOICE };

  const toast = (message: string) => showToast({ message });

  const runJob = async (choice: SlidePrintChoice): Promise<boolean> => {
    const deck = deps.state.getDeck();
    const resolved = resolvePrintChoice(choice, deck.slides.length, deck.activeSlideIndex);
    if (!resolved.ok) {
      toast(t('hop.slidePrint.nothing'));
      return false;
    }
    const plan = planSlidePrint({
      slideWidth: deck.slideWidthPt,
      slideHeight: deck.slideHeightPt,
      slides: resolved.indices.map((index) => ({ index, notes: deck.slides[index]?.notes ?? '' })),
      perPage: choice.perPage,
      includeNotes: choice.includeNotes,
    });
    const name = deckTitleWithoutExtension(deck).trim() || t('hop.slidePrint.defaultName');
    try {
      deps.options.onStatusMessage?.(t('hop.slidePrint.preparing'));
      await runPrintJob({
        jobName: t('hop.slidePrint.jobName', { name }),
        pageCss: plan.pageCss,
        extraPrintCss: slidePrintCss(plan),
        rootData: {
          kind: 'slides',
          pageCount: String(plan.pageCount),
          orientation: plan.orientation,
          perPage: String(plan.perPage),
          slides: String(plan.slideCount),
        },
        async buildContent(root) {
          buildSlidePrintPages(root, deck, plan);
          await waitForPrintAssets(root, deck, resolved.indices);
        },
        print: deps.options.print,
        onStatus: deps.options.onStatusMessage,
      });
      return true;
    } catch (error) {
      console.error('[slides] print failed:', error);
      toast(t('hop.slidePrint.failed'));
      return false;
    }
  };

  const open = async (): Promise<boolean> => {
    if (busy) return false;
    const deck = deps.state.getDeck();
    if (deck.slides.length === 0) {
      toast(t('hop.slidePrint.nothing'));
      return false;
    }
    busy = true;
    try {
      const choice = await openSlidePrintDialog({
        slideCount: deck.slides.length,
        activeIndex: deck.activeSlideIndex,
        slideWidth: deck.slideWidthPt,
        slideHeight: deck.slideHeightPt,
        notes: deck.slides.map((s) => s.notes),
        initial: remembered,
      });
      if (!choice) return false;
      remembered = choice;
      return await runJob(choice);
    } finally {
      busy = false;
    }
  };

  const onKeyDown = (e: KeyboardEvent) => {
    if (!deps.isActive() || isComposingKeyEvent(e)) return;
    const mod = e.ctrlKey || e.metaKey;
    // `code` as well: on a Korean layout `key` is a jamo, not "p"
    if (!mod || e.altKey || e.shiftKey || !(e.key.toLowerCase() === 'p' || e.code === 'KeyP')) return;
    const target = e.target as Element | null;
    if (busy) {
      // the dialog (or a job being prepared) is up: keep the browser's own print away from it
      e.preventDefault();
      return;
    }
    if (target?.closest?.(KEY_OWNERS)) return;
    e.preventDefault();
    void open();
  };

  return {
    open,
    isBusy: () => busy,
    ribbon: { onPrint: () => { void open(); } },
    mount() {
      window.addEventListener('keydown', onKeyDown);
    },
    destroy() {
      window.removeEventListener('keydown', onKeyDown);
      document.getElementById('hop-slide-print-dialog')?.closest('.hop-sl-modal-backdrop')?.remove();
    },
  };
}
