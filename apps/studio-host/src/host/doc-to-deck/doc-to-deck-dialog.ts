/**
 * Controller of the "Create slides from document" modal: reads the document (chunked, cancellable), shows
 * the options and a live preview, then builds the deck and hands it to the slides workspace.
 *
 * Behaviour contract: focus is trapped inside the dialog, Escape / the backdrop / the close button close it
 * (not while the deck is being created), every keydown stays inside (document shortcuts must not fire on the
 * document behind a modal), and on narrow screens the CSS turns it into a bottom sheet.
 */
import { t } from '../../hop-i18n';
import type { DocOutlineProgress, DocOutlineSource } from '../bridges/doc-outline-source';
import type { WorkspaceTransferHub } from '../workspace-transfer';
import {
  buildDialog, renderNotices, renderPreview, syncControls, type CheckOptionKey, type DialogRefs,
} from './doc-to-deck-dialog-dom';
import { deckLanguage, docToDeckLabels, handOverText } from './doc-to-deck-labels';
import { createDeckFromDocument, planDeckDraft, type DeckPlan, type DocToDeckInput } from './doc-to-deck-model';
import { normalizeDocToDeckOptions, type DocToDeckOptions } from './doc-to-deck-options';
import { sendDeckToSlides } from './doc-to-deck-send';

export interface DocToDeckDialogDeps {
  fileName: string;
  /** Reads the open document; must stop early (and say so) when `isCancelled()` turns true. */
  collect(control: { isCancelled(): boolean; onProgress(progress: DocOutlineProgress): void }): Promise<DocOutlineSource>;
  hub: Pick<WorkspaceTransferHub, 'send'>;
  notify(message: string): void;
  initialOptions?: Partial<DocToDeckOptions>;
  onOptionsChange?(options: DocToDeckOptions): void;
  document?: Document;
}

export interface DocToDeckDialogHandle {
  close(): void;
  isOpen(): boolean;
  /** Resolves when the dialog has closed. */
  closed: Promise<void>;
}

type Phase = 'reading' | 'ready' | 'failed' | 'creating' | 'closed';

const FOCUSABLE = 'button:not([disabled]), input:not([disabled]), select:not([disabled]), textarea:not([disabled]), [tabindex]:not([tabindex="-1"])';

function nextFrame(doc: Document): Promise<void> {
  const view = doc.defaultView;
  return new Promise((resolve) => (view?.requestAnimationFrame ? view.requestAnimationFrame(() => resolve()) : setTimeout(resolve, 16)));
}

function isVisible(node: HTMLElement): boolean {
  return node.getClientRects().length > 0;
}

export function openDocToDeckDialog(deps: DocToDeckDialogDeps): DocToDeckDialogHandle {
  const doc = deps.document ?? document;
  const refs: DialogRefs = buildDialog(doc);
  const previouslyFocused = doc.activeElement as HTMLElement | null;
  const coarse = doc.defaultView?.matchMedia?.('(pointer: coarse)').matches ?? false;
  let options = normalizeDocToDeckOptions({ ...deps.initialOptions, title: '' });
  let phase: Phase = 'reading';
  let source: DocOutlineSource | null = null;
  let plan: DeckPlan | null = null;
  let titleTouched = false;
  let planTimer: number | null = null;
  let resolveClosed: () => void = () => undefined;
  const closed = new Promise<void>((resolve) => { resolveClosed = resolve; });

  const input = (): DocToDeckInput => ({
    source: source as DocOutlineSource,
    fileName: deps.fileName,
    lang: deckLanguage(),
    labels: docToDeckLabels(),
  });

  function setStatus(text: string, tone: 'info' | 'empty' | 'error' = 'info'): void {
    refs.status.textContent = text;
    refs.status.dataset.tone = tone;
  }

  function updateButtons(): void {
    const slides = plan?.preview.slideCount ?? 0;
    const busy = phase === 'creating';
    const canCreate = phase === 'ready' && slides > 0;
    refs.createButton.disabled = !canCreate;
    refs.createButton.textContent = busy
      ? t('hop.docToDeck.creating')
      : slides > 0 ? t('hop.docToDeck.createCount', { count: slides }) : t('hop.docToDeck.create');
    refs.createButton.setAttribute('aria-busy', String(busy));
    refs.cancelButton.disabled = busy;
    refs.dialog.dataset.phase = phase;
  }

  function replan(): void {
    planTimer = null;
    if (!source || phase === 'closed') return;
    plan = planDeckDraft(input(), options);
    if (!titleTouched) refs.titleInput.value = plan.preview.defaultTitle;
    refs.titleInput.placeholder = plan.preview.defaultTitle;
    renderNotices(refs, plan);
    renderPreview(refs, plan);
    const { counts } = plan.preview;
    if (plan.preview.slideCount === 0 && counts.h1 + counts.h2 + counts.h3 + counts.paragraphs === 0) {
      setStatus(t('hop.docToDeck.empty'), 'empty');
    } else {
      setStatus(t('hop.docToDeck.found', { headings: counts.h1 + counts.h2 + counts.h3, paragraphs: counts.paragraphs }));
    }
    updateButtons();
  }

  function scheduleReplan(): void {
    if (planTimer !== null) return;
    const view = doc.defaultView;
    planTimer = view ? view.setTimeout(replan, 60) : (setTimeout(replan, 60) as unknown as number);
  }

  function close(): void {
    if (phase === 'closed') return;
    phase = 'closed';
    if (planTimer !== null) (doc.defaultView ?? window).clearTimeout(planTimer);
    refs.backdrop.remove();
    if (!coarse && previouslyFocused?.isConnected) {
      try {
        previouslyFocused.focus({ preventScroll: true });
      } catch {
        // The element may have become unfocusable; losing focus restoration is harmless.
      }
    }
    resolveClosed();
  }

  async function confirm(): Promise<void> {
    if (phase !== 'ready' || !plan || plan.preview.slideCount === 0) return;
    phase = 'creating';
    updateButtons();
    await nextFrame(doc);
    let outcome;
    try {
      outcome = await sendDeckToSlides(deps.hub, createDeckFromDocument(input(), options));
    } catch {
      deps.notify(t('hop.docToDeck.sendFailed'));
      phase = 'ready';
      updateButtons();
      return;
    }
    deps.notify(handOverText(outcome));
    if (outcome.ok) {
      close();
      return;
    }
    phase = 'ready';
    updateButtons();
  }

  function changeOptions(patch: Partial<DocToDeckOptions>): void {
    options = normalizeDocToDeckOptions({ ...options, ...patch });
    syncControls(refs, options);
    deps.onOptionsChange?.({ ...options, title: '' });
    scheduleReplan();
  }

  function trapTab(event: KeyboardEvent): void {
    const nodes = Array.from(refs.dialog.querySelectorAll<HTMLElement>(FOCUSABLE)).filter(isVisible);
    if (nodes.length === 0) {
      event.preventDefault();
      refs.dialog.focus();
      return;
    }
    const first = nodes[0];
    const last = nodes[nodes.length - 1];
    const active = doc.activeElement;
    if (event.shiftKey && (active === first || active === refs.dialog)) {
      event.preventDefault();
      last.focus();
    } else if (!event.shiftKey && active === last) {
      event.preventDefault();
      first.focus();
    } else if (!refs.dialog.contains(active)) {
      event.preventDefault();
      first.focus();
    }
  }

  function onKeydown(event: KeyboardEvent): void {
    if (event.key === 'Escape') {
      event.preventDefault();
      if (phase !== 'creating') close();
    } else if (event.key === 'Tab') {
      trapTab(event);
    } else if (event.key === 'Enter' && event.target === refs.titleInput && !event.isComposing && event.keyCode !== 229) {
      event.preventDefault();
      void confirm();
    }
    // Document shortcuts (Ctrl+Z, Ctrl+S, ...) must not run on the document behind the modal.
    event.stopPropagation();
  }

  // --- wiring -------------------------------------------------------------------------------------
  refs.backdrop.addEventListener('mousedown', (event) => {
    if (event.target === refs.backdrop && phase !== 'creating') close();
  });
  refs.backdrop.addEventListener('keydown', onKeydown);
  refs.closeButton.addEventListener('click', () => { if (phase !== 'creating') close(); });
  refs.cancelButton.addEventListener('click', () => { if (phase !== 'creating') close(); });
  refs.createButton.addEventListener('click', () => { void confirm(); });
  refs.titleInput.addEventListener('input', () => {
    titleTouched = true;
    changeOptions({ title: refs.titleInput.value });
  });
  for (const key of Object.keys(refs.checks) as CheckOptionKey[]) {
    refs.checks[key].addEventListener('change', () => changeOptions({ [key]: refs.checks[key].checked }));
  }
  refs.bullets.addEventListener('change', () => changeOptions({ maxBullets: Number(refs.bullets.value) }));
  for (const radio of refs.themes) {
    radio.addEventListener('change', () => { if (radio.checked) changeOptions({ themeId: radio.value as DocToDeckOptions['themeId'] }); });
  }

  // --- open ---------------------------------------------------------------------------------------
  syncControls(refs, options);
  setStatus(t('hop.docToDeck.readingShort'));
  updateButtons();
  renderPreview(refs, null);
  doc.body.append(refs.backdrop);
  refs.dialog.focus({ preventScroll: true });

  void deps
    .collect({
      isCancelled: () => phase === 'closed',
      onProgress: (progress) => {
        if (phase === 'reading' && progress.total > 0) {
          setStatus(t('hop.docToDeck.reading', { done: progress.scanned, total: progress.total }));
        }
      },
    })
    .then((result) => {
      if (phase === 'closed') return;
      source = result;
      phase = 'ready';
      replan();
      if (!coarse && !refs.createButton.disabled && doc.activeElement === refs.dialog) refs.createButton.focus({ preventScroll: true });
    })
    .catch(() => {
      if (phase === 'closed') return;
      phase = 'failed';
      setStatus(t('hop.docToDeck.readFailed'), 'error');
      updateButtons();
    });

  return { close, isOpen: () => phase !== 'closed', closed };
}
