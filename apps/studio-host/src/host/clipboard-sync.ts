import { detectDesktopPlatform } from '../core/platform';
import type { CommandDispatcher } from '@/upstream/commands';

type ClipboardSyncInputHandler = {
  /** Upstream editor input (private at runtime; a textarea or a contenteditable surface). */
  textarea?: unknown;
  cursor?: {
    isInCellSelectionMode?: () => boolean;
    isInTableObjectSelection?: () => boolean;
    isInPictureObjectSelection?: () => boolean;
    isInHeaderFooter?: () => boolean;
  };
};

/** The document editor's own input surface: upstream's textarea or a HOP `hidden-textarea`. */
function isEditorInput(el: HTMLElement, inputHandler: ClipboardSyncInputHandler): boolean {
  return el === inputHandler.textarea || el.classList?.contains('hidden-textarea') === true;
}

function isExternalEditableTarget(target: EventTarget | null, inputHandler: ClipboardSyncInputHandler): boolean {
  const el = target as HTMLElement | null;
  if (!el || typeof el.tagName !== 'string') return false;
  if (isEditorInput(el, inputHandler)) return false;
  const tag = el.tagName.toUpperCase();
  if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT') return true;
  return el.isContentEditable === true;
}

export function mountClipboardSync(
  _container: HTMLElement,
  inputHandler: ClipboardSyncInputHandler,
  dispatcher: Pick<CommandDispatcher, 'dispatch'>,
): () => void {
  const doc = document;
  const onKeyDown = (event: KeyboardEvent) => {
    if (!(event.ctrlKey || event.metaKey) || event.altKey) return;
    if (isExternalEditableTarget(event.target, inputHandler)) return;
    const key = event.key.toLowerCase();
    if (key !== 'c' && key !== 'x' && key !== 'v') return;

    const isAndroid = detectDesktopPlatform() === 'android';
    const inCellBlock = inputHandler.cursor?.isInCellSelectionMode?.() === true;
    const inTableObj = inputHandler.cursor?.isInTableObjectSelection?.() === true;
    const inPicObj = inputHandler.cursor?.isInPictureObjectSelection?.() === true;
    const inHeaderFooter = inputHandler.cursor?.isInHeaderFooter?.() === true;

    if (key === 'v') {
      if (!isAndroid) return;
      event.preventDefault();
      event.stopImmediatePropagation();
      dispatcher.dispatch('edit:paste');
      return;
    }

    if (inCellBlock || inTableObj || inPicObj || inHeaderFooter || isAndroid) {
      event.preventDefault();
      event.stopImmediatePropagation();
      dispatcher.dispatch(key === 'x' ? 'edit:cut' : 'edit:copy');
    }
  };

  doc.addEventListener('keydown', onKeyDown, true);
  return () => {
    doc.removeEventListener('keydown', onKeyDown, true);
  };
}
