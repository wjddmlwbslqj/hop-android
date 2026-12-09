import { readClipFromHtml } from './sheet-clipboard';
import type { ClipboardActions } from './sheet-clipboard-actions';

/**
 * Native copy / cut / paste events of the grid (Ctrl/Cmd+C/X/V on desktop, hardware keyboards and the
 * system menu on Android). These events carry `clipboardData`, which works without the permission
 * prompt of `navigator.clipboard.readText` (refused in Android WebView). Only the grid itself is
 * handled: the cell editor, the formula bar and dialogs keep their native text clipboard.
 */
export function bindGridClipboard(gridEl: HTMLElement, clipboard: ClipboardActions): () => void {
  const owns = (): boolean => document.activeElement === gridEl;

  const onCopyOrCut = (e: ClipboardEvent) => {
    if (!owns() || !e.clipboardData) return;
    const payload = clipboard.take(e.type === 'cut');
    e.clipboardData.setData('text/plain', payload.tsv);
    e.clipboardData.setData('text/html', payload.html);
    e.preventDefault();
  };

  const onPaste = (e: ClipboardEvent) => {
    if (!owns() || !e.clipboardData) return;
    const text = e.clipboardData.getData('text/plain');
    const clip = readClipFromHtml(e.clipboardData.getData('text/html')) ?? clipboard.matchLast(text);
    e.preventDefault();
    if (!text && !clip) return;
    clipboard.pasteContent({ clip, text });
  };

  document.addEventListener('copy', onCopyOrCut);
  document.addEventListener('cut', onCopyOrCut);
  document.addEventListener('paste', onPaste);
  return () => {
    document.removeEventListener('copy', onCopyOrCut);
    document.removeEventListener('cut', onCopyOrCut);
    document.removeEventListener('paste', onPaste);
  };
}
