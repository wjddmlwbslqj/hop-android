/**
 * Toast through the upstream facade, loaded on first use so pure modules and node tests never pull the upstream UI in.
 * The text is already translated by the caller; nothing about the document is ever logged or sent anywhere.
 */
export function showToastLater(message: string, options: { durationMs?: number; confirmLabel?: string } = {}): void {
  void import('@/upstream/ui').then((ui) => ui.showToast({ message, ...options })).catch(() => undefined);
}
