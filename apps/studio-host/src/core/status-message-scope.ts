/**
 * One status-bar message line shared by the four workspaces (jr-18).
 * Each app mode keeps its own last message; switching modes restores the target mode's message,
 * so the documents home never shows a deck/workbook file name left behind by Slides/Sheets.
 */
export type StatusAppMode = 'document' | 'spreadsheet' | 'presentation';

interface TextTarget {
  textContent: string | null;
}

export interface StatusMessageScope {
  /** store the message for `mode`; shown immediately only when `mode` is the active one */
  set(mode: StatusAppMode, message: string): void;
  /** remember the active mode's current text and show the target mode's last message */
  switchTo(mode: StatusAppMode): void;
  active(): StatusAppMode;
}

export function createStatusMessageScope(target: () => TextTarget | null): StatusMessageScope {
  const saved = new Map<StatusAppMode, string>();
  let current: StatusAppMode = 'document';
  const write = (message: string) => {
    const el = target();
    if (el) el.textContent = message;
  };
  return {
    set(mode, message) {
      saved.set(mode, message);
      if (mode === current) write(message);
    },
    switchTo(mode) {
      if (mode === current) return;
      saved.set(current, target()?.textContent ?? '');
      current = mode;
      write(saved.get(mode) ?? '');
    },
    active: () => current,
  };
}
