/**
 * Which key does what inside the side canvas pane (PURE). The pane owns these keys: Delete and Ctrl+Z must edit the
 * diagram, never the document behind it. `typing` = a text field has focus (it keeps its native behaviour), `control` =
 * a button / checkbox has focus (Enter and arrows belong to it).
 */
export type CanvasKeyAction =
  | { type: 'delete' }
  | { type: 'undo' }
  | { type: 'redo' }
  | { type: 'apply' }
  | { type: 'escape' }
  | { type: 'edit' }
  | { type: 'nudge'; dx: number; dy: number }
  | { type: 'swallow' };

export interface CanvasKeyInput {
  key: string;
  ctrlKey?: boolean;
  metaKey?: boolean;
  shiftKey?: boolean;
  altKey?: boolean;
}

export interface CanvasKeyContext {
  typing: boolean;
  control: boolean;
}

const NUDGE: Record<string, [number, number]> = {
  ArrowLeft: [-1, 0],
  ArrowRight: [1, 0],
  ArrowUp: [0, -1],
  ArrowDown: [0, 1],
};

/** Ctrl/Cmd combinations the pane swallows even when it does nothing with them (select-all, copy/cut of the page). */
const SWALLOWED_MOD_KEYS = new Set(['a', 'c', 'x', 'v', 'd']);

export function interpretCanvasKey(input: CanvasKeyInput, context: CanvasKeyContext): CanvasKeyAction | null {
  const mod = Boolean(input.ctrlKey || input.metaKey);
  const key = input.key.length === 1 ? input.key.toLowerCase() : input.key;

  if (context.typing) {
    if (mod && key === 'Enter') return { type: 'apply' };
    return null;
  }
  if (mod) {
    if (key === 'z') return input.shiftKey ? { type: 'redo' } : { type: 'undo' };
    if (key === 'y') return { type: 'redo' };
    if (key === 'Enter') return { type: 'apply' };
    return SWALLOWED_MOD_KEYS.has(key) ? { type: 'swallow' } : null;
  }
  if (input.altKey) return null;
  if (key === 'Escape') return { type: 'escape' };
  if (key === 'Delete' || key === 'Backspace') return { type: 'delete' };
  if (context.control) return null;
  if (key === 'Enter' || key === 'F2') return { type: 'edit' };
  const step = NUDGE[key];
  if (step) {
    const amount = input.shiftKey ? 10 : 1;
    return { type: 'nudge', dx: step[0] * amount, dy: step[1] * amount };
  }
  return null;
}
