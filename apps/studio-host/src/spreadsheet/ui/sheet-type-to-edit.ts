/** Key facts the grid reads from a KeyboardEvent (a plain object in unit tests). */
export interface TypedKey {
  key: string;
  keyCode?: number;
  isComposing?: boolean;
  ctrlKey?: boolean;
  metaKey?: boolean;
  altKey?: boolean;
}

/** The key belongs to an IME composition (or a soft/hardware keyboard that reports through the IME). */
export function isImeKey(e: TypedKey): boolean {
  return e.isComposing === true || e.keyCode === 229 || e.key === 'Process';
}

/**
 * What a key pressed on a selected (not editing) cell starts: the printable character it types, `''`
 * for an IME / Android keyboard key whose text arrives through composition or input events (the editor
 * must open and take focus right away so that text is not lost), or `null` when it starts no edit.
 */
export function typeToEditStart(e: TypedKey): string | null {
  if (e.ctrlKey || e.metaKey || e.altKey) return null;
  if (isImeKey(e) || e.key === 'Unidentified') return '';
  return e.key.length === 1 ? e.key : null;
}
