import type { ShortcutDef } from '@/upstream/shortcuts';

type ShortcutEntry = [ShortcutDef, string];

/**
 * Word-style bindings that replace Hangul bindings while a DOCX document is active.
 * `code` keeps them working when a Korean IME reports jamo in `key`.
 */
export const WORD_SHORTCUTS: readonly ShortcutEntry[] = [
  [{ key: 'e', code: 'KeyE', ctrl: true }, 'format:align-center'],
  [{ key: 'l', code: 'KeyL', ctrl: true }, 'format:align-left'],
  [{ key: 'r', code: 'KeyR', ctrl: true }, 'format:align-right'],
  [{ key: 'j', code: 'KeyJ', ctrl: true }, 'format:align-justify'],
  [{ key: 'd', code: 'KeyD', ctrl: true }, 'format:char-shape'],
  [{ key: 'h', code: 'KeyH', ctrl: true }, 'edit:find-replace'],
  [{ key: 'g', code: 'KeyG', ctrl: true }, 'edit:goto'],
  [{ key: 'k', code: 'KeyK', ctrl: true }, 'insert:hyperlink'],
  [{ key: 'enter', ctrl: true }, 'page:break'],
  [{ key: '8', code: 'Digit8', ctrl: true, shift: true }, 'view:para-mark'],
];

/**
 * Hangul-only bindings dropped in Word mode: the Word binding above owns the
 * command, the key means something else in Word (F6/F7, Alt+T), or the command
 * is hidden in Word mode (block average/product).
 */
const HANGUL_ONLY_COMMANDS = new Set([
  ...WORD_SHORTCUTS.map(([, commandId]) => commandId),
  'format:para-shape',
  'format:style-dialog',
  'file:page-setup',
  'table:block-avg',
  'table:block-product',
]);

/**
 * Menu shortcut labels shown in Word mode. An empty label clears the Hangul hint
 * because that binding no longer fires in Word mode.
 */
export const WORD_SHORTCUT_LABELS: Readonly<Record<string, string>> = {
  ...Object.fromEntries(WORD_SHORTCUTS.map(([def, commandId]) => [commandId, shortcutLabel(def)])),
  'edit:delete': '',
  'edit:find-again': '',
  'format:para-shape': '',
  'format:style-dialog': '',
  'file:page-setup': '',
  'page:setup': '',
};

let hangulSnapshot: ShortcutEntry[] | null = null;

/**
 * Swaps the live shortcut table in place. Upstream keyboard handlers import this
 * exact array, so mutation is the only way to change bindings without forking them.
 * Switching back to Hangul restores the original entries and order exactly.
 */
export function applyShortcutFlavor(shortcuts: ShortcutEntry[], flavor: 'hangul' | 'word'): void {
  if (flavor === 'word') {
    if (hangulSnapshot) return;
    hangulSnapshot = shortcuts.slice();
    const wordCombos = new Set(WORD_SHORTCUTS.map(([def]) => comboKey(def)));
    const kept = shortcuts.filter(([def, commandId]) => (
      !HANGUL_ONLY_COMMANDS.has(commandId) && !wordCombos.has(comboKey(def))
    ));
    shortcuts.splice(0, shortcuts.length, ...WORD_SHORTCUTS, ...kept);
    return;
  }
  if (!hangulSnapshot) return;
  shortcuts.splice(0, shortcuts.length, ...hangulSnapshot);
  hangulSnapshot = null;
}

/** Normalized modifier+key identity; Hangul jamo keys fold onto their Latin key. */
function comboKey(def: ShortcutDef): string {
  const key = def.code?.toLowerCase().replace(/^key|^digit/, '') ?? latinKey(def.key);
  return [def.ctrl ? 'ctrl' : '', def.shift ? 'shift' : '', def.alt ? 'alt' : '', key].join('+');
}

const JAMO_TO_LATIN: Readonly<Record<string, string>> = {
  'ㄷ': 'e', 'ㅣ': 'l', 'ㄱ': 'r', 'ㅓ': 'j', 'ㅇ': 'd', 'ㅗ': 'h', 'ㅎ': 'g', 'ㅏ': 'k',
};

function latinKey(key: string): string {
  const lower = key.toLowerCase();
  return JAMO_TO_LATIN[lower] ?? lower;
}

function shortcutLabel(def: ShortcutDef): string {
  const parts = [def.ctrl ? 'Ctrl' : '', def.shift ? 'Shift' : '', def.alt ? 'Alt' : ''].filter(Boolean);
  const key = def.key === 'enter' ? 'Enter' : def.key.toUpperCase();
  return [...parts, key].join('+');
}
