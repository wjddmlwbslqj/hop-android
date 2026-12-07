import { t } from '../../hop-i18n';
import { formatShortcutLabel } from '@/upstream/shortcuts';
import { WORD_LABEL_KEYS } from './word-labels';
import { WORD_SHORTCUT_LABELS } from './word-shortcuts';

export type DocumentFlavor = 'hangul' | 'word';

/**
 * HWP-only commands hidden in Word mode. `document-flavor.css` hides each of
 * them; the flavor test keeps the two lists in sync.
 */
export const WORD_HIDDEN_COMMANDS: readonly string[] = [
  'insert:para-band',
  'insert:field',
  'page:hide-current',
  'page:apply-hf-template',
  'page:new-page-num',
  'table:block-formula',
  'table:block-sum',
  'table:block-avg',
  'table:block-product',
  'table:thousand-sep',
  'table:decimal-add',
  'table:decimal-remove',
  'view:ctrl-mark',
  'view:grid-settings',
];

const RELABELED = 'data-word-relabeled';
const HANGUL_SHORTCUT = 'data-hangul-shortcut';
// Hangul two-stroke chords (Ctrl+K,x / Ctrl+G,x) cannot start in Word mode because
// Ctrl+K and Ctrl+G are bound to Word commands there.
const HANGUL_CHORD = /^(Ctrl\+|⌘)(K|G)[,+]/i;

/** Swaps static `data-i18n*` labels between the Hangul and Word wording. */
export function relabelForFlavor(root: ParentNode, flavor: DocumentFlavor): void {
  const selector = flavor === 'word'
    ? '[data-i18n],[data-i18n-lines],[data-i18n-title]'
    : `[${RELABELED}]`;
  for (const el of root.querySelectorAll<HTMLElement>(selector)) {
    const changed = relabelElement(el, flavor);
    if (flavor === 'word' && changed) el.setAttribute(RELABELED, '');
    if (flavor === 'hangul') el.removeAttribute(RELABELED);
  }
}

function relabelElement(el: HTMLElement, flavor: DocumentFlavor): boolean {
  let changed = false;
  const textKey = el.getAttribute('data-i18n');
  if (textKey && WORD_LABEL_KEYS[textKey]) {
    setOwnText(el, labelFor(textKey, flavor));
    changed = true;
  }
  const linesKey = el.getAttribute('data-i18n-lines');
  if (linesKey && WORD_LABEL_KEYS[linesKey]) {
    setLines(el, labelFor(linesKey, flavor));
    changed = true;
  }
  const titleKey = el.getAttribute('data-i18n-title');
  if (titleKey && WORD_LABEL_KEYS[titleKey]) {
    el.setAttribute('title', labelFor(titleKey, flavor));
    changed = true;
  }
  return changed;
}

export function labelFor(key: string, flavor: DocumentFlavor): string {
  const wordKey = WORD_LABEL_KEYS[key];
  return flavor === 'word' && wordKey ? t(wordKey) : t(key);
}

/** Updates menu shortcut hints; the Hangul text is captured once and restored verbatim. */
export function syncMenuShortcutHints(root: ParentNode, flavor: DocumentFlavor): void {
  for (const hint of root.querySelectorAll<HTMLElement>('.md-item[data-cmd] > .md-shortcut')) {
    const commandId = hint.parentElement?.dataset.cmd ?? '';
    if (!hint.hasAttribute(HANGUL_SHORTCUT)) {
      hint.setAttribute(HANGUL_SHORTCUT, hint.textContent ?? '');
    }
    const hangul = hint.getAttribute(HANGUL_SHORTCUT) ?? '';
    hint.textContent = flavor === 'word' ? wordShortcutHint(commandId, hangul) : hangul;
  }
}

function wordShortcutHint(commandId: string, hangul: string): string {
  const word = WORD_SHORTCUT_LABELS[commandId];
  if (word !== undefined) return word ? formatShortcutLabel(word) : '';
  return HANGUL_CHORD.test(hangul.trim()) ? '' : hangul;
}

/**
 * Marks menu parts that only exist for HWP commands: template submenus and the
 * separators that would otherwise dangle once their group is hidden in Word mode.
 */
export function markHwpOnlyMenuParts(root: ParentNode): void {
  for (const panel of root.querySelectorAll<HTMLElement>('.md-hf-template-panel')) {
    panel.closest('.md-sub')?.setAttribute('data-hwp-only', '');
  }
  const hiddenCommands = new Set(WORD_HIDDEN_COMMANDS);
  const isHwpOnly = (el: Element): boolean => (
    el.hasAttribute('data-hwp-only') || hiddenCommands.has((el as HTMLElement).dataset?.cmd ?? '')
  );
  for (const sep of root.querySelectorAll<HTMLElement>('.md-sep')) {
    const siblings = Array.from(sep.parentElement?.children ?? []);
    const index = siblings.indexOf(sep);
    // The group a separator introduces is hidden, or nothing visible precedes it.
    const after = itemsUntilNextSeparator(siblings.slice(index + 1));
    const leading = siblings.slice(0, index).filter((el) => !el.classList.contains('md-sep'));
    if (after.every(isHwpOnly) || (leading.length > 0 && leading.every(isHwpOnly))) {
      sep.setAttribute('data-hwp-only', '');
    }
  }
}

function itemsUntilNextSeparator(elements: Element[]): Element[] {
  const end = elements.findIndex((el) => el.classList.contains('md-sep'));
  return end === -1 ? elements : elements.slice(0, end);
}

function setOwnText(el: HTMLElement, value: string): void {
  const texts = Array.from(el.childNodes).filter(
    (node): node is Text => node.nodeType === Node.TEXT_NODE && (node.nodeValue ?? '').trim() !== '',
  );
  if (texts.length === 0) {
    el.appendChild(el.ownerDocument.createTextNode(value));
    return;
  }
  texts[0].nodeValue = value;
  for (const extra of texts.slice(1)) extra.nodeValue = '';
}

function setLines(el: HTMLElement, value: string): void {
  el.textContent = '';
  value.split('\n').forEach((line, index) => {
    if (index > 0) el.appendChild(el.ownerDocument.createElement('br'));
    el.appendChild(el.ownerDocument.createTextNode(line));
  });
}
