import type { CommandDef, CommandRegistry } from '@/upstream/commands';
import { t } from '../../hop-i18n';
import type { DocumentFlavor } from './flavor-dom';
import { WORD_LABEL_KEYS } from './word-labels';
import { WORD_SHORTCUT_LABELS } from './word-shortcuts';

const COMMAND_LABEL_KEY = /^command\.([a-z]+)\.([A-Za-z]+)\.(label|registryLabel)$/;

/**
 * Command ids whose registry label has a Word wording, derived from the label
 * catalog key (`command.edit.findReplace.label` -> `edit:find-replace`).
 */
export function wordCommandLabelKeys(): Map<string, string> {
  const result = new Map<string, string>();
  for (const key of Object.keys(WORD_LABEL_KEYS)) {
    const match = COMMAND_LABEL_KEY.exec(key);
    if (!match) continue;
    const id = `${match[1]}:${match[2].replace(/[A-Z]/g, (c) => `-${c.toLowerCase()}`)}`;
    result.set(id, key);
  }
  return result;
}

const originals = new Map<string, CommandDef>();

/**
 * Context menus and the command palette read labels from the registry, so Word
 * mode registers relabeled copies and Hangul mode puts the originals back.
 */
export function applyCommandFlavor(registry: CommandRegistry, flavor: DocumentFlavor): void {
  if (flavor === 'hangul') {
    for (const def of originals.values()) registry.register(def);
    originals.clear();
    return;
  }
  const labelKeys = wordCommandLabelKeys();
  const ids = new Set([...labelKeys.keys(), ...Object.keys(WORD_SHORTCUT_LABELS)]);
  for (const id of ids) {
    const original = originals.get(id) ?? registry.get(id);
    if (!original) continue;
    originals.set(id, original);
    registry.register(wordCommand(original, labelKeys.get(id)));
  }
}

function wordCommand(original: CommandDef, labelKey: string | undefined): CommandDef {
  const wordLabelKey = labelKey ? WORD_LABEL_KEYS[labelKey] : undefined;
  // Only relabel when the registry still carries the catalog text for that key.
  const label = wordLabelKey && original.label === t(labelKey!) ? t(wordLabelKey) : original.label;
  const shortcut = WORD_SHORTCUT_LABELS[original.id];
  const shortcutLabel = shortcut === undefined ? original.shortcutLabel : shortcut || undefined;
  return { ...original, label, shortcutLabel };
}
