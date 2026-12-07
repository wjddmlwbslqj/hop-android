import type { CommandRegistry } from '@/upstream/commands';
import type { EventBus } from '@/upstream/core';
import { defaultShortcuts } from '../../command/shortcut-map';
import { isDocxFileName } from '../../core/docx';
import { t } from '../../hop-i18n';
import { applyCommandFlavor } from './command-labels';
import {
  type DocumentFlavor,
  markHwpOnlyMenuParts,
  relabelForFlavor,
  syncMenuShortcutHints,
} from './flavor-dom';
import { WORD_HEADER_FOOTER_KEYS } from './word-labels';
import { applyShortcutFlavor } from './word-shortcuts';

export type { DocumentFlavor } from './flavor-dom';
export type ActiveDocumentFormat = 'hwp' | 'hwpx' | 'docx';

/** Event carrying the active document format, or null when no document is open. */
export const DOCUMENT_FORMAT_CHANGED = 'document-format-changed';

export function flavorForFormat(format: ActiveDocumentFormat | null): DocumentFlavor {
  return format === 'docx' ? 'word' : 'hangul';
}

export interface DocumentFlavorDeps {
  registry?: CommandRegistry;
  root?: ParentNode;
}

/**
 * Switches the shared editor chrome between Hangul and Word conventions:
 * labels, HWP-only commands (via `data-doc-flavor` CSS), shortcuts and hints.
 */
export function applyDocumentFlavor(flavor: DocumentFlavor, deps: DocumentFlavorDeps = {}): void {
  const root = deps.root ?? document;
  document.documentElement.dataset.docFlavor = flavor;
  relabelForFlavor(root, flavor);
  applyShortcutFlavor(defaultShortcuts, flavor);
  if (deps.registry) applyCommandFlavor(deps.registry, flavor);
  syncMenuShortcutHints(root, flavor);
}

interface FormatSource {
  fileName: string;
  getSourceFormat(): string;
  getActiveDocumentMeta?(): { format: ActiveDocumentFormat };
}

/** The user-facing format: the engine reports converted DOCX as HWPX. */
export function resolveActiveDocumentFormat(bridge: FormatSource): ActiveDocumentFormat {
  const meta = bridge.getActiveDocumentMeta?.();
  if (meta) return meta.format;
  if (isDocxFileName(bridge.fileName)) return 'docx';
  return bridge.getSourceFormat() === 'hwpx' ? 'hwpx' : 'hwp';
}

function normalizeFormat(value: unknown): ActiveDocumentFormat | null {
  return value === 'hwp' || value === 'hwpx' || value === 'docx' ? value : null;
}

export interface MountDocumentFlavorOptions {
  eventBus: EventBus;
  registry: CommandRegistry;
  resolveFormat: () => ActiveDocumentFormat;
}

export function mountDocumentFlavor(options: MountDocumentFlavorOptions): void {
  const { eventBus, registry, resolveFormat } = options;
  markHwpOnlyMenuParts(document);
  const badge = createFormatBadge();
  let flavor: DocumentFlavor = 'hangul';
  const update = (format: ActiveDocumentFormat | null): void => {
    flavor = flavorForFormat(format);
    applyDocumentFlavor(flavor, { registry });
    updateFormatBadge(badge, format);
  };

  eventBus.on(DOCUMENT_FORMAT_CHANGED, (format) => update(normalizeFormat(format)));
  eventBus.on('tab-activated', (entry) => update(normalizeFormat((entry as { format?: unknown })?.format)));
  eventBus.on('desktop-document-saved', () => update(resolveFormat()));
  eventBus.on('headerFooterModeChanged', (mode) => {
    // main.ts writes the Hangul label first; overwrite it afterwards in Word mode.
    queueMicrotask(() => {
      if (flavor !== 'word' || (mode !== 'header' && mode !== 'footer')) return;
      const label = document.querySelector<HTMLElement>('.tb-hf-label');
      if (label) label.textContent = t(WORD_HEADER_FOOTER_KEYS[mode]);
    });
  });
}

function createFormatBadge(): HTMLElement | null {
  const anchor = document.getElementById('sb-mode');
  if (!anchor) return null;
  const badge = document.createElement('span');
  badge.id = 'sb-doc-format';
  badge.className = 'stb-item stb-doc-format';
  badge.hidden = true;
  anchor.insertAdjacentElement('afterend', badge);
  return badge;
}

function updateFormatBadge(badge: HTMLElement | null, format: ActiveDocumentFormat | null): void {
  if (!badge) return;
  badge.hidden = format === null;
  badge.dataset.format = format ?? '';
  const label = format ? format.toUpperCase() : '';
  badge.textContent = label;
  badge.title = format ? t('hop.docFormat.badgeTitle', { format: label }) : '';
}
