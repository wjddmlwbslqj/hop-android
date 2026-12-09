/**
 * `tools:doc-to-deck` ("Create slides from document"): the command, its mount point and a headless
 * entry point.
 *
 * The command only emits an event (the same pattern as word count); `mountDocToDeck` listens, reads the
 * open document through the thin wasm-facing collector and opens the dialog. The deck itself reaches the
 * slides workspace through `hub.send('deck.open', ...)`, so this module never imports the slides host.
 */
import type { CommandDef } from '@/upstream/commands';
import type { EventBus } from '@/upstream/core';
import { showToast } from '@/upstream/ui';
import { t } from '../../hop-i18n';
import { isDocumentMode } from '../bridges/app-mode';
import {
  collectDocOutlineSource, type DocOutlineAsyncOptions, type DocOutlineSource, type DocOutlineWasmLike,
} from '../bridges/doc-outline-source';
import { workspaceTransferHub, type WorkspaceTransferHub } from '../workspace-transfer';
import { openDocToDeckDialog, type DocToDeckDialogHandle } from './doc-to-deck-dialog';
import { deckLanguage, docToDeckLabels, handOverText } from './doc-to-deck-labels';
import { createDeckFromDocument, type CreateDeckResult } from './doc-to-deck-model';
import type { DocToDeckOptions } from './doc-to-deck-options';
import { loadDocToDeckPrefs, saveDocToDeckPrefs, type PrefsStorage } from './doc-to-deck-prefs';
import { sendDeckToSlides, type DeckHandOver } from './doc-to-deck-send';

export const DOC_TO_DECK_OPEN_EVENT = 'hop-doc-to-deck-open';

export const docToDeckCommand: CommandDef = {
  id: 'tools:doc-to-deck',
  label: t('hop.docToDeck.command'),
  canExecute: (ctx) => ctx.hasDocument && isDocumentMode(),
  execute(services) {
    services.eventBus.emit(DOC_TO_DECK_OPEN_EVENT);
  },
};

/** The engine bridge as far as this feature needs it. */
export type DocToDeckWasm = DocOutlineWasmLike & { fileName?: string };

export interface DocToDeckMountOptions {
  eventBus: EventBus;
  /** Lazy: the bridge exists before a document is loaded. */
  getWasm(): DocToDeckWasm | null | undefined;
  hub?: Pick<WorkspaceTransferHub, 'send'>;
  notify?(message: string): void;
  storage?: PrefsStorage | null;
}

export interface DocToDeckController {
  open(): DocToDeckDialogHandle | null;
  close(): void;
  destroy(): void;
}

function defaultStorage(): PrefsStorage | null {
  try {
    return globalThis.localStorage ?? null;
  } catch {
    return null;
  }
}

export function mountDocToDeck(options: DocToDeckMountOptions): DocToDeckController {
  const hub = options.hub ?? workspaceTransferHub;
  const notify = options.notify ?? ((message: string) => showToast({ message }));
  const storage = options.storage === undefined ? defaultStorage() : options.storage;
  let active: DocToDeckDialogHandle | null = null;

  const close = (): void => {
    active?.close();
    active = null;
  };

  const open = (): DocToDeckDialogHandle | null => {
    close();
    const wasm = options.getWasm();
    if (!wasm || (wasm.pageCount || 0) === 0) {
      notify(t('hop.docToDeck.noDocument'));
      return null;
    }
    const handle = openDocToDeckDialog({
      fileName: wasm.fileName ?? '',
      hub,
      notify,
      initialOptions: loadDocToDeckPrefs(storage),
      onOptionsChange: (changed) => saveDocToDeckPrefs(storage, changed),
      collect: (control) => collectDocOutlineSource(wasm, control),
    });
    active = handle;
    void handle.closed.then(() => {
      if (active === handle) active = null;
    });
    return handle;
  };

  const unsubs = [
    options.eventBus.on(DOC_TO_DECK_OPEN_EVENT, open),
    options.eventBus.on('document-swapped', close),
    options.eventBus.on('tab-activated', close),
  ];
  return {
    open,
    close,
    destroy() {
      close();
      for (const unsub of unsubs) unsub?.();
    },
  };
}

export interface ConvertDocumentDeps {
  wasm: DocToDeckWasm;
  hub?: Pick<WorkspaceTransferHub, 'send'>;
  lang?: 'ko' | 'en';
  collect?: DocOutlineAsyncOptions;
}

export interface ConvertDocumentResult {
  source: DocOutlineSource;
  result: CreateDeckResult;
  handOver: DeckHandOver;
  /** Toast text the dialog would show for this outcome. */
  message: string;
}

/**
 * The whole flow without a dialog (Tell Me, scripts, tests): read the open document, build the deck with
 * `options` and send it to the slides workspace.
 */
export async function convertDocumentToSlides(
  deps: ConvertDocumentDeps,
  options: Partial<DocToDeckOptions> = {},
): Promise<ConvertDocumentResult> {
  const source = await collectDocOutlineSource(deps.wasm, deps.collect);
  const result = createDeckFromDocument(
    { source, fileName: deps.wasm.fileName ?? '', lang: deps.lang ?? deckLanguage(), labels: docToDeckLabels() },
    options,
  );
  const handOver = await sendDeckToSlides(deps.hub ?? workspaceTransferHub, result);
  return { source, result, handOver, message: handOverText(handOver) };
}
