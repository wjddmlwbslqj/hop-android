/**
 * Shared fixtures of the Tell Me unit tests (never imported by product code): the PRODUCTION command registry,
 * built by the real `createCommandRuntime` with inert dependencies, and the production providers with no host mounted.
 * Using the real registry is what makes the "registry mirror" tests meaningful: an id that is renamed or removed there
 * breaks the allowlist / suggestion tests here.
 */
import type { CommandRegistry } from '@/upstream/commands';
import { t } from '../../hop-i18n';
import type { AppMode } from '../bridges/app-mode';
import { createCommandRuntime } from '../command-runtime';
import {
  adaptRegistryEntry,
  entriesForMode,
  isOfferedInMode,
  isWorkspaceMode,
  providerEntry,
  type ActionProbe,
  type ModeActionProvider,
  type PaletteEntry,
} from './tell-me-modes';
import { createModeProviders } from './tell-me-providers';

let cachedRegistry: CommandRegistry | null = null;

export function productionRegistry(): CommandRegistry {
  if (!cachedRegistry) {
    const runtime = createCommandRuntime({
      wasm: {
        pageCount: 0,
        hasTableTransposeClipboard: () => false,
        getShowControlCodes: () => false,
        getShowParagraphMarks: () => false,
        getSourceFormat: () => 'hwp',
      },
      eventBus: { emit: () => undefined, on: () => () => undefined },
      documentState: { isDirty: () => false },
      getInputHandler: () => null,
      getCanvasView: () => null,
      setStatusMessage: () => undefined,
    } as never);
    cachedRegistry = runtime.registry;
  }
  return cachedRegistry;
}

export function productionProviders(emit: (event: string, payload: unknown) => void = () => undefined): ModeActionProvider[] {
  return createModeProviders({ getSheetHost: () => null, getSlideHost: () => null, emit });
}

export const ALL_MET: ActionProbe = () => true;
export const NONE_MET: ActionProbe = () => false;

/** Every registry command as the palette of `mode` would list it (the current locale's labels). */
export function registryEntriesFor(mode: AppMode): PaletteEntry[] {
  const registry = productionRegistry();
  const entries: PaletteEntry[] = [];
  for (const id of registry.getAllIds()) {
    if (id === 'tools:tell-me' || !isOfferedInMode(mode, id)) continue;
    const def = registry.get(id);
    if (!def) continue;
    const entry = adaptRegistryEntry(mode, { id, label: def.label, shortcut: def.shortcutLabel, enabled: true }, t);
    if (entry) entries.push(entry);
  }
  return entries;
}

export function providerEntriesFor(mode: AppMode, probe: ActionProbe = ALL_MET): PaletteEntry[] {
  if (!isWorkspaceMode(mode)) return [];
  const provider = productionProviders().find((candidate) => candidate.mode === mode);
  return provider ? provider.listActions().map((def) => providerEntry(def, probe, t)) : [];
}

/** The complete row list of `mode`, as `mountTellMe` assembles it. */
export function paletteEntriesFor(mode: AppMode, probe: ActionProbe = ALL_MET): PaletteEntry[] {
  return entriesForMode(mode, registryEntriesFor(mode), providerEntriesFor(mode, probe));
}
