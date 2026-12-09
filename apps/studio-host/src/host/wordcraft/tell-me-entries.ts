/**
 * The rows one opening of the palette can show: the command registry as the mode offers it, plus the rows of the
 * mode's provider. Reads the live editor context and host state, so it runs once per opening.
 */
import type { CommandRegistry, EditorContext } from '@/upstream/commands';
import { t } from '../../hop-i18n';
import type { AppMode } from '../bridges/app-mode';
import {
  adaptRegistryEntry,
  entriesForMode,
  isOfferedInMode,
  isWorkspaceMode,
  providerEntry,
  type ModeActionProvider,
  type PaletteEntry,
} from './tell-me-modes';

export interface EntrySources {
  registry: CommandRegistry;
  getContext: () => EditorContext;
  providers: readonly ModeActionProvider[];
}

export interface CollectedEntries {
  entries: PaletteEntry[];
  /** executes the `source: 'provider'` rows; undefined in the document */
  provider: ModeActionProvider | undefined;
}

export function collectPaletteEntries(sources: EntrySources, mode: AppMode): CollectedEntries {
  const { registry } = sources;
  const ctx = sources.getContext();
  const registryEntries: PaletteEntry[] = [];
  for (const id of registry.getAllIds()) {
    if (id === 'tools:tell-me' || !isOfferedInMode(mode, id)) continue;
    const def = registry.get(id);
    if (!def) continue;
    const enabled = def.canExecute ? def.canExecute(ctx) : true;
    const entry = adaptRegistryEntry(mode, { id, label: def.label, shortcut: def.shortcutLabel, enabled }, t);
    if (entry) registryEntries.push(entry);
  }
  const provider = isWorkspaceMode(mode) ? sources.providers.find((candidate) => candidate.mode === mode) : undefined;
  const probe = provider?.createProbe();
  const providerEntries = provider && probe ? provider.listActions().map((def) => providerEntry(def, probe, t)) : [];
  return { entries: entriesForMode(mode, registryEntries, providerEntries), provider };
}
