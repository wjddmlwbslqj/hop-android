import type { CommandDef, CommandDispatcher, CommandRegistry, EditorContext } from '@/upstream/commands';
import type { EventBus } from '@/upstream/core';
import { t } from '../../hop-i18n';
import {
  TELL_ME_SUGGESTED_IDS,
  keywordsForCommand,
  loadRecentTellMeIds,
  rankTellMeMatches,
  recordRecentTellMeId,
  type TellMeEntry,
} from './tell-me-model';

export const TELL_ME_OPEN_EVENT = 'hop-tell-me-open';

export const tellMeCommand: CommandDef = {
  id: 'tools:tell-me',
  label: t('hop.tellMe.commandLabel'),
  shortcutLabel: 'Ctrl+K',
  execute(services) {
    services.eventBus.emit(TELL_ME_OPEN_EVENT);
  },
};

export interface TellMeOptions {
  registry: CommandRegistry;
  dispatcher: CommandDispatcher;
  eventBus: EventBus;
  getContext: () => EditorContext;
}

export interface TellMeController {
  isOpen(): boolean;
  open(): void;
  close(): void;
  destroy(): void;
}

export function mountTellMe(options: TellMeOptions): TellMeController {
  const { registry, dispatcher, eventBus, getContext } = options;
  let backdropEl: HTMLElement | null = null;
  let activeIndex = 0;

  const collectEntries = (): { available: TellMeEntry[]; byId: Map<string, TellMeEntry & { enabled: boolean }> } => {
    const ctx = getContext();
    const available: TellMeEntry[] = [];
    const byId = new Map<string, TellMeEntry & { enabled: boolean }>();

    for (const id of registry.getAllIds()) {
      if (id === 'tools:tell-me') continue;
      const def = registry.get(id);
      if (!def) continue;
      const enabled = def.canExecute ? def.canExecute(ctx) : true;
      const entry: TellMeEntry & { enabled: boolean } = {
        id,
        label: def.label,
        category: id.split(':')[0] ?? 'general',
        keywords: keywordsForCommand(id, def.label, def.shortcutLabel),
        shortcut: def.shortcutLabel,
        enabled,
      };
      byId.set(id, entry);
      if (enabled) available.push(entry);
    }
    return { available, byId };
  };

  const close = () => {
    if (!backdropEl) return;
    backdropEl.remove();
    backdropEl = null;
  };

  const runEntry = (entry: TellMeEntry) => {
    recordRecentTellMeId(entry.id);
    close();
    dispatcher.dispatch(entry.id);
  };

  const open = () => {
    close();
    const { available, byId } = collectEntries();

    const backdrop = document.createElement('div');
    backdrop.id = 'hop-tell-me-backdrop';
    backdrop.className = 'hop-tm-backdrop';
    backdrop.addEventListener('click', (e) => {
      if (e.target === backdrop) close();
    });

    const dialog = document.createElement('div');
    dialog.id = 'hop-tell-me-dialog';
    dialog.className = 'hop-tm-dialog';
    dialog.setAttribute('role', 'dialog');
    dialog.setAttribute('aria-modal', 'true');
    dialog.setAttribute('aria-label', t('hop.tellMe.title'));

    const searchRow = document.createElement('div');
    searchRow.className = 'hop-tm-search-row';
    const icon = document.createElement('span');
    icon.className = 'hop-tm-icon';
    icon.textContent = '🔍';
    const input = document.createElement('input');
    input.id = 'hop-tell-me-input';
    input.type = 'search';
    input.className = 'hop-tm-input';
    input.placeholder = t('hop.tellMe.placeholder');
    input.setAttribute('aria-label', t('hop.tellMe.placeholder'));
    searchRow.append(icon, input);

    const results = document.createElement('div');
    results.id = 'hop-tell-me-results';
    results.className = 'hop-tm-results';

    let visibleEntries: TellMeEntry[] = [];

    const appendSection = (headingText: string, items: TellMeEntry[], rowButtons: HTMLButtonElement[]) => {
      if (items.length === 0) return;
      const heading = document.createElement('div');
      heading.className = 'hop-tm-section';
      heading.textContent = headingText;
      results.appendChild(heading);

      for (const item of items) {
        const idx = visibleEntries.length;
        visibleEntries.push(item);
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = `hop-tm-item${idx === activeIndex ? ' is-selected' : ''}`;
        btn.dataset.cmdId = item.id;

        const left = document.createElement('span');
        left.className = 'hop-tm-item-label';
        left.textContent = item.label;

        const right = document.createElement('span');
        right.className = 'hop-tm-item-meta';
        right.textContent = item.shortcut ? item.shortcut : item.id;

        btn.append(left, right);
        btn.addEventListener('click', () => runEntry(item));
        results.appendChild(btn);
        rowButtons.push(btn);
      }
    };

    const renderList = () => {
      results.replaceChildren();
      visibleEntries = [];
      const rowButtons: HTMLButtonElement[] = [];
      const q = input.value.trim();

      if (q) {
        const matches = rankTellMeMatches(q, available).slice(0, 24);
        if (activeIndex >= matches.length) activeIndex = 0;
        if (matches.length === 0) {
          const empty = document.createElement('div');
          empty.className = 'hop-tm-empty';
          empty.textContent = t('hop.tellMe.noResults');
          results.appendChild(empty);
          return;
        }
        appendSection(t('hop.tellMe.results'), matches, rowButtons);
      } else {
        const recentEntries = loadRecentTellMeIds()
          .map((id) => byId.get(id))
          .filter((e): e is TellMeEntry & { enabled: boolean } => Boolean(e?.enabled));
        const recentSet = new Set(recentEntries.map((e) => e.id));
        const suggestedEntries = TELL_ME_SUGGESTED_IDS
          .filter((id) => !recentSet.has(id))
          .map((id) => byId.get(id))
          .filter((e): e is TellMeEntry & { enabled: boolean } => Boolean(e?.enabled));

        const total = recentEntries.length + suggestedEntries.length;
        if (activeIndex >= total) activeIndex = 0;
        appendSection(t('hop.tellMe.recent'), recentEntries, rowButtons);
        appendSection(t('hop.tellMe.suggested'), suggestedEntries, rowButtons);
      }
    };

    const syncHighlight = () => {
      const buttons = results.querySelectorAll<HTMLButtonElement>('.hop-tm-item');
      buttons.forEach((b, idx) => b.classList.toggle('is-selected', idx === activeIndex));
      buttons[activeIndex]?.scrollIntoView?.({ block: 'nearest' });
    };

    input.addEventListener('input', () => {
      activeIndex = 0;
      renderList();
    });

    dialog.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') {
        e.preventDefault();
        close();
      } else if (e.key === 'ArrowDown') {
        e.preventDefault();
        if (visibleEntries.length > 0) {
          activeIndex = (activeIndex + 1) % visibleEntries.length;
          syncHighlight();
        }
      } else if (e.key === 'ArrowUp') {
        e.preventDefault();
        if (visibleEntries.length > 0) {
          activeIndex = (activeIndex - 1 + visibleEntries.length) % visibleEntries.length;
          syncHighlight();
        }
      } else if (e.key === 'Enter') {
        const chosen = visibleEntries[activeIndex];
        if (chosen) {
          e.preventDefault();
          runEntry(chosen);
        }
      }
    });

    renderList();
    dialog.append(searchRow, results);
    backdrop.appendChild(dialog);
    backdropEl = backdrop;
    document.body.appendChild(backdrop);
    input.focus();
  };

  const unsub = eventBus.on(TELL_ME_OPEN_EVENT, open);

  return {
    isOpen: () => backdropEl !== null,
    open,
    close,
    destroy() {
      unsub?.();
      close();
    },
  };
}
