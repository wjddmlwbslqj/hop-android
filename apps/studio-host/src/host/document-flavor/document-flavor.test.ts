import { afterEach, describe, expect, it, vi } from 'vitest';
import studioHtml from '../../../index.html?raw';
import type { CommandDef } from '@/upstream/commands';
import {
  CommandRegistry,
  formatCommands,
  insertCommands,
  pageCommands,
  tableCommands,
  toolCommands,
  viewCommands,
} from '@/upstream/commands';
import { upstreamKoCatalog } from '@/upstream/i18n';
import hopKo from '../../hop-i18n/locales/ko';
import hopEn from '../../hop-i18n/locales/en';
import { defaultShortcuts, matchShortcut } from '../../command/shortcut-map';
import { editCommands } from '../../command/commands/edit';
import { fileCommands, savedStatus } from '../../command/commands/file';
import { resetDesktopPlatformOverride } from '../../core/platform';
import { t } from '../../hop-i18n';
import { applyCommandFlavor, wordCommandLabelKeys } from './command-labels';
import { markHwpOnlyMenuParts, WORD_HIDDEN_COMMANDS } from './flavor-dom';
import { flavorForFormat, resolveActiveDocumentFormat } from './index';
import { WORD_HEADER_FOOTER_KEYS, WORD_LABEL_KEYS } from './word-labels';
import { applyShortcutFlavor, WORD_SHORTCUT_LABELS, WORD_SHORTCUTS } from './word-shortcuts';

// Vitest strips CSS module contents (even `?raw`), so read the stylesheet from disk.
// The studio tsconfig has no Node types; reach node:fs through the runtime.
const { readFileSync } = (globalThis as unknown as {
  process: { getBuiltinModule(id: 'node:fs'): { readFileSync(path: URL, encoding: 'utf8'): string } };
}).process.getBuiltinModule('node:fs');
const flavorCss = readFileSync(new URL('../../styles/document-flavor.css', import.meta.url), 'utf8');

const productionCommandIds = new Set([
  ...fileCommands, ...editCommands, ...viewCommands, ...formatCommands,
  ...insertCommands, ...tableCommands, ...pageCommands, ...toolCommands,
].map(({ id }) => id));

describe('Word label map', () => {
  const wordKeys = [...Object.values(WORD_LABEL_KEYS), ...Object.values(WORD_HEADER_FOOTER_KEYS)];

  it('points every Word label at a hop.word key present in ko and en', () => {
    for (const key of wordKeys) {
      expect(key.startsWith('hop.word.'), key).toBe(true);
      expect(hopKo[key as keyof typeof hopKo], `ko ${key}`).toBeTruthy();
      expect(hopEn[key as keyof typeof hopEn], `en ${key}`).toBeTruthy();
    }
  });

  it('only maps Hangul keys that exist in the catalog', () => {
    const catalog = { ...upstreamKoCatalog, ...hopKo } as Record<string, string>;
    for (const key of Object.keys(WORD_LABEL_KEYS)) {
      expect(catalog[key], key).toBeTruthy();
    }
  });

  it('derives registry relabels only for real command ids', () => {
    for (const id of wordCommandLabelKeys().keys()) {
      expect(productionCommandIds.has(id), id).toBe(true);
    }
  });
});

describe('Word shortcuts', () => {
  afterEach(() => {
    applyShortcutFlavor(defaultShortcuts, 'hangul');
    delete (globalThis as { navigator?: Navigator }).navigator;
    resetDesktopPlatformOverride();
  });

  it('swaps Word bindings in and restores the Hangul table exactly', () => {
    installNavigator({ platform: 'Win32', userAgent: 'Windows NT 10.0' });
    const original = defaultShortcuts.slice();
    expect(match({ key: 'e', code: 'KeyE', ctrlKey: true })).toBe('edit:delete');

    applyShortcutFlavor(defaultShortcuts, 'word');
    applyShortcutFlavor(defaultShortcuts, 'word');

    expect(match({ key: 'e', code: 'KeyE', ctrlKey: true })).toBe('format:align-center');
    expect(match({ key: 'ㄷ', code: 'KeyE', ctrlKey: true })).toBe('format:align-center');
    expect(match({ key: 'l', code: 'KeyL', ctrlKey: true })).toBe('format:align-left');
    expect(match({ key: 'r', code: 'KeyR', ctrlKey: true })).toBe('format:align-right');
    expect(match({ key: 'j', code: 'KeyJ', ctrlKey: true })).toBe('format:align-justify');
    expect(match({ key: 'd', code: 'KeyD', ctrlKey: true })).toBe('format:char-shape');
    expect(match({ key: 'h', code: 'KeyH', ctrlKey: true })).toBe('edit:find-replace');
    expect(match({ key: 'g', code: 'KeyG', ctrlKey: true })).toBe('edit:goto');
    expect(match({ key: 'k', code: 'KeyK', ctrlKey: true })).toBe('insert:hyperlink');
    expect(match({ key: 'Enter', ctrlKey: true })).toBe('page:break');
    expect(match({ key: '*', code: 'Digit8', ctrlKey: true, shiftKey: true })).toBe('view:para-mark');
    expect(match({ key: 'l', code: 'KeyL', altKey: true })).toBeNull();
    expect(match({ key: 'F7' })).toBeNull();
    expect(match({ key: 's', ctrlKey: true })).toBe('file:save');
    expect(match({ key: 'b', ctrlKey: true })).toBe('format:bold');

    applyShortcutFlavor(defaultShortcuts, 'hangul');

    expect(defaultShortcuts).toHaveLength(original.length);
    defaultShortcuts.forEach((entry, index) => expect(entry).toBe(original[index]));
    expect(match({ key: 'e', code: 'KeyE', ctrlKey: true })).toBe('edit:delete');
    expect(match({ key: 'l', altKey: true })).toBe('format:char-shape');
  });

  it('labels every Word binding and targets real commands', () => {
    for (const [, commandId] of WORD_SHORTCUTS) {
      expect(productionCommandIds.has(commandId), commandId).toBe(true);
      expect(WORD_SHORTCUT_LABELS[commandId], commandId).toBeTruthy();
    }
    expect(WORD_SHORTCUT_LABELS['format:align-center']).toBe('Ctrl+E');
    expect(WORD_SHORTCUT_LABELS['page:break']).toBe('Ctrl+Enter');
    expect(WORD_SHORTCUT_LABELS['view:para-mark']).toBe('Ctrl+Shift+8');
    expect(WORD_SHORTCUT_LABELS['edit:delete']).toBe('');
  });
});

describe('HWP-only commands in Word mode', () => {
  it('hides exactly the listed commands in CSS and each exists in the studio markup', () => {
    const cssCommands = [...flavorCss.matchAll(/\[data-cmd="([^"]+)"\]/g)].map((m) => m[1]);
    expect(new Set(cssCommands)).toEqual(new Set(WORD_HIDDEN_COMMANDS));
    for (const id of WORD_HIDDEN_COMMANDS) {
      expect(studioHtml.includes(`data-cmd="${id}"`), id).toBe(true);
    }
    expect(flavorCss).toContain(':root[data-doc-flavor="word"] [data-hwp-only]');
  });

  it('marks template submenus and the separators that would dangle', () => {
    const panel = fakeMenu([
      sub('template'), sep('a'), item('page:apply-hf-template'), sep('b'), item('page:header-create'),
    ]);
    const nested = fakeMenu([
      item('table:cell-merge'), sep('c'), item('table:block-sum'), item('table:block-avg'),
      sep('d'), item('table:cell-split'), sep('e'), item('view:grid-settings'),
    ]);
    markHwpOnlyMenuParts(fakeRoot([...panel.children, ...nested.children]));

    expect(hwpOnly(panel, ['template', 'a', 'b'])).toEqual([true, true, true]);
    expect(hwpOnly(nested, ['c', 'd', 'e'])).toEqual([true, false, true]);
    expect(nested.children[5].hasAttribute('data-hwp-only')).toBe(false);
  });
});

describe('Registry relabels', () => {
  it('registers Word copies and restores the original definitions', () => {
    const registry = new CommandRegistry();
    const findReplace: CommandDef = {
      id: 'edit:find-replace', label: t('command.edit.findReplace.label'), shortcutLabel: 'Ctrl+F2', execute: vi.fn(),
    };
    const del: CommandDef = { id: 'edit:delete', label: t('command.edit.delete.label'), shortcutLabel: 'Ctrl+E', execute: vi.fn() };
    registry.registerAll([findReplace, del]);

    applyCommandFlavor(registry, 'word');
    expect(registry.get('edit:find-replace')).toMatchObject({ label: t('hop.word.replace'), shortcutLabel: 'Ctrl+H' });
    expect(registry.get('edit:delete')?.shortcutLabel).toBeUndefined();

    applyCommandFlavor(registry, 'hangul');
    expect(registry.get('edit:find-replace')).toBe(findReplace);
    expect(registry.get('edit:delete')).toBe(del);
  });
});

describe('format resolution', () => {
  it('maps DOCX to the Word flavor and everything else to Hangul', () => {
    expect(flavorForFormat('docx')).toBe('word');
    expect(flavorForFormat('hwpx')).toBe('hangul');
    expect(flavorForFormat(null)).toBe('hangul');
  });

  it('prefers desktop metadata and falls back to the file name for converted DOCX', () => {
    expect(resolveActiveDocumentFormat({
      fileName: 'a.hwp', getSourceFormat: () => 'hwp', getActiveDocumentMeta: () => ({ format: 'docx' }),
    })).toBe('docx');
    expect(resolveActiveDocumentFormat({ fileName: 'memo.DOCX', getSourceFormat: () => 'hwpx' })).toBe('docx');
    expect(resolveActiveDocumentFormat({ fileName: 'memo.hwpx', getSourceFormat: () => 'hwpx' })).toBe('hwpx');
    expect(resolveActiveDocumentFormat({ fileName: '', getSourceFormat: () => 'hwp' })).toBe('hwp');
  });

  it('reports DOCX save simplifications in the status message', () => {
    expect(savedStatus({ format: 'docx', warnings: ['DOCX_A', 'DOCX_B'] })).toContain('DOCX_A, DOCX_B');
    expect(savedStatus({ format: 'docx', warnings: [] })).toBe(t('hop.status.saved'));
    expect(savedStatus({ format: 'hwp', warnings: ['ignored'] })).toBe(t('hop.status.saved'));
  });
});

function match(overrides: Partial<KeyboardEvent>): string | null {
  return matchShortcut({
    key: '', code: '', ctrlKey: false, metaKey: false, shiftKey: false, altKey: false, ...overrides,
  } as KeyboardEvent, defaultShortcuts);
}

function installNavigator(value: Pick<Navigator, 'platform' | 'userAgent'>): void {
  Object.defineProperty(globalThis, 'navigator', { value, configurable: true });
}

interface FakeNode {
  name: string;
  classes: Set<string>;
  dataset: Record<string, string>;
  attrs: Map<string, string>;
  parentElement: FakeNode | null;
  children: FakeNode[];
  panel?: FakeNode;
  hasAttribute(name: string): boolean;
  setAttribute(name: string, value: string): void;
  closest(selector: string): FakeNode | null;
  classList: { contains(name: string): boolean };
}

function node(name: string, classes: string[], cmd?: string): FakeNode {
  const self: FakeNode = {
    name,
    classes: new Set(classes),
    dataset: cmd ? { cmd } : {},
    attrs: new Map(),
    parentElement: null,
    children: [],
    hasAttribute: (attr) => self.attrs.has(attr),
    setAttribute: (attr, value) => { self.attrs.set(attr, value); },
    closest: (selector) => (selector === '.md-sub' && self.classes.has('md-sub') ? self : self.parentElement?.closest(selector) ?? null),
    classList: { contains: (cls) => self.classes.has(cls) },
  };
  return self;
}

const item = (cmd: string) => node(cmd, ['md-item'], cmd);
const sep = (name: string) => node(name, ['md-sep']);
function sub(name: string): FakeNode {
  const container = node(name, ['md-sub']);
  const panel = node(`${name}-panel`, ['md-sub-panel', 'md-hf-template-panel']);
  panel.parentElement = container;
  container.panel = panel;
  return container;
}

function fakeMenu(children: FakeNode[]): FakeNode {
  const menu = node('menu', ['menu-dropdown']);
  menu.children = children;
  for (const child of children) child.parentElement = menu;
  return menu;
}

function fakeRoot(nodes: FakeNode[]): ParentNode {
  const all = nodes.flatMap((n) => (n.panel ? [n, n.panel] : [n]));
  return {
    querySelectorAll: (selector: string) => all.filter((n) => n.classes.has(selector.slice(1))),
  } as unknown as ParentNode;
}

function hwpOnly(menu: FakeNode, names: string[]): boolean[] {
  return names.map((name) => menu.children.find((n) => n.name === name)!.hasAttribute('data-hwp-only'));
}
