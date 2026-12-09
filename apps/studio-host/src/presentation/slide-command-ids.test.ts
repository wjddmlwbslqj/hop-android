import { describe, expect, it, vi } from 'vitest';
import type { CommandServices, EditorContext } from '@/upstream/commands';
import { setLocale } from '@/upstream/i18n';
import { t } from '../hop-i18n';
import {
  SLIDE_COMMANDS,
  SLIDE_COMMAND_EVENT,
  SLIDE_COMMAND_IDS,
  isSlideCommandId,
  runSlideCommand,
  slideCommandSpec,
} from './slide-command-ids';
import { slideWorkspaceCommands } from './slide-tool-commands';

describe('slide command ids', () => {
  it('are unique, namespaced and map to unique host commands', () => {
    expect(new Set(SLIDE_COMMAND_IDS).size).toBe(SLIDE_COMMAND_IDS.length);
    for (const id of SLIDE_COMMAND_IDS) expect(id).toMatch(/^slide:[a-z-]+$/);
    const hosts = SLIDE_COMMANDS.map((c) => c.host);
    expect(new Set(hosts).size).toBe(hosts.length);
  });

  it('have a label in both languages (no key falls back to itself)', () => {
    for (const lang of ['ko', 'en'] as const) {
      setLocale(lang);
      for (const { id, labelKey } of SLIDE_COMMANDS) {
        const label = t(labelKey);
        expect(label, `${lang} ${id}`).not.toBe(labelKey);
        expect(label.trim().length, `${lang} ${id}`).toBeGreaterThan(0);
      }
    }
  });

  it('recognizes only registered ids', () => {
    expect(isSlideCommandId('slide:find')).toBe(true);
    expect(isSlideCommandId('slide:replace')).toBe(true);
    expect(isSlideCommandId('slide:outline')).toBe(true);
    expect(isSlideCommandId('sheet:find')).toBe(false);
    expect(isSlideCommandId('edit:find')).toBe(false);
    expect(isSlideCommandId('slide:nope')).toBe(false);
    expect(isSlideCommandId(undefined)).toBe(false);
    expect(isSlideCommandId('__proto__')).toBe(false);
  });
});

describe('runSlideCommand', () => {
  it('resolves the id to the host command', () => {
    const runCommand = vi.fn((_id: string) => true);
    expect(runSlideCommand({ runCommand }, 'slide:find')).toBe(true);
    expect(runSlideCommand({ runCommand }, 'slide:replace')).toBe(true);
    expect(runSlideCommand({ runCommand }, 'slide:outline')).toBe(true);
    expect(runCommand.mock.calls.map((c) => c[0])).toEqual(['edit.find', 'edit.replace', 'view.outline']);
  });

  it('returns false for unknown ids, a missing host and commands that do not apply', () => {
    const runCommand = vi.fn((_id: string) => false);
    expect(runSlideCommand({ runCommand }, 'slide:bold')).toBe(false);
    expect(runSlideCommand({ runCommand }, 'bogus')).toBe(false);
    expect(runSlideCommand({ runCommand }, 42)).toBe(false);
    expect(runSlideCommand(null, 'slide:find')).toBe(false);
    expect(runSlideCommand(undefined, 'slide:find')).toBe(false);
    expect(runCommand).toHaveBeenCalledTimes(1);
  });

  it('every id has a host command id', () => {
    for (const id of SLIDE_COMMAND_IDS) expect(slideCommandSpec(id).host).toMatch(/^[a-z]+(\.[a-zA-Z]+)?$/);
  });
});

describe('slide workspace commands', () => {
  it('register find, replace and outline in the existing view group', () => {
    expect(slideWorkspaceCommands.map((c) => c.id)).toEqual(['slide:find', 'slide:replace', 'slide:outline']);
    for (const command of slideWorkspaceCommands) expect(isSlideCommandId(command.id)).toBe(true);
  });

  it('are hidden outside the slide workspace (no #studio-root in node = document mode)', () => {
    for (const command of slideWorkspaceCommands) expect(command.canExecute?.({} as EditorContext)).toBe(false);
  });

  it('forward the id through the event bus', () => {
    const emit = vi.fn();
    const outline = slideWorkspaceCommands.find((c) => c.id === 'slide:outline');
    outline?.execute({ eventBus: { emit } } as unknown as CommandServices, undefined);
    expect(emit).toHaveBeenCalledWith(SLIDE_COMMAND_EVENT, { id: 'slide:outline' });
  });

  it('read their labels lazily so a language switch is honoured', () => {
    const find = slideWorkspaceCommands.find((c) => c.id === 'slide:find');
    setLocale('ko');
    expect(find?.label).toBe('슬라이드에서 찾기');
    setLocale('en');
    expect(find?.label).toBe('Find in slides');
    setLocale('ko');
  });
});
