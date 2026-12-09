import { describe, expect, it, vi } from 'vitest';
import type { CommandServices, EditorContext } from '@/upstream/commands';
import { setLocale } from '@/upstream/i18n';
import { SLIDE_COMMAND_EVENT, SLIDE_COMMAND_IDS, isSlideCommandId, runSlideCommand, slideCommandSpec } from './slide-command-ids';
import { slideInsightCommands } from './slide-insight-commands';

const IDS = [
  'slide:stats',
  'slide:read-aloud',
  'slide:stop-read-aloud',
  'slide:export-markdown',
  'slide:export-handout',
  'slide:export-png-zip',
] as const;

describe('slide insight commands', () => {
  it('register statistics, read aloud and the three exports in the existing view group', () => {
    expect(slideInsightCommands.map((c) => c.id)).toEqual([...IDS]);
    for (const id of IDS) {
      expect(isSlideCommandId(id)).toBe(true);
      expect(SLIDE_COMMAND_IDS).toContain(id);
    }
  });

  it('resolve to their host commands', () => {
    expect(IDS.map((id) => slideCommandSpec(id).host)).toEqual([
      'view.stats', 'speech.read', 'speech.stop', 'export.markdown', 'export.handout', 'export.pngZip',
    ]);
    const runCommand = vi.fn((_id: string) => true);
    for (const id of IDS) expect(runSlideCommand({ runCommand }, id)).toBe(true);
    expect(runCommand).toHaveBeenCalledTimes(IDS.length);
  });

  it('are hidden outside the slide workspace (no #studio-root in node = document mode)', () => {
    for (const command of slideInsightCommands) expect(command.canExecute?.({} as EditorContext)).toBe(false);
  });

  it('forward the id through the event bus', () => {
    for (const command of slideInsightCommands) {
      const emit = vi.fn();
      command.execute({ eventBus: { emit } } as unknown as CommandServices, undefined);
      expect(emit).toHaveBeenCalledWith(SLIDE_COMMAND_EVENT, { id: command.id });
    }
  });

  it('read their labels lazily in both languages', () => {
    const read = slideInsightCommands.find((c) => c.id === 'slide:read-aloud');
    const stats = slideInsightCommands.find((c) => c.id === 'slide:stats');
    setLocale('ko');
    const ko = [read?.label, stats?.label];
    setLocale('en');
    const en = [read?.label, stats?.label];
    setLocale('ko');
    expect(ko[0]).not.toBe(en[0]);
    expect(ko[1]).not.toBe(en[1]);
    for (const label of [...ko, ...en]) expect(String(label)).not.toMatch(/^hop\./);
  });
});
