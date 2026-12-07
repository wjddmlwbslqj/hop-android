import { describe, expect, it, vi } from 'vitest';
import type { CommandServices } from '@/upstream/commands';
import {
  cycleTextCase,
  formatPowerupCommands,
  stepFontSizePt,
} from './format-powerups';

describe('WordCraft Formatting Power-Ups', () => {
  it('steps through Word 17-step font size ladder cleanly', () => {
    expect(stepFontSizePt(11, 1)).toBe(12);
    expect(stepFontSizePt(10.5, 1)).toBe(11);
    expect(stepFontSizePt(10, 1)).toBe(10.5);
    expect(stepFontSizePt(72, 1)).toBe(72);
    expect(stepFontSizePt(11, -1)).toBe(10.5);
    expect(stepFontSizePt(8, -1)).toBe(8);
  });

  it('cycles text case across UPPER -> lower -> Title -> Sentence while preserving Korean', () => {
    expect(cycleTextCase('hello world')).toBe('Hello World');
    expect(cycleTextCase('Hello World')).toBe('Hello world');
    expect(cycleTextCase('Hello world')).toBe('HELLO WORLD');
    expect(cycleTextCase('HELLO WORLD')).toBe('hello world');
    expect(cycleTextCase('한글 TEST')).toBe('한글 test');
  });

  it('emits reset formatting payload on format:clear-formatting and transforms selection on format:change-case', () => {
    const emit = vi.fn();
    let docText = 'HELLO WORLD';
    const services = {
      eventBus: { emit },
      wasm: {
        findOrCreateFontId: vi.fn(() => 0),
        getCharPropertiesAt: vi.fn(() => ({ fontSize: 1100 })),
      },
      getInputHandler: () => ({
        cursor: {
          getSelectionOrdered: () => ({
            start: { sectionIndex: 0, paragraphIndex: 0, charOffset: 0 },
            end: { sectionIndex: 0, paragraphIndex: 0, charOffset: 11 },
          }),
        },
        executeOperation: ({ operation }: { operation: (w: Record<string, unknown>) => unknown }) => {
          operation({
            getTextRange: (_s: number, _p: number, a: number, b: number) => docText.slice(a, a + b),
            deleteText: (_s: number, _p: number, a: number, b: number) => {
              docText = docText.slice(0, a) + docText.slice(a + b);
              return '{"ok":true}';
            },
            insertText: (_s: number, _p: number, a: number, txt: string) => {
              docText = docText.slice(0, a) + txt + docText.slice(a);
              return '{"ok":true}';
            },
          });
        },
      }),
    } as unknown as CommandServices;

    const clearCmd = formatPowerupCommands.find((c) => c.id === 'format:clear-formatting')!;
    clearCmd.execute(services);
    expect(emit).toHaveBeenCalledWith(
      'format-char',
      expect.objectContaining({
        fontSize: 1100,
        bold: false,
        italic: false,
        underline: false,
        strikethrough: false,
      }),
    );

    const caseCmd = formatPowerupCommands.find((c) => c.id === 'format:change-case')!;
    caseCmd.execute(services);
    expect(docText).toBe('hello world');
  });
});
