import { describe, expect, it, vi } from 'vitest';
import type { CommandServices, EditorContext } from '@/upstream/commands';
import { en } from '../../hop-i18n/locales/features/toolbar-parity';
import { WORD_MARGIN_PRESETS, WORD_QUICK_STYLES } from '../word-ribbon-config';
import {
  applyMarginPreset,
  applyQuickStyle,
  hostFromServices,
  stylePresetCommands,
  updateSectionPageDef,
  type StylePresetHost,
} from './style-presets';

function host(overrides: Partial<StylePresetHost> = {}): StylePresetHost & { emit: ReturnType<typeof vi.fn> } {
  const emit = vi.fn();
  return {
    wasm: { findOrCreateFontId: () => 4, getParagraphLength: () => 12 },
    eventBus: { emit },
    getInputHandler: () => null,
    ...overrides,
    emit,
  } as StylePresetHost & { emit: ReturnType<typeof vi.fn> };
}

const ctx = (patch: Partial<EditorContext>): EditorContext => ({ hasDocument: true, isEditable: true, ...patch }) as EditorContext;

describe('stylePresetCommands', () => {
  it('registers one command per quick style and margin preset with the documented ids', () => {
    expect(stylePresetCommands.map((c) => c.id)).toEqual([
      'format:style-normal', 'format:style-h1', 'format:style-h2', 'format:style-h3',
      'page:margin-normal', 'page:margin-narrow', 'page:margin-wide',
    ]);
    expect(new Set(stylePresetCommands.map((c) => c.id)).size).toBe(stylePresetCommands.length);
    expect(stylePresetCommands).toHaveLength(WORD_QUICK_STYLES.length + WORD_MARGIN_PRESETS.length);
  });

  it('have distinct, non-empty labels (Tell Me and the command palette show them)', () => {
    const labels = stylePresetCommands.map((c) => c.label);
    expect(labels.every((label) => typeof label === 'string' && label.length > 0)).toBe(true);
    expect(new Set(labels).size).toBe(labels.length);
    // Every label is a translated catalog string, never a raw key.
    expect(labels.some((label) => label.startsWith('hop.toolbarParity.'))).toBe(false);
  });

  it('are enabled only with an editable document', () => {
    for (const command of stylePresetCommands) {
      expect(command.canExecute?.(ctx({}))).toBe(true);
      expect(command.canExecute?.(ctx({ hasDocument: false }))).toBe(false);
      expect(command.canExecute?.(ctx({ isEditable: false }))).toBe(false);
    }
  });

  it('run through the editor services of the session', () => {
    const emit = vi.fn();
    const services = {
      wasm: { findOrCreateFontId: () => 2 },
      eventBus: { emit },
      getInputHandler: () => null,
    } as unknown as CommandServices;
    stylePresetCommands.find((c) => c.id === 'format:style-h2')!.execute(services);
    expect(emit).toHaveBeenCalledWith('format-char', expect.objectContaining({ fontSize: 1600, bold: true, fontId: 2 }));
  });
});

describe('hostFromServices', () => {
  it('exposes exactly the handles the presets need, resolved lazily', () => {
    const getInputHandler = vi.fn(() => ({ marker: 1 }));
    const services = { wasm: { w: 1 }, eventBus: { emit: vi.fn() }, getInputHandler } as unknown as CommandServices;
    const h = hostFromServices(services);
    expect(h.wasm).toBe(services.wasm);
    expect(getInputHandler).not.toHaveBeenCalled();
    expect(h.getInputHandler()).toEqual({ marker: 1 });
  });
});

describe('applyQuickStyle edge cases', () => {
  it('ignores an unknown style id without touching the editor', () => {
    const h = host();
    expect(applyQuickStyle(h, 'h9' as never)).toBe('unknown-style');
    expect(h.emit).not.toHaveBeenCalled();
  });

  it('falls back to the family name when the engine returns no usable font id', () => {
    const h = host({ wasm: { findOrCreateFontId: () => -1 } });
    applyQuickStyle(h, 'h1');
    const payload = h.emit.mock.calls[0][1] as Record<string, unknown>;
    expect(payload).toMatchObject({ fontFamily: '맑은 고딕' });
    expect(payload).not.toHaveProperty('fontId');
  });

  it('falls back to the editor path when the engine bridge cannot report paragraph lengths', () => {
    const ih = { getCursorPosition: () => ({ sectionIndex: 0, paragraphIndex: 0, charOffset: 0 }), applyCharPropsToRange: vi.fn() };
    const h = host({ wasm: { findOrCreateFontId: () => 1 }, getInputHandler: () => ih as never });
    expect(applyQuickStyle(h, 'h1')).toBe('staged');
    expect(ih.applyCharPropsToRange).not.toHaveBeenCalled();
  });

  it.each(['isInSeparateCaretSpace', 'isInCellSelectionMode', 'isInTableObjectSelection', 'isInPictureObjectSelection'])(
    'leaves the editor in charge while %s',
    (flag) => {
      const ih = {
        getCursorPosition: () => ({ sectionIndex: 0, paragraphIndex: 0, charOffset: 0 }),
        applyCharPropsToRange: vi.fn(),
        [flag]: () => true,
      };
      const h = host({ getInputHandler: () => ih as never });
      expect(applyQuickStyle(h, 'h1')).toBe('staged');
      expect(ih.applyCharPropsToRange).not.toHaveBeenCalled();
      expect(h.emit).toHaveBeenCalledWith('format-char', expect.anything());
    },
  );

  it('applies to the planned span with the shared payload', () => {
    const applyCharPropsToRange = vi.fn();
    const ih = {
      getCursorPosition: () => ({ sectionIndex: 0, paragraphIndex: 3, charOffset: 2 }),
      applyCharPropsToRange,
    };
    const h = host({ getInputHandler: () => ih as never });
    expect(applyQuickStyle(h, 'h3')).toBe('paragraph');
    expect(applyCharPropsToRange).toHaveBeenCalledWith(
      { sectionIndex: 0, paragraphIndex: 3, charOffset: 0 },
      { sectionIndex: 0, paragraphIndex: 3, charOffset: 12 },
      { fontSize: 1300, bold: true, italic: false, textColor: '#1F4E79', fontId: 4 },
    );
    expect(h.emit).not.toHaveBeenCalled();
  });
});

describe('page definition edits', () => {
  it('the margin preset id is validated', () => {
    expect(applyMarginPreset(host(), 'huge' as never)).toBe(false);
  });

  it('reads the section under the caret', () => {
    const setPageDef = vi.fn();
    const getPageDef = vi.fn(() => ({ marginTop: 1 }));
    const ih = {
      getCursorPosition: () => ({ sectionIndex: 3, paragraphIndex: 0, charOffset: 0 }),
      executeOperation: (desc: { operation: (w: unknown) => unknown }) => desc.operation({ getPageDef, setPageDef }),
    };
    const h = host({ getInputHandler: () => ih as never });
    expect(updateSectionPageDef(h, (def) => ({ ...def, marginTop: 9 }))).toBe(true);
    expect(getPageDef).toHaveBeenCalledWith(3);
    expect(setPageDef).toHaveBeenCalledWith(3, { marginTop: 9 });
  });

  it('does not mutate the definition the engine returned', () => {
    const original = { marginTop: 1 };
    const wasm = { getPageDef: () => original, setPageDef: vi.fn() };
    updateSectionPageDef(host({ wasm }), (def) => { def.marginTop = 99; return def; });
    expect(original.marginTop).toBe(1);
  });

  it('uses section 0 when there is no caret', () => {
    const wasm = { getPageDef: vi.fn(() => ({})), setPageDef: vi.fn() };
    updateSectionPageDef(host({ wasm }), (def) => def);
    expect(wasm.getPageDef).toHaveBeenCalledWith(0);
  });
});

describe('catalog', () => {
  it('describes margins in the units users know', () => {
    expect(en['hop.toolbarParity.cmdMarginNormal']).toContain('1 in');
    expect(en['hop.toolbarParity.cmdMarginNarrow']).toContain('0.5 in');
  });
});
