/**
 * Quick heading styles (Normal / Heading 1-3) and page margin presets as real commands, so the
 * Hangul toolbar, the Word ribbon, Tell Me and the command palette all run the same code.
 *
 *  - A style covers the WHOLE paragraph(s) the caret or selection touches (like a paragraph style),
 *    through the editor's own range command: one undo step per application, caret and selection are
 *    left alone. On an empty paragraph there is nothing to cover yet, so the format is staged for
 *    the next typed text instead (the pre-existing `format-char` behaviour).
 *  - Margin presets rewrite the page definition of the section under the caret in one snapshot
 *    operation (one undo step).
 *
 * Pure planning lives in style-presets-core.ts.
 */
import type { CommandDef, CommandServices, EditorContext } from '@/upstream/commands';
import type { CharProperties } from '@/upstream/core';
import { t } from '../../hop-i18n';
import { WORD_MARGIN_PRESETS, WORD_QUICK_STYLES } from '../word-ribbon-config';
import {
  buildMarginPageDef,
  buildQuickStylePayload,
  marginPresetCommandId,
  planParagraphSpan,
  quickStyleCommandId,
  type MarginPresetId,
  type ParagraphLengthReader,
  type QuickStyleId,
  type SpanPosition,
} from './style-presets-core';

export interface StylePresetWasm {
  findOrCreateFontId?(name: string): number;
  getParagraphLength?(section: number, paragraph: number): number;
  getCellParagraphLengthByPath?(section: number, parentParagraph: number, pathJson: string): number;
  getPageDef?(section: number): Record<string, unknown>;
  setPageDef?(section: number, pageDef: Record<string, unknown>): { ok?: boolean } | void;
}

export interface StylePresetInputHandler {
  getCursorPosition?(): SpanPosition;
  getSelection?(): { start: SpanPosition; end: SpanPosition } | null;
  hasSelection?(): boolean;
  isInSeparateCaretSpace?(): boolean;
  isInCellSelectionMode?(): boolean;
  isInTableObjectSelection?(): boolean;
  isInPictureObjectSelection?(): boolean;
  applyCharPropsToRange?(start: SpanPosition, end: SpanPosition, props: Partial<CharProperties>): void;
  executeOperation?(desc: {
    kind: 'snapshot';
    operationType: string;
    operation: (wasm: Record<string, unknown>) => unknown;
  }): void;
}

export interface StylePresetHost {
  wasm: StylePresetWasm;
  eventBus: { emit(event: string, payload?: unknown): void };
  getInputHandler(): StylePresetInputHandler | null;
  /** Only needed by the fallback that edits the page definition without an input handler. */
  getCanvasView?(): { loadDocument?(): Promise<void> } | null;
}

export type QuickStyleOutcome = 'paragraph' | 'staged' | 'unknown-style';

const COMMAND_LABEL_KEYS = {
  'style-normal': 'hop.toolbarParity.cmdStyleNormal',
  'style-h1': 'hop.toolbarParity.cmdStyleH1',
  'style-h2': 'hop.toolbarParity.cmdStyleH2',
  'style-h3': 'hop.toolbarParity.cmdStyleH3',
  'margin-normal': 'hop.toolbarParity.cmdMarginNormal',
  'margin-narrow': 'hop.toolbarParity.cmdMarginNarrow',
  'margin-wide': 'hop.toolbarParity.cmdMarginWide',
} as const;

function lengthReader(wasm: StylePresetWasm): ParagraphLengthReader | null {
  if (typeof wasm.getParagraphLength !== 'function') return null;
  return {
    bodyLength: (section, paragraph) => wasm.getParagraphLength!(section, paragraph),
    cellLength: (section, parent, pathJson) => (typeof wasm.getCellParagraphLengthByPath === 'function'
      ? wasm.getCellParagraphLengthByPath(section, parent, pathJson)
      : 0),
  };
}

/** True when the caret is in the document body or one table cell / text box and no object is selected. */
function supportsParagraphSpan(ih: StylePresetInputHandler): boolean {
  if (ih.isInSeparateCaretSpace?.() || ih.isInCellSelectionMode?.()) return false;
  if (ih.isInTableObjectSelection?.() || ih.isInPictureObjectSelection?.()) return false;
  return typeof ih.getCursorPosition === 'function' && typeof ih.applyCharPropsToRange === 'function';
}

export function applyQuickStyle(host: StylePresetHost, id: QuickStyleId): QuickStyleOutcome {
  const preset = WORD_QUICK_STYLES.find((candidate) => candidate.id === id);
  if (!preset) return 'unknown-style';
  const payload = buildQuickStylePayload(preset, host.wasm.findOrCreateFontId?.(preset.fontFamily));

  const ih = host.getInputHandler();
  const reader = lengthReader(host.wasm);
  if (ih && reader && supportsParagraphSpan(ih)) {
    const selection = ih.hasSelection?.() ? ih.getSelection?.() ?? null : null;
    const plan = planParagraphSpan(ih.getCursorPosition!(), selection, reader);
    if (plan.kind === 'span' && !plan.empty) {
      ih.applyCharPropsToRange!(plan.start, plan.end, payload);
      return 'paragraph';
    }
  }
  // Empty paragraph, header/footer, footnote, cell block, object selection: the editor decides
  // (selection range, or the format staged for the next typed text).
  host.eventBus.emit('format-char', payload);
  return 'staged';
}

/**
 * Rewrites the page definition of the section under the caret. One snapshot operation = one undo
 * step. Returns false when the engine bridge cannot read/write page definitions.
 */
export function updateSectionPageDef(
  host: StylePresetHost,
  mutate: (def: Record<string, unknown>) => Record<string, unknown>,
): boolean {
  const ih = host.getInputHandler();
  const sec = ih?.getCursorPosition?.().sectionIndex ?? 0;
  const applyOnBridge = (bridge: StylePresetWasm): boolean => {
    if (typeof bridge.getPageDef !== 'function' || typeof bridge.setPageDef !== 'function') return false;
    bridge.setPageDef(sec, mutate({ ...bridge.getPageDef(sec) }));
    return true;
  };
  if (ih && typeof ih.executeOperation === 'function') {
    ih.executeOperation({
      kind: 'snapshot',
      operationType: 'pageSetup',
      operation: (opWasm) => {
        applyOnBridge(opWasm as unknown as StylePresetWasm);
        return ih.getCursorPosition?.() ?? { sectionIndex: sec, paragraphIndex: 0, charOffset: 0 };
      },
    });
    return true;
  }
  if (!applyOnBridge(host.wasm)) return false;
  host.eventBus.emit('document-changed');
  void host.getCanvasView?.()?.loadDocument?.();
  return true;
}

export function applyMarginPreset(host: StylePresetHost, id: MarginPresetId): boolean {
  const preset = WORD_MARGIN_PRESETS.find((candidate) => candidate.id === id);
  if (!preset) return false;
  return updateSectionPageDef(host, (def) => buildMarginPageDef(def, preset));
}

export function hostFromServices(services: CommandServices): StylePresetHost {
  return {
    wasm: services.wasm as unknown as StylePresetWasm,
    eventBus: services.eventBus,
    getInputHandler: () => services.getInputHandler() as unknown as StylePresetInputHandler | null,
  };
}

const canEdit = (ctx: EditorContext): boolean => ctx.hasDocument && ctx.isEditable;

export const stylePresetCommands: CommandDef[] = [
  ...WORD_QUICK_STYLES.map((preset): CommandDef => ({
    id: quickStyleCommandId(preset.id),
    label: t(COMMAND_LABEL_KEYS[`style-${preset.id}`]),
    canExecute: canEdit,
    execute: (services) => {
      applyQuickStyle(hostFromServices(services), preset.id);
    },
  })),
  ...WORD_MARGIN_PRESETS.map((preset): CommandDef => ({
    id: marginPresetCommandId(preset.id),
    label: t(COMMAND_LABEL_KEYS[`margin-${preset.id}`]),
    canExecute: canEdit,
    execute: (services) => {
      applyMarginPreset(hostFromServices(services), preset.id);
    },
  })),
];
