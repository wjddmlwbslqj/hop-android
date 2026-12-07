import type { CommandDef, CommandServices } from '@/upstream/commands';
import type { CharProperties, DocumentPosition } from '@/upstream/core';
import { showToast } from '@/upstream/ui';
import { t } from '../../hop-i18n';

export const WORD_FONT_SIZE_LADDER = [
  8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72,
] as const;

export function stepFontSizePt(currentPt: number, direction: 1 | -1): number {
  const safePt = Number.isFinite(currentPt) && currentPt > 0 ? currentPt : 11;
  if (direction > 0) {
    for (const candidate of WORD_FONT_SIZE_LADDER) {
      if (candidate > safePt + 0.05) return candidate;
    }
    return WORD_FONT_SIZE_LADDER[WORD_FONT_SIZE_LADDER.length - 1];
  }
  for (let i = WORD_FONT_SIZE_LADDER.length - 1; i >= 0; i -= 1) {
    if (WORD_FONT_SIZE_LADDER[i] < safePt - 0.05) return WORD_FONT_SIZE_LADDER[i];
  }
  return WORD_FONT_SIZE_LADDER[0];
}

function toTitleCase(input: string): string {
  return input.replace(/\b([a-zA-Z\u00C0-\u024F])([a-zA-Z\u00C0-\u024F']*)/g, (_, first: string, rest: string) => {
    return `${first.toUpperCase()}${rest.toLowerCase()}`;
  });
}

function toSentenceCase(input: string): string {
  const lower = input.toLowerCase();
  return lower.replace(/(^\s*|[.!?]\s+)([a-z\u00C0-\u024F])/, (_, prefix: string, ch: string) => {
    return `${prefix}${ch.toUpperCase()}`;
  });
}

/** Cycles selected Latin/mixed text across UPPER -> lower -> Title -> Sentence cases. */
export function cycleTextCase(text: string): string {
  const hasCasedLetters = /[a-zA-Z\u00C0-\u024F]/.test(text);
  if (!hasCasedLetters) return text;

  const upper = text.toUpperCase();
  const lower = text.toLowerCase();
  const title = toTitleCase(text);
  const sentence = toSentenceCase(text);

  if (text === upper) return lower;
  if (text === lower) return title === text ? upper : title;
  if (text === title) return sentence === text ? upper : sentence;
  return upper;
}

function parseProps(raw: unknown): { fontSize?: number } {
  if (!raw) return {};
  if (typeof raw === 'string') {
    try {
      return JSON.parse(raw) as { fontSize?: number };
    } catch {
      return {};
    }
  }
  return raw as { fontSize?: number };
}

function stepCurrentFontSize(services: CommandServices, direction: 1 | -1): void {
  const ih = services.getInputHandler() as {
    cursor?: { getPosition?(): DocumentPosition };
    getPosition?(): DocumentPosition;
  } | null;
  const pos = ih?.cursor?.getPosition?.() ?? ih?.getPosition?.() ?? {
    sectionIndex: 0,
    paragraphIndex: 0,
    charOffset: 0,
  };
  const wasm = services.wasm as {
    getCharPropertiesAt?(sec: number, para: number, offset: number): unknown;
  };
  const props = parseProps(wasm.getCharPropertiesAt?.(pos.sectionIndex, pos.paragraphIndex, Math.max(0, pos.charOffset)));
  const currentPt = typeof props.fontSize === 'number' && props.fontSize > 0 ? props.fontSize / 100 : 11;
  const nextPt = stepFontSizePt(currentPt, direction);
  services.eventBus.emit('format-char', { fontSize: Math.round(nextPt * 100) } as CharProperties);
}

interface SnapshotOpsWasm {
  getTextRange(sec: number, para: number, off: number, count: number): string;
  deleteText(sec: number, para: number, off: number, count: number): string;
  insertText(sec: number, para: number, off: number, text: string): string;
  getTextInCell?(sec: number, ppi: number, ci: number, cell: number, cp: number, off: number, count: number): string;
  deleteTextInCell?(sec: number, ppi: number, ci: number, cell: number, cp: number, off: number, count: number): string;
  insertTextInCell?(sec: number, ppi: number, ci: number, cell: number, cp: number, off: number, text: string): string;
}

function applyChangeCase(services: CommandServices): void {
  const ih = services.getInputHandler() as {
    cursor?: {
      getSelectionOrdered?(): { start: DocumentPosition; end: DocumentPosition } | null;
      moveTo?(pos: DocumentPosition): void;
      setAnchor?(): void;
    };
    executeOperation?(desc: {
      kind: 'snapshot';
      operationType: string;
      operation: (wasm: Record<string, unknown>) => DocumentPosition;
      meta?: Record<string, unknown>;
    }): void;
  } | null;

  const sel = ih?.cursor?.getSelectionOrdered?.();
  if (!sel) {
    showToast({ message: t('hop.format.selectTextFirst'), durationMs: 2200 });
    return;
  }

  const { start, end } = sel;
  const sameBodyPara =
    start.parentParaIndex === undefined &&
    end.parentParaIndex === undefined &&
    start.sectionIndex === end.sectionIndex &&
    start.paragraphIndex === end.paragraphIndex &&
    end.charOffset > start.charOffset;

  const sameCellPara =
    start.parentParaIndex !== undefined &&
    start.parentParaIndex === end.parentParaIndex &&
    start.controlIndex === end.controlIndex &&
    start.cellIndex === end.cellIndex &&
    (start.cellParaIndex ?? 0) === (end.cellParaIndex ?? 0) &&
    (!start.cellPath || start.cellPath.length <= 1) &&
    end.charOffset > start.charOffset;

  if (!sameBodyPara && !sameCellPara) {
    showToast({ message: t('hop.format.singleParagraphOnly'), durationMs: 2200 });
    return;
  }

  const len = end.charOffset - start.charOffset;
  ih?.executeOperation?.({
    kind: 'snapshot',
    operationType: 'changeCase',
    operation: (rawWasm) => {
      const opWasm = rawWasm as unknown as SnapshotOpsWasm;
      if (sameCellPara && opWasm.getTextInCell && opWasm.deleteTextInCell && opWasm.insertTextInCell) {
        const cp = start.cellParaIndex ?? 0;
        const selected = opWasm.getTextInCell(
          start.sectionIndex,
          start.parentParaIndex!,
          start.controlIndex ?? 0,
          start.cellIndex ?? 0,
          cp,
          start.charOffset,
          len,
        );
        const transformed = cycleTextCase(selected);
        if (transformed !== selected) {
          opWasm.deleteTextInCell(
            start.sectionIndex,
            start.parentParaIndex!,
            start.controlIndex ?? 0,
            start.cellIndex ?? 0,
            cp,
            start.charOffset,
            len,
          );
          opWasm.insertTextInCell(
            start.sectionIndex,
            start.parentParaIndex!,
            start.controlIndex ?? 0,
            start.cellIndex ?? 0,
            cp,
            start.charOffset,
            transformed,
          );
        }
        return { ...start, charOffset: start.charOffset + transformed.length };
      }

      const selected = opWasm.getTextRange(start.sectionIndex, start.paragraphIndex, start.charOffset, len);
      const transformed = cycleTextCase(selected);
      if (transformed !== selected) {
        opWasm.deleteText(start.sectionIndex, start.paragraphIndex, start.charOffset, len);
        opWasm.insertText(start.sectionIndex, start.paragraphIndex, start.charOffset, transformed);
      }
      return { ...start, charOffset: start.charOffset + transformed.length };
    },
    meta: { actionId: 'format:change-case', domain: 'format', refresh: 'full', dirtyScope: 'document' },
  });
}

export const formatPowerupCommands: CommandDef[] = [
  {
    id: 'format:clear-formatting',
    label: t('hop.format.clearFormatting'),
    canExecute: (ctx) => ctx.hasDocument && ctx.isEditable,
    execute(services) {
      const wasm = services.wasm as { findOrCreateFontId?(name: string): number };
      const payload: Partial<CharProperties> = {
        fontSize: 1100,
        bold: false,
        italic: false,
        underline: false,
        strikethrough: false,
        superscript: false,
        subscript: false,
        textColor: '#000000',
        shadeColor: 'none',
      };
      const fontId = wasm.findOrCreateFontId?.('맑은 고딕');
      if (typeof fontId === 'number' && fontId >= 0) payload.fontId = fontId;
      services.eventBus.emit('format-char', payload as CharProperties);
    },
  },
  {
    id: 'format:change-case',
    label: t('hop.format.changeCase'),
    shortcutLabel: 'Shift+F3',
    canExecute: (ctx) => ctx.hasDocument && ctx.isEditable && ctx.hasSelection,
    execute: applyChangeCase,
  },
  {
    id: 'format:grow-font',
    label: t('hop.format.growFont'),
    shortcutLabel: 'Ctrl+Shift+.',
    canExecute: (ctx) => ctx.hasDocument && ctx.isEditable,
    execute(services) {
      stepCurrentFontSize(services, 1);
    },
  },
  {
    id: 'format:shrink-font',
    label: t('hop.format.shrinkFont'),
    shortcutLabel: 'Ctrl+Shift+,',
    canExecute: (ctx) => ctx.hasDocument && ctx.isEditable,
    execute(services) {
      stepCurrentFontSize(services, -1);
    },
  },
];
