/**
 * Document side of the Android IME surface: reads the paragraph around the caret and applies
 * planned edits through upstream InputHandler code paths, so cells, fields, form mode, overwrite
 * mode, pending character shape and undo behave exactly as with a hardware keyboard.
 *
 * The InputHandler is described structurally (like object-interaction-controller.ts). Several
 * members are TypeScript-private upstream; android-ime-contract.test.ts pins them.
 */
import {
  chooseMirrorWindow,
  scalarLength,
  type ImeEditStep,
  type MirrorWindow,
} from './android-ime-model';

export interface ImePosition {
  sectionIndex: number;
  paragraphIndex: number;
  charOffset: number;
  parentParaIndex?: number;
  controlIndex?: number;
  cellIndex?: number;
  cellParaIndex?: number;
  cellPath?: unknown[];
  isTextBox?: boolean;
  cursorRect?: unknown;
}

export interface ImeCaretRect {
  pageIndex: number;
  x: number;
  y: number;
  height: number;
}

export interface ImeCursor {
  getPosition(): ImePosition;
  getRect(): ImeCaretRect | null;
  hasSelection(): boolean;
  getSelectionOrdered(): { start: ImePosition; end: ImePosition } | null;
  clearSelection(): void;
  setAnchor(): void;
  moveTo(pos: ImePosition): void;
  isInHeaderFooter?(): boolean;
  isInFootnote?(): boolean;
  isInCellSelectionMode?(): boolean;
  isInPictureObjectSelection?(): boolean;
  isInTableObjectSelection?(): boolean;
}

export interface ImeTextReader {
  getTextRange(sec: number, para: number, offset: number, count: number): string;
  getParagraphLength(sec: number, para: number): number;
  getTextInCell(sec: number, ppi: number, ci: number, cell: number, cellPara: number, offset: number, count: number): string;
  getTextInCellByPath(sec: number, ppi: number, pathJson: string, offset: number, count: number): string;
  getCellParagraphLength(sec: number, ppi: number, ci: number, cell: number, cellPara: number): number;
  getCellParagraphLengthByPath(sec: number, ppi: number, pathJson: string): number;
}

export interface ImeInputHandler {
  textarea: HTMLTextAreaElement;
  cursor: ImeCursor;
  wasm: ImeTextReader;
  isComposing: boolean;
  isActive(): boolean;
  onInput(event?: Event): void;
  onCompositionStart(): void;
  onCompositionEnd(): void;
  handleDocumentNavigationKey(event: KeyboardEvent): void;
  updateCaret(skipScroll?: boolean): void;
  onKeyDownBound: (event: KeyboardEvent) => void;
  onCopyBound: (event: ClipboardEvent) => boolean | void;
  onCutBound: (event: ClipboardEvent) => void;
  onPasteBound: (event: ClipboardEvent) => void;
  onInputBlurBound: () => void;
  _pendingNavAfterIME?: { key?: string } | null;
  _lastComposedText?: string;
  _imeNavigationGuard?: { reset(): void };
  viewportManager?: { getZoom?(): number };
  virtualScroll?: {
    getPageOffset?(pageIndex: number): number;
    getPageLeftResolved?(pageIndex: number, contentWidth: number): number;
  };
}

/** The paragraph mirrored into the surface, with the doc selection relative to the mirror. */
export interface MirrorContext {
  key: string;
  position: ImePosition;
  window: MirrorWindow;
  text: string;
  /** Scalar offsets relative to `window.start`. */
  selStart: number;
  selEnd: number;
}

interface ParagraphAccess {
  key: string;
  length: number;
  read(offset: number, count: number): string;
}

export type KeyEventFactory = (key: 'Enter' | 'Backspace' | 'Delete') => KeyboardEvent;

const createKeyEvent: KeyEventFactory = (key) =>
  new KeyboardEvent('keydown', { key, code: key, bubbles: false, cancelable: true });

export function positionContextKey(pos: ImePosition): string {
  return JSON.stringify([
    pos.sectionIndex,
    pos.paragraphIndex,
    pos.parentParaIndex ?? null,
    pos.controlIndex ?? null,
    pos.cellIndex ?? null,
    pos.cellParaIndex ?? null,
    pos.cellPath ?? null,
    pos.isTextBox === true,
  ]);
}

function paragraphAccess(wasm: ImeTextReader, pos: ImePosition): ParagraphAccess | null {
  const key = positionContextKey(pos);
  const sec = pos.sectionIndex;
  try {
    if ((pos.cellPath?.length ?? 0) > 0 && pos.parentParaIndex !== undefined) {
      const ppi = pos.parentParaIndex;
      const pathJson = JSON.stringify(pos.cellPath);
      const length = wasm.getCellParagraphLengthByPath(sec, ppi, pathJson);
      return { key, length, read: (off, count) => wasm.getTextInCellByPath(sec, ppi, pathJson, off, count) };
    }
    if (pos.parentParaIndex !== undefined) {
      const { parentParaIndex: ppi, controlIndex: ci = 0, cellIndex: cell = 0, cellParaIndex: cp = 0 } = pos;
      const length = wasm.getCellParagraphLength(sec, ppi, ci, cell, cp);
      return { key, length, read: (off, count) => wasm.getTextInCell(sec, ppi, ci, cell, cp, off, count) };
    }
    const length = wasm.getParagraphLength(sec, pos.paragraphIndex);
    return { key, length, read: (off, count) => wasm.getTextRange(sec, pos.paragraphIndex, off, count) };
  } catch {
    return null;
  }
}

function usesPlainTextCaret(cursor: ImeCursor): boolean {
  return !(
    cursor.isInHeaderFooter?.()
    || cursor.isInFootnote?.()
    || cursor.isInCellSelectionMode?.()
    || cursor.isInPictureObjectSelection?.()
    || cursor.isInTableObjectSelection?.()
  );
}

function withoutRect(pos: ImePosition): ImePosition {
  const { cursorRect: _rect, ...rest } = pos;
  return rest;
}

/**
 * Reads the mirror for the current caret, or null when the caret is somewhere the surface
 * cannot mirror (header/footer, footnote, object or cell-block selection, a selection across
 * paragraphs, or a logical offset past the text). Null means "empty mirror".
 */
export function readMirrorContext(
  ih: ImeInputHandler,
  current: Pick<MirrorContext, 'key' | 'window'> | null,
): MirrorContext | null {
  if (!usesPlainTextCaret(ih.cursor)) return null;
  const pos = ih.cursor.getPosition();
  const access = paragraphAccess(ih.wasm, pos);
  if (!access) return null;
  let selStart = pos.charOffset;
  let selEnd = pos.charOffset;
  const selection = ih.cursor.hasSelection() ? ih.cursor.getSelectionOrdered() : null;
  if (selection) {
    if (positionContextKey(selection.start) !== access.key) return null;
    if (positionContextKey(selection.end) !== access.key) return null;
    selStart = selection.start.charOffset;
    selEnd = selection.end.charOffset;
  }
  if (selStart < 0 || selStart > selEnd || selEnd > access.length) return null;
  const previous = current?.key === access.key ? current.window : null;
  const window = chooseMirrorWindow(access.length, selStart, selEnd, previous);
  const count = access.length - window.tailSkip - window.start;
  let text = '';
  try {
    text = count > 0 ? access.read(window.start, count) : '';
  } catch {
    return null;
  }
  if (scalarLength(text) !== count) return null;
  return {
    key: access.key,
    position: withoutRect(pos),
    window,
    text,
    selStart: selStart - window.start,
    selEnd: selEnd - window.start,
  };
}

/** Moves the document caret or selection to mirror-relative scalar offsets. */
export function selectInDocument(ih: ImeInputHandler, ctx: MirrorContext, from: number, to: number): void {
  const at = (offset: number): ImePosition => ({ ...ctx.position, charOffset: ctx.window.start + offset });
  ih.cursor.clearSelection();
  ih.cursor.moveTo(at(from));
  if (to === from) return;
  ih.cursor.setAnchor();
  ih.cursor.moveTo(at(to));
}

/** Inserts text at the document caret through upstream's non-composing input path. */
export function insertThroughUpstream(ih: ImeInputHandler, text: string): void {
  ih._lastComposedText = '';
  ih.textarea.value = text;
  ih.onInput();
  ih.textarea.value = '';
}

const STEP_KEYS = { enter: 'Enter', backspace: 'Backspace', delete: 'Delete' } as const;

/**
 * Runs planned steps. Without a mirror (empty-mirror modes) caret/select steps are skipped and
 * text goes to wherever upstream's caret is, exactly like the old hidden textarea.
 */
export function applyImeSteps(
  ih: ImeInputHandler,
  ctx: MirrorContext | null,
  steps: readonly ImeEditStep[],
  keyEvent: KeyEventFactory = createKeyEvent,
): void {
  for (const step of steps) {
    if (step.kind === 'caret') {
      if (ctx) selectInDocument(ih, ctx, step.at, step.at);
    } else if (step.kind === 'select') {
      if (ctx) selectInDocument(ih, ctx, step.from, step.to);
    } else if (step.kind === 'text') {
      insertThroughUpstream(ih, step.text);
    } else {
      pressDocumentKey(ih, STEP_KEYS[step.kind], keyEvent);
    }
  }
}

/**
 * Sends a synthetic Enter/Backspace/Delete through upstream's full keydown path. The fcitx
 * duplicate-key guard is reset first: a key we synthesize is never an IME echo.
 */
export function pressDocumentKey(
  ih: ImeInputHandler,
  key: 'Enter' | 'Backspace' | 'Delete',
  keyEvent: KeyEventFactory = createKeyEvent,
): void {
  ih._imeNavigationGuard?.reset();
  ih.handleDocumentNavigationKey(keyEvent(key));
}
