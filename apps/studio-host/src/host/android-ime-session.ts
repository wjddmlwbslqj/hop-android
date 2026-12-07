/**
 * Event state machine of the Android IME surface.
 *
 * The textarea ("surface") is edited natively by the IME. Every change is mirrored into the
 * document by calling upstream InputHandler paths; upstream's own textarea ("register") only
 * carries the text being handed over and is never focused, so no upstream listener runs twice.
 */
import {
  extractCompositionText,
  findDiff,
  planBeforeInput,
  planSurfaceEdit,
  sameSnapshot,
  scalarLength,
  scalarToUtf16,
  utf16ToScalar,
  type SurfaceSnapshot,
} from './android-ime-model';
import {
  applyImeSteps,
  pressDocumentKey,
  readMirrorContext,
  selectInDocument,
  type ImeInputHandler,
  type KeyEventFactory,
  type MirrorContext,
} from './android-ime-document';

export interface SurfaceElement {
  value: string;
  selectionStart: number | null;
  selectionEnd: number | null;
  setSelectionRange(start: number, end: number): void;
}

interface CompositionState {
  head: string;
  tail: string;
  text: string;
  /** False when upstream refused to start (form mode, protected field): updates are dropped. */
  accepted: boolean;
}

const EMPTY_SNAPSHOT: SurfaceSnapshot = { value: '', selStart: 0, selEnd: 0 };
const DOCUMENT_KEYS = new Set(['Enter', 'Backspace', 'Delete']);
const IME_KEY_CODE = 229;

function snapshotOf(ctx: MirrorContext | null): SurfaceSnapshot {
  if (!ctx) return EMPTY_SNAPSHOT;
  return {
    value: ctx.text,
    selStart: scalarToUtf16(ctx.text, ctx.selStart),
    selEnd: scalarToUtf16(ctx.text, ctx.selEnd),
  };
}

export class AndroidImeSession {
  private mirror: MirrorContext | null = null;
  private synced: SurfaceSnapshot = EMPTY_SNAPSHOT;
  private composition: CompositionState | null = null;

  constructor(
    private readonly ih: ImeInputHandler,
    private readonly surface: SurfaceElement,
    private readonly keyEvent?: KeyEventFactory,
  ) {}

  isComposing(): boolean {
    return this.composition !== null;
  }

  currentMirror(): MirrorContext | null {
    return this.mirror;
  }

  snapshot(): SurfaceSnapshot {
    const value = this.surface.value;
    const selStart = this.surface.selectionStart ?? value.length;
    const selEnd = this.surface.selectionEnd ?? selStart;
    return { value, selStart, selEnd };
  }

  /** Rewrites the surface from the document (never while composing). Returns true if it wrote. */
  syncFromDocument(): boolean {
    if (this.composition) return false;
    this.mirror = readMirrorContext(this.ih, this.mirror);
    const desired = snapshotOf(this.mirror);
    this.synced = desired;
    if (sameSnapshot(this.snapshot(), desired)) return false;
    if (this.surface.value !== desired.value) this.surface.value = desired.value;
    this.surface.setSelectionRange(desired.selStart, desired.selEnd);
    return true;
  }

  handleKeyDown(event: KeyboardEvent): void {
    const imeKey = event.isComposing || event.keyCode === IME_KEY_CODE;
    this.ih.onKeyDownBound(event);
    if (imeKey) {
      // Without a composition there is no compositionend to replay a queued key.
      if (!this.composition) this.clearQueuedNavigation();
      return;
    }
    // The document owns these keys; the textarea must never apply them a second time.
    if (DOCUMENT_KEYS.has(event.key)) event.preventDefault();
    if (event.defaultPrevented) this.syncFromDocument();
  }

  handleBeforeInput(event: InputEvent): void {
    const snap = this.snapshot();
    const action = planBeforeInput(
      event.inputType,
      event.data,
      { selStart: snap.selStart, selEnd: snap.selEnd, length: snap.value.length },
      this.composition !== null,
    );
    if (action === 'native' || !event.cancelable) return;
    event.preventDefault();
    if (this.composition) this.finishComposition();
    else this.syncSelectionToDocument();
    this.clearQueuedNavigation();
    const key = action === 'enter' ? 'Enter' : action === 'backspace' ? 'Backspace' : 'Delete';
    pressDocumentKey(this.ih, key, this.keyEvent);
    this.syncFromDocument();
  }

  handleCompositionStart(): void {
    if (this.composition) this.finishComposition();
    this.syncSelectionToDocument();
    const snap = this.snapshot();
    this.beginComposition(snap.value.slice(0, snap.selStart), snap.value.slice(snap.selEnd));
  }

  handleInput(): void {
    if (!this.composition) {
      this.applyNativeEdit();
      return;
    }
    const text = extractCompositionText(this.surface.value, this.composition.head, this.composition.tail);
    if (text === null) this.reanchorComposition();
    else this.pushCompositionText(text);
  }

  handleCompositionEnd(): void {
    if (this.composition) {
      const text = extractCompositionText(this.surface.value, this.composition.head, this.composition.tail);
      if (text === null) this.reanchorComposition();
      else this.pushCompositionText(text);
      this.finishComposition();
    }
    this.reconcile();
  }

  /** Mirrors an IME-driven caret move (e.g. Gboard space-bar swipe) into the document. */
  syncSelectionToDocument(): void {
    if (this.composition || !this.mirror) return;
    const snap = this.snapshot();
    if (snap.value !== this.synced.value) return;
    if (snap.selStart === this.synced.selStart && snap.selEnd === this.synced.selEnd) return;
    this.adoptSurfaceSelection(this.mirror, snap);
  }

  private applyNativeEdit(): void {
    const steps = planSurfaceEdit(this.synced, this.snapshot());
    if (steps.length > 0) {
      this.clearQueuedNavigation();
      applyImeSteps(this.ih, this.mirror, steps, this.keyEvent);
    }
    this.reconcile();
  }

  /**
   * After a native edit the IME's caret is the truth while the document text matches the
   * surface (an autocorrect leaves the caret after the corrected word, not after the inserted
   * part). When the text differs, the document wins and the surface is rewritten.
   */
  private reconcile(): void {
    const snap = this.snapshot();
    const ctx = readMirrorContext(this.ih, this.mirror);
    if (!ctx || ctx.text !== snap.value) {
      this.syncFromDocument();
      return;
    }
    this.adoptSurfaceSelection(ctx, snap);
  }

  private adoptSurfaceSelection(ctx: MirrorContext, snap: SurfaceSnapshot): void {
    const from = utf16ToScalar(snap.value, snap.selStart);
    const to = utf16ToScalar(snap.value, snap.selEnd);
    const moved = ctx.selStart !== from || ctx.selEnd !== to;
    if (moved) selectInDocument(this.ih, ctx, from, to);
    this.mirror = { ...ctx, selStart: from, selEnd: to };
    this.synced = snap;
    if (moved) this.ih.updateCaret(true);
  }

  private beginComposition(head: string, tail: string): void {
    this.ih.textarea.value = '';
    this.ih.onCompositionStart();
    this.composition = { head, tail, text: '', accepted: this.ih.isComposing === true };
  }

  private pushCompositionText(text: string): void {
    const composition = this.composition;
    if (!composition || text === composition.text) return;
    composition.text = text;
    if (!composition.accepted || !this.ih.isComposing) return;
    this.ih.textarea.value = text;
    this.ih.onInput();
  }

  /** Commits a composition by hand, e.g. before a tap moves the document caret elsewhere. */
  forceCommit(): void {
    if (this.composition) this.finishComposition();
  }

  /**
   * Ends the upstream composition, which records the composed text as one undo step. The
   * synced snapshot becomes what the document now holds, so a stray later input is diffed
   * against the committed text instead of inserting it twice.
   */
  private finishComposition(): void {
    const composition = this.composition;
    if (!composition) return;
    this.composition = null;
    const committed = composition.accepted && this.ih.isComposing ? composition.text : '';
    const caret = composition.head.length + committed.length;
    this.synced = { value: composition.head + committed + composition.tail, selStart: caret, selEnd: caret };
    if (!composition.accepted) return;
    this.ih.textarea.value = composition.text;
    this.ih.onCompositionEnd();
    this.ih.textarea.value = '';
  }

  /**
   * The IME rewrote text outside the composing region (autocorrect, recomposing a committed
   * word). Commit what was composed, apply the removal as a normal edit, and continue composing
   * the newly inserted text from the change position.
   */
  private reanchorComposition(): void {
    const composition = this.composition;
    if (!composition) return;
    const before = composition.head + composition.text + composition.tail;
    this.finishComposition();
    const after = this.snapshot();
    const diff = findDiff(before, after.value, Math.min(composition.head.length, after.selEnd));
    if (!diff) {
      this.beginComposition(after.value.slice(0, after.selStart), after.value.slice(after.selEnd));
      return;
    }
    const from = utf16ToScalar(before, diff.from);
    const removed = scalarLength(diff.removed);
    if (this.mirror) {
      selectInDocument(this.ih, this.mirror, from, from + removed);
      if (removed > 0) pressDocumentKey(this.ih, 'Backspace', this.keyEvent);
    }
    this.beginComposition(after.value.slice(0, diff.from), after.value.slice(diff.from + diff.inserted.length));
    this.pushCompositionText(diff.inserted);
  }

  /** Drops a navigation key upstream queued for a compositionend that will never come. */
  private clearQueuedNavigation(): void {
    if (this.ih._pendingNavAfterIME) this.ih._pendingNavAfterIME = null;
  }
}
