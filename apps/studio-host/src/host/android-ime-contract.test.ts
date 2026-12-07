import { describe, expect, it } from 'vitest';
import inputHandlerSource from '@upstream/engine/input-handler.ts?raw';
import inputHandlerTextSource from '@upstream/engine/input-handler-text.ts?raw';
import { InputHandler } from '@/upstream/editor';

/**
 * The Android IME surface drives upstream InputHandler members that are TypeScript-private
 * (android-ime-document.ts `ImeInputHandler`). Re-check these after `pnpm upstream:update`.
 */
describe('upstream InputHandler contract for the Android IME surface', () => {
  it('keeps the prototype methods the surface calls', () => {
    const proto = InputHandler.prototype as unknown as Record<string, unknown>;
    for (const member of [
      'onInput',
      'onCompositionStart',
      'onCompositionEnd',
      'onKeyDown',
      'handleDocumentNavigationKey',
      'updateCaret',
      'isActive',
      'focus',
    ]) {
      expect(typeof proto[member], member).toBe('function');
    }
  });

  it('keeps the instance fields the surface reads or shadows', () => {
    for (const field of [
      /private textarea: HTMLTextAreaElement;/,
      /private cursor: CursorState;/,
      /private isComposing = false;/,
      /private _pendingNavAfterIME: /,
      /private _lastComposedText = '';/,
      /private _imeNavigationGuard = new ImeNavigationGuard\(\);/,
      /this\.onKeyDownBound = this\.onKeyDown\.bind\(this\);/,
      /this\.onCopyBound = this\.onCopy\.bind\(this\);/,
      /this\.onCutBound = this\.onCut\.bind\(this\);/,
      /this\.onPasteBound = this\.onPaste\.bind\(this\);/,
      /this\.onInputBlurBound = /,
    ]) {
      expect(inputHandlerSource).toMatch(field);
    }
  });

  it('keeps the composition model: the register value is the composing text only', () => {
    // onInput replaces [compositionAnchor, compositionLength) with the register value while
    // composing, and inserts the register value as a command otherwise.
    expect(inputHandlerTextSource).toMatch(/this\.replaceTextAtRaw\(anchor, this\.compositionLength, text\)/);
    expect(inputHandlerTextSource).toMatch(/const text = normalizeTextNewlines\(this\.textarea\.value\);/);
    expect(inputHandlerTextSource).toMatch(/new InsertTextCommand\(insertPos, text,/);
  });
});
