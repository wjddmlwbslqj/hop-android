import { describe, expect, it } from 'vitest';
import { isImeKey, typeToEditStart } from './sheet-type-to-edit';

describe('typeToEditStart', () => {
  it('keeps the printable character of a plain key', () => {
    expect(typeToEditStart({ key: 'a' })).toBe('a');
    expect(typeToEditStart({ key: '=' })).toBe('=');
  });

  it('opens an empty editor for IME and Android keyboard keys (composition delivers the text)', () => {
    expect(typeToEditStart({ key: 'Process', keyCode: 229 })).toBe('');
    expect(typeToEditStart({ key: 'Unidentified', keyCode: 229 })).toBe('');
    expect(typeToEditStart({ key: 'ㅎ', isComposing: true })).toBe('');
  });

  it('starts nothing for shortcuts and named keys', () => {
    expect(typeToEditStart({ key: 'c', ctrlKey: true })).toBeNull();
    expect(typeToEditStart({ key: 'v', metaKey: true })).toBeNull();
    expect(typeToEditStart({ key: 'F5' })).toBeNull();
    expect(typeToEditStart({ key: 'Process', keyCode: 229, altKey: true })).toBeNull();
  });
});

describe('isImeKey', () => {
  it('treats Enter during composition as an IME key, plain Enter not', () => {
    expect(isImeKey({ key: 'Enter', isComposing: true })).toBe(true);
    expect(isImeKey({ key: 'Enter', keyCode: 229 })).toBe(true);
    expect(isImeKey({ key: 'Enter', keyCode: 13 })).toBe(false);
  });
});
