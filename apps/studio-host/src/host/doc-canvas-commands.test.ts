import { describe, expect, it } from 'vitest';
import { docCanvasCommands } from './doc-canvas-commands';

const byId = (id: string) => docCanvasCommands.find((c) => c.id === id)!;
const ctx = (hasDocument: boolean, inPictureObjectSelection: boolean) => ({ hasDocument, inPictureObjectSelection }) as never;

describe('document side canvas commands', () => {
  it('adds the three commands to the insert group, with labels', () => {
    expect(docCanvasCommands.map((c) => c.id)).toEqual(['insert:diagram', 'insert:chart', 'insert:graphic-edit']);
    for (const command of docCanvasCommands) expect(command.label.length).toBeGreaterThan(0);
  });

  it('insert commands stay executable without a document so a click can explain what to do', () => {
    expect(byId('insert:diagram').canExecute).toBeUndefined();
    expect(byId('insert:chart').canExecute).toBeUndefined();
  });

  it('Edit graphic needs a document AND a selected picture that carries a spec', () => {
    const edit = byId('insert:graphic-edit');
    expect(edit.canExecute?.(ctx(false, false))).toBe(false);
    expect(edit.canExecute?.(ctx(true, false))).toBe(false);
    // picture selected but no bridge / no spec behind it (nothing mounted in this node test)
    expect(edit.canExecute?.(ctx(true, true))).toBe(false);
  });
});
