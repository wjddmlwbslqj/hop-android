import { afterEach, describe, expect, it, vi } from 'vitest';

const {
  prepareRhwpInternalClipboardHtml,
  writeTextHtmlToClipboard,
  readClipboardData,
  pasteDataWithUpstreamHandler,
} = vi.hoisted(() => ({
  writeTextHtmlToClipboard: vi.fn(),
  prepareRhwpInternalClipboardHtml: vi.fn((_handler, html: string) => `marked:${html}`),
  readClipboardData: vi.fn(),
  pasteDataWithUpstreamHandler: vi.fn(() => true),
}));

vi.mock('@/upstream/commands', () => ({
  editCommands: [
    { id: 'edit:cut', label: '오려 두기', execute: vi.fn() },
    { id: 'edit:copy', label: '복사하기', execute: vi.fn() },
    { id: 'edit:paste', label: '붙이기', execute: vi.fn() },
    { id: 'edit:find', label: '찾기', execute: vi.fn() },
  ],
}));

vi.mock('@/upstream/clipboard', () => ({
  prepareRhwpInternalClipboardHtml,
  writeTextHtmlToClipboard,
  readClipboardData,
  pasteDataWithUpstreamHandler,
}));

import { editCommands } from './edit';

const bodySelection = {
  start: { sectionIndex: 0, paragraphIndex: 1, charOffset: 2 },
  end: { sectionIndex: 0, paragraphIndex: 3, charOffset: 4 },
};

function command(id: string) {
  return editCommands.find((item) => item.id === id);
}

async function flushClipboardAction(): Promise<void> {
  await Promise.resolve();
  await Promise.resolve();
}

function textSelectionServices(overrides: Record<string, unknown> = {}) {
  const inputHandler = {
    getSelection: vi.fn(() => bodySelection),
    performDelete: vi.fn(),
  };
  const wasm = {
    copySelection: vi.fn(),
    exportSelectionHtml: vi.fn(() => '<b>selected</b>'),
    getClipboardText: vi.fn(() => 'selected'),
  };
  return {
    services: {
      getContext: () => ({ inPictureObjectSelection: false, inTableObjectSelection: false }),
      getInputHandler: () => inputHandler,
      wasm,
      ...overrides,
    },
    inputHandler,
    wasm,
  };
}

describe('edit command overrides', () => {
  afterEach(() => {
    vi.clearAllMocks();
    vi.restoreAllMocks();
  });

  it('writes a body text selection through the async Clipboard API', async () => {
    writeTextHtmlToClipboard.mockResolvedValue(undefined);
    const { services, wasm } = textSelectionServices();

    command('edit:copy')?.execute(services as never);
    await flushClipboardAction();

    expect(wasm.copySelection).toHaveBeenCalledWith(0, 1, 2, 3, 4);
    expect(prepareRhwpInternalClipboardHtml).toHaveBeenCalledWith(
      expect.anything(),
      '<b>selected</b>',
      'selected',
    );
    expect(writeTextHtmlToClipboard).toHaveBeenCalledWith('selected', 'marked:<b>selected</b>');
  });

  it('keeps plain-text copy available when optional HTML export fails', async () => {
    writeTextHtmlToClipboard.mockResolvedValue(undefined);
    const { services, wasm } = textSelectionServices();
    wasm.exportSelectionHtml.mockImplementation(() => {
      throw new Error('HTML export unavailable');
    });

    command('edit:copy')?.execute(services as never);
    await flushClipboardAction();

    expect(writeTextHtmlToClipboard).toHaveBeenCalledWith('selected', 'marked:');
  });

  it('uses the cell clipboard APIs for a table-cell text selection', async () => {
    writeTextHtmlToClipboard.mockResolvedValue(undefined);
    const cellSelection = {
      start: {
        sectionIndex: 0,
        paragraphIndex: 4,
        charOffset: 1,
        parentParaIndex: 4,
        controlIndex: 2,
        cellIndex: 3,
        cellParaIndex: 0,
      },
      end: {
        sectionIndex: 0,
        paragraphIndex: 4,
        charOffset: 5,
        parentParaIndex: 4,
        controlIndex: 2,
        cellIndex: 3,
        cellParaIndex: 1,
      },
    };
    const copySelectionInCell = vi.fn();
    const exportSelectionInCellHtml = vi.fn(() => '<table></table>');
    const services = {
      getContext: () => ({ inPictureObjectSelection: false, inTableObjectSelection: false }),
      getInputHandler: () => ({ getSelection: () => cellSelection }),
      wasm: {
        copySelectionInCell,
        exportSelectionInCellHtml,
        getClipboardText: () => 'cell text',
      },
    };

    command('edit:copy')?.execute(services as never);
    await flushClipboardAction();

    expect(copySelectionInCell).toHaveBeenCalledWith(0, 4, 2, 3, 0, 1, 1, 5);
    expect(exportSelectionInCellHtml).toHaveBeenCalledWith(0, 4, 2, 3, 0, 1, 1, 5);
    expect(writeTextHtmlToClipboard).toHaveBeenCalledWith('cell text', 'marked:<table></table>');
  });

  it('deletes a cut selection only after clipboard writing succeeds', async () => {
    writeTextHtmlToClipboard.mockResolvedValue(undefined);
    const { services, inputHandler } = textSelectionServices();

    command('edit:cut')?.execute(services as never);
    expect(inputHandler.performDelete).not.toHaveBeenCalled();
    await flushClipboardAction();

    expect(inputHandler.performDelete).toHaveBeenCalledOnce();
  });

  it('keeps the selection when clipboard writing fails', async () => {
    const error = new Error('clipboard denied');
    writeTextHtmlToClipboard.mockRejectedValue(error);
    const warning = vi.spyOn(console, 'warn').mockImplementation(() => undefined);
    const { services, inputHandler } = textSelectionServices();

    command('edit:cut')?.execute(services as never);
    await flushClipboardAction();

    expect(inputHandler.performDelete).not.toHaveBeenCalled();
    expect(warning).toHaveBeenCalledWith('[edit:cut] 오려 두기 실패:', error);
  });

  it('does not delete a different selection after an asynchronous cut', async () => {
    let finishWrite: (() => void) | undefined;
    writeTextHtmlToClipboard.mockImplementation(() => new Promise<void>((resolve) => {
      finishWrite = resolve;
    }));
    const { services, inputHandler } = textSelectionServices();

    command('edit:cut')?.execute(services as never);
    inputHandler.getSelection.mockReturnValue({
      start: { sectionIndex: 0, paragraphIndex: 5, charOffset: 0 },
      end: { sectionIndex: 0, paragraphIndex: 5, charOffset: 3 },
    });
    finishWrite?.();
    await flushClipboardAction();

    expect(inputHandler.performDelete).not.toHaveBeenCalled();
  });

  it('delegates object copy and cut to the upstream input handler paths', () => {
    const performCopy = vi.fn();
    const performCut = vi.fn();
    const services = {
      getContext: () => ({ inPictureObjectSelection: true, inTableObjectSelection: false }),
      getInputHandler: () => ({ performCopy, performCut }),
    };

    command('edit:copy')?.execute(services as never);
    command('edit:cut')?.execute(services as never);

    expect(performCopy).toHaveBeenCalledOnce();
    expect(performCut).toHaveBeenCalledOnce();
    expect(writeTextHtmlToClipboard).not.toHaveBeenCalled();
  });

  it('routes paste through the input handler instead of document.execCommand', () => {
    const performPaste = vi.fn();

    command('edit:paste')?.execute({ getInputHandler: () => ({ performPaste }) } as never);

    expect(performPaste).toHaveBeenCalledOnce();
  });

  it('handles asynchronous paste failures', async () => {
    const error = new Error('clipboard denied');
    const warning = vi.spyOn(console, 'warn').mockImplementation(() => undefined);

    command('edit:paste')?.execute({
      getInputHandler: () => ({ performPaste: vi.fn().mockRejectedValue(error) }),
    } as never);
    await flushClipboardAction();

    expect(warning).toHaveBeenCalledWith('[edit:paste] 붙이기 실패:', error);
  });

  it('keeps unrelated upstream edit commands available', () => {
    expect(editCommands.some((item) => item.id === 'edit:find')).toBe(true);
  });

  it('allows copy and cut during table cell block selection', () => {
    const copyCmd = command('edit:copy');
    const cutCmd = command('edit:cut');
    const ctx = {
      hasDocument: true,
      isFormMode: false,
      hasSelection: false,
      inCellSelectionMode: true,
      inPictureObjectSelection: false,
      inTableObjectSelection: false,
    };
    expect(copyCmd?.canExecute?.(ctx as never)).toBe(true);
    expect(cutCmd?.canExecute?.(ctx as never)).toBe(true);
    expect(cutCmd?.canExecute?.({ ...ctx, isFormMode: true } as never)).toBe(false);
  });

  it('uses copySelectionInCellByPath for nested cell selections', async () => {
    writeTextHtmlToClipboard.mockResolvedValue(undefined);
    const cellPath = [
      { controlIndex: 0, cellIndex: 1, cellParaIndex: 0 },
      { controlIndex: 2, cellIndex: 0, cellParaIndex: 1 },
    ];
    const copySelectionInCellByPath = vi.fn();
    const exportSelectionInCellHtmlByPath = vi.fn(() => '<span>nested</span>');
    const services = {
      getContext: () => ({ inPictureObjectSelection: false, inTableObjectSelection: false }),
      getInputHandler: () => ({
        getSelection: () => ({
          start: { sectionIndex: 0, paragraphIndex: 3, parentParaIndex: 3, charOffset: 0, cellPath },
          end: { sectionIndex: 0, paragraphIndex: 3, parentParaIndex: 3, charOffset: 4, cellPath },
        }),
      }),
      wasm: {
        copySelectionInCellByPath,
        exportSelectionInCellHtmlByPath,
        getClipboardText: () => 'nested',
      },
    };

    command('edit:copy')?.execute(services as never);
    await flushClipboardAction();

    expect(copySelectionInCellByPath).toHaveBeenCalledWith(0, 3, JSON.stringify(cellPath), 1, 0, 1, 4);
    expect(writeTextHtmlToClipboard).toHaveBeenCalledWith('nested', 'marked:<span>nested</span>');
  });

  it('copies multi-cell table block as TSV + HTML and deletes on cut after write succeeds', async () => {
    writeTextHtmlToClipboard.mockResolvedValue(undefined);
    const performDelete = vi.fn();
    const copyControl = vi.fn(() => '{"ok":true}');
    const inputHandler = {
      rhwpClipboardToken: 'old-token',
      performDelete,
      cursor: {
        isInCellSelectionMode: () => true,
        getSelectedCellRange: () => ({ startRow: 0, startCol: 0, endRow: 0, endCol: 1 }),
        getCellTableContext: () => ({ sec: 0, ppi: 2, ci: 0 }),
        getExcludedCells: () => new Set<string>(),
      },
    };
    const services = {
      getContext: () => ({ inCellSelectionMode: true, inPictureObjectSelection: false, inTableObjectSelection: false }),
      getInputHandler: () => inputHandler,
      wasm: {
        getTableCellBboxes: () => [
          { cellIdx: 0, row: 0, col: 0 },
          { cellIdx: 1, row: 0, col: 1 },
          { cellIdx: 2, row: 1, col: 0 },
        ],
        getCellParagraphCount: () => 1,
        getCellParagraphLength: (_s: number, _p: number, _c: number, cellIdx: number) => (cellIdx === 0 ? 1 : 2),
        getTextInCell: (_s: number, _p: number, _c: number, cellIdx: number) => (cellIdx === 0 ? 'A' : 'B1'),
        copyControl,
      },
    };

    command('edit:cut')?.execute(services as never);
    await flushClipboardAction();

    expect(copyControl).not.toHaveBeenCalled();
    expect(inputHandler.rhwpClipboardToken).toBeNull();
    expect(writeTextHtmlToClipboard).toHaveBeenCalledWith(
      'A\tB1',
      '<table><tbody><tr><td>A</td><td>B1</td></tr></tbody></table>',
    );
    expect(performDelete).toHaveBeenCalledOnce();
  });

  it('copies a whole-table object as TSV and an HTML table instead of a placeholder', async () => {
    writeTextHtmlToClipboard.mockResolvedValue(undefined);
    const texts: Record<number, string[]> = { 0: ['이름'], 1: ['값'], 2: ['A'], 3: ['1', '2'] };
    command('edit:copy')?.execute({
      getContext: () => ({ inPictureObjectSelection: false, inTableObjectSelection: true }),
      getInputHandler: () => ({ cursor: { getSelectedTableRef: () => ({ sec: 0, ppi: 1, ci: 2 }) } }),
      wasm: {
        copyControl: vi.fn(() => '{"ok":true}'),
        exportControlHtml: vi.fn(() => ''),
        getClipboardText: () => '',
        getTableCellBboxes: () => [
          { cellIdx: 0, row: 0, col: 0 }, { cellIdx: 1, row: 0, col: 1 },
          { cellIdx: 2, row: 1, col: 0 }, { cellIdx: 3, row: 1, col: 1 },
        ],
        getCellParagraphCount: (_s: number, _p: number, _c: number, cell: number) => texts[cell].length,
        getCellParagraphLength: (_s: number, _p: number, _c: number, cell: number, para: number) => texts[cell][para].length,
        getTextInCell: (_s: number, _p: number, _c: number, cell: number, para: number) => texts[cell][para],
      },
    } as never);
    await flushClipboardAction();

    expect(writeTextHtmlToClipboard).toHaveBeenCalledWith(
      '이름\t값\nA\t1 2',
      'marked:<table><tbody><tr><td>이름</td><td>값</td></tr><tr><td>A</td><td>1<br>2</td></tr></tbody></table>',
    );
  });

  it('copies whole-table object selection via copyControl and header/footer selections', async () => {
    writeTextHtmlToClipboard.mockResolvedValue(undefined);
    const copyControl = vi.fn(() => '{"ok":true}');
    const exportControlHtml = vi.fn(() => '<table><tr><td>T</td></tr></table>');
    command('edit:copy')?.execute({
      getContext: () => ({ inPictureObjectSelection: false, inTableObjectSelection: true }),
      getInputHandler: () => ({
        cursor: {
          getSelectedTableRef: () => ({ sec: 0, ppi: 1, ci: 2 }),
        },
      }),
      wasm: {
        copyControl,
        exportControlHtml,
        getClipboardText: () => 'T',
      },
    } as never);
    await flushClipboardAction();

    expect(copyControl).toHaveBeenCalledWith(0, 1, 2, '');
    expect(writeTextHtmlToClipboard).toHaveBeenCalledWith('T', 'marked:<table><tr><td>T</td></tr></table>');

    const copySelectionInHeaderFooter = vi.fn(() => ({ ok: true, text: '머리글' }));
    command('edit:copy')?.execute({
      getContext: () => ({ inPictureObjectSelection: false, inTableObjectSelection: false }),
      getInputHandler: () => ({
        cursor: { isInHeaderFooter: () => true },
        getNonEmptyHeaderFooterSelection: () => ({
          start: { sectionIdx: 0, isHeader: true, applyTo: 'Both', paraIdx: 0, charOffset: 0 },
          end: { paraIdx: 0, charOffset: 3 },
        }),
      }),
      wasm: { copySelectionInHeaderFooter },
    } as never);
    await flushClipboardAction();

    expect(copySelectionInHeaderFooter).toHaveBeenCalledWith(0, true, 'Both', 0, 0, 0, 3);
    expect(writeTextHtmlToClipboard).toHaveBeenLastCalledWith('머리글', 'marked:');
  });

  it('falls back to async readClipboardData when performPaste returns false', async () => {
    readClipboardData.mockResolvedValue({ text: '붙여넣기', html: '<b>붙여넣기</b>' });
    const ih = { performPaste: vi.fn(() => false) };

    command('edit:paste')?.execute({ getInputHandler: () => ih } as never);
    await flushClipboardAction();

    expect(readClipboardData).toHaveBeenCalledOnce();
    expect(pasteDataWithUpstreamHandler).toHaveBeenCalledWith(ih, {
      text: '붙여넣기',
      html: '<b>붙여넣기</b>',
    });
  });
});
