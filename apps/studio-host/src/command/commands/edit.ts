import { editCommands as upstreamEditCommands } from '@/upstream/commands';
import type { CommandDef, CommandServices } from '@/upstream/commands';
import type { DocumentPosition } from '@/upstream/core';
import {
  pasteDataWithUpstreamHandler,
  prepareRhwpInternalClipboardHtml,
  readClipboardData,
  writeTextHtmlToClipboard,
} from '@/upstream/clipboard';
import { replaceUpstreamCommands } from '../replace-upstream-commands';
import {
  buildTableBlockPayload,
  buildWholeTablePayload,
  groupCellsByRow,
  readTableCells,
  type CellPathEntry,
  type TableLikeRef,
} from './table-clipboard';

type PictureLikeRef = {
  sec: number;
  ppi: number;
  ci: number;
  type?: string;
  cellPath?: CellPathEntry[];
};

type CellRange = {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
};

type HeaderFooterSelection = {
  start: { sectionIdx: number; isHeader: boolean; applyTo: string; paraIdx: number; charOffset: number };
  end: { paraIdx: number; charOffset: number };
};

type ClipboardInputHandler = {
  rhwpClipboardToken?: string | null;
  getSelection?: () => { start: DocumentPosition; end: DocumentPosition } | null;
  getNonEmptyHeaderFooterSelection?: () => HeaderFooterSelection | null;
  getSelectedCellRange?: () => CellRange | null;
  getCellTableContext?: () => TableLikeRef | null;
  deleteSelection?: () => void;
  performCopy?: () => void;
  performCut?: () => void;
  performDelete?: () => void;
  performPaste?: () => boolean | void | Promise<boolean | void>;
  cursor?: {
    isInHeaderFooter?: () => boolean;
    isInCellSelectionMode?: () => boolean;
    isInPictureObjectSelection?: () => boolean;
    isInTableObjectSelection?: () => boolean;
    getSelectedPictureRef?: () => PictureLikeRef | null;
    getSelectedTableRef?: () => TableLikeRef | null;
    getSelectedCellRange?: () => CellRange | null;
    getCellTableContext?: () => TableLikeRef | null;
    getExcludedCells?: () => Set<string>;
  };
};

type ClipboardAction = 'copy' | 'cut';

function overrideCommand(
  id: string,
  execute: CommandDef['execute'],
  canExecute?: CommandDef['canExecute'],
): CommandDef {
  const upstreamCommand = upstreamEditCommands.find((command) => command.id === id);
  if (!upstreamCommand) throw new Error(`Missing upstream edit command: ${id}`);
  return {
    ...upstreamCommand,
    ...(canExecute ? { canExecute } : {}),
    execute,
  };
}

function cellParaIndexOf(pos: DocumentPosition): number {
  return pos.cellParaIndex ?? pos.cellPath?.[pos.cellPath.length - 1]?.cellParaIndex ?? 0;
}

function copyCellSelectionToWasm(
  services: CommandServices,
  start: DocumentPosition,
  end: DocumentPosition,
): string {
  const startPara = cellParaIndexOf(start);
  const endPara = cellParaIndexOf(end);
  const wasm = services.wasm as unknown as {
    copySelectionInCell: Function;
    exportSelectionInCellHtml: Function;
    copySelectionInCellByPath?: Function;
    exportSelectionInCellHtmlByPath?: Function;
  };
  if (start.cellPath && start.cellPath.length > 1 && typeof wasm.copySelectionInCellByPath === 'function') {
    const pathJson = JSON.stringify(start.cellPath);
    wasm.copySelectionInCellByPath(
      start.sectionIndex,
      start.parentParaIndex!,
      pathJson,
      startPara,
      start.charOffset,
      endPara,
      end.charOffset,
    );
    try {
      return wasm.exportSelectionInCellHtmlByPath?.(
        start.sectionIndex,
        start.parentParaIndex!,
        pathJson,
        startPara,
        start.charOffset,
        endPara,
        end.charOffset,
      ) ?? '';
    } catch {
      return '';
    }
  }
  services.wasm.copySelectionInCell(
    start.sectionIndex,
    start.parentParaIndex!,
    start.controlIndex!,
    start.cellIndex!,
    start.cellParaIndex!,
    start.charOffset,
    end.cellParaIndex!,
    end.charOffset,
  );
  try {
    return services.wasm.exportSelectionInCellHtml(
      start.sectionIndex,
      start.parentParaIndex!,
      start.controlIndex!,
      start.cellIndex!,
      start.cellParaIndex!,
      start.charOffset,
      end.cellParaIndex!,
      end.charOffset,
    );
  } catch {
    return '';
  }
}

function copyBodySelectionToWasm(
  services: CommandServices,
  start: DocumentPosition,
  end: DocumentPosition,
): string {
  services.wasm.copySelection(
    start.sectionIndex,
    start.paragraphIndex,
    start.charOffset,
    end.paragraphIndex,
    end.charOffset,
  );
  try {
    return services.wasm.exportSelectionHtml(
      start.sectionIndex,
      start.paragraphIndex,
      start.charOffset,
      end.paragraphIndex,
      end.charOffset,
    );
  } catch {
    return '';
  }
}

function serializeSelection(selection: { start: DocumentPosition; end: DocumentPosition }): string {
  const keyForPosition = (position: DocumentPosition) => ({
    sectionIndex: position.sectionIndex,
    paragraphIndex: position.paragraphIndex,
    charOffset: position.charOffset,
    parentParaIndex: position.parentParaIndex,
    controlIndex: position.controlIndex,
    cellIndex: position.cellIndex,
    cellParaIndex: position.cellParaIndex,
    cellPath: position.cellPath,
    isTextBox: position.isTextBox,
  });
  return JSON.stringify({
    start: keyForPosition(selection.start),
    end: keyForPosition(selection.end),
  });
}

async function copyCellBlockSelection(
  services: CommandServices,
  inputHandler: ClipboardInputHandler,
): Promise<boolean> {
  const range = inputHandler.cursor?.getSelectedCellRange?.() ?? inputHandler.getSelectedCellRange?.();
  const tableCtx = inputHandler.cursor?.getCellTableContext?.() ?? inputHandler.getCellTableContext?.();
  const wasm = services.wasm as unknown as Record<string, Function> | undefined;
  if (!range || !tableCtx || !wasm) return false;

  const cells = readTableCells(wasm, tableCtx);
  const excluded = inputHandler.cursor?.getExcludedCells?.() ?? new Set<string>();
  const selected = cells.filter((cell) =>
    cell.row >= range.startRow &&
    cell.row <= range.endRow &&
    cell.col >= range.startCol &&
    cell.col <= range.endCol &&
    !excluded.has(`${cell.row},${cell.col}`) &&
    !excluded.has(String(cell.cellIdx)),
  );
  if (selected.length === 0) return false;

  const { tsv, html } = buildTableBlockPayload(groupCellsByRow(wasm, tableCtx, selected));

  let markedHtml = html;
  const fullTableSelected = selected.length === cells.length && excluded.size === 0;
  if (fullTableSelected && typeof wasm.copyControl === 'function') {
    const path = tableCtx.cellPath ?? [];
    const targetCi = path.length > 1 ? path[path.length - 1].controlIndex : tableCtx.ci;
    const ownerPathJson = path.length > 1 ? JSON.stringify(path.slice(0, -1)) : '';
    const res = wasm.copyControl(tableCtx.sec, tableCtx.ppi, targetCi, ownerPathJson);
    if (typeof res !== 'string' || JSON.parse(res).ok === true) {
      markedHtml = prepareRhwpInternalClipboardHtml(inputHandler, html, tsv);
    }
  } else {
    inputHandler.rhwpClipboardToken = null;
  }

  await writeTextHtmlToClipboard(tsv, markedHtml);
  return true;
}

async function copySelectedObjectControl(
  services: CommandServices,
  inputHandler: ClipboardInputHandler,
  isTable: boolean,
): Promise<boolean> {
  const wasm = services.wasm as unknown as {
    copyControl?: Function;
    exportControlHtml?: Function;
    getClipboardText?: () => string;
  } | undefined;
  const ref = isTable
    ? inputHandler.cursor?.getSelectedTableRef?.()
    : inputHandler.cursor?.getSelectedPictureRef?.();
  if (!ref || typeof wasm?.copyControl !== 'function') return false;

  const cellPath = ref.cellPath ?? [];
  const ci = isTable && cellPath.length > 1 ? cellPath[cellPath.length - 1].controlIndex : ref.ci;
  const cellPathJson = isTable
    ? (cellPath.length > 1 ? JSON.stringify(cellPath.slice(0, -1)) : '')
    : (cellPath.length > 0 ? JSON.stringify(cellPath) : '');

  const res = wasm.copyControl(ref.sec, ref.ppi, ci, cellPathJson);
  if (typeof res === 'string' && JSON.parse(res).ok !== true) return false;
  // Other apps get the table's cells (TSV + HTML table), not a "[표]" placeholder.
  const tablePayload = isTable ? buildWholeTablePayload(wasm as Record<string, unknown>, ref) : null;
  const text = tablePayload?.tsv || wasm.getClipboardText?.() || (isTable ? '[표]' : '[그림]');
  let html = '';
  try {
    html = wasm.exportControlHtml?.(ref.sec, ref.ppi, ci, cellPathJson) || '';
  } catch {
    html = '';
  }
  if (!html && tablePayload) html = tablePayload.html;
  const markedHtml = prepareRhwpInternalClipboardHtml(inputHandler, html, text);
  await writeTextHtmlToClipboard(text, markedHtml);
  return true;
}

async function writeHeaderFooterSelection(
  services: CommandServices,
  inputHandler: ClipboardInputHandler,
): Promise<boolean> {
  const sel = inputHandler.getNonEmptyHeaderFooterSelection?.();
  const wasm = services.wasm as unknown as { copySelectionInHeaderFooter?: Function } | undefined;
  if (!sel || typeof wasm?.copySelectionInHeaderFooter !== 'function') return false;
  const raw = wasm.copySelectionInHeaderFooter(
    sel.start.sectionIdx,
    sel.start.isHeader,
    sel.start.applyTo,
    sel.start.paraIdx,
    sel.start.charOffset,
    sel.end.paraIdx,
    sel.end.charOffset,
  );
  const parsed = typeof raw === 'string' ? JSON.parse(raw) : raw;
  if (parsed?.ok !== true) return false;
  const text = String(parsed.text ?? '');
  const markedHtml = prepareRhwpInternalClipboardHtml(inputHandler, '', text);
  await writeTextHtmlToClipboard(text, markedHtml);
  return true;
}

async function writeSelectedText(
  services: CommandServices,
  inputHandler: ClipboardInputHandler,
): Promise<string | null> {
  const selection = inputHandler.getSelection?.();
  if (!selection) return null;

  const html = selection.start.parentParaIndex !== undefined
    ? copyCellSelectionToWasm(services, selection.start, selection.end)
    : copyBodySelectionToWasm(services, selection.start, selection.end);
  const text = services.wasm.getClipboardText();
  const markedHtml = prepareRhwpInternalClipboardHtml(inputHandler, html, text);
  await writeTextHtmlToClipboard(text, markedHtml);
  return serializeSelection(selection);
}

function executeClipboardAction(
  services: CommandServices,
  action: ClipboardAction,
): void {
  const inputHandler = services.getInputHandler() as ClipboardInputHandler | null;
  if (!inputHandler) return;
  const label = action === 'cut' ? '오려 두기' : '복사하기';

  const context = services.getContext();
  if (context.inPictureObjectSelection || context.inTableObjectSelection) {
    const isTable = Boolean(context.inTableObjectSelection && !context.inPictureObjectSelection);
    const hasControlApi = typeof (services.wasm as { copyControl?: unknown } | undefined)?.copyControl === 'function';
    const hasRef = Boolean(isTable ? inputHandler.cursor?.getSelectedTableRef?.() : inputHandler.cursor?.getSelectedPictureRef?.());
    if (!hasControlApi || !hasRef) {
      if (action === 'cut') inputHandler.performCut?.();
      else inputHandler.performCopy?.();
      return;
    }
    void copySelectedObjectControl(services, inputHandler, isTable)
      .then((copied) => {
        if (action === 'cut' && copied) inputHandler.performDelete?.();
      })
      .catch((error) => {
        console.warn(`[edit:${action}] ${label} 실패:`, error);
      });
    return;
  }

  if (context.inCellSelectionMode || inputHandler.cursor?.isInCellSelectionMode?.()) {
    void copyCellBlockSelection(services, inputHandler)
      .then((copied) => {
        if (action === 'cut' && copied) inputHandler.performDelete?.();
      })
      .catch((error) => {
        console.warn(`[edit:${action}] ${label} 실패:`, error);
      });
    return;
  }

  if (inputHandler.cursor?.isInHeaderFooter?.() && inputHandler.getNonEmptyHeaderFooterSelection?.()) {
    void writeHeaderFooterSelection(services, inputHandler)
      .then((copied) => {
        if (action === 'cut' && copied) {
          if (typeof inputHandler.deleteSelection === 'function') inputHandler.deleteSelection();
          else inputHandler.performDelete?.();
        }
      })
      .catch((error) => {
        console.warn(`[edit:${action}] ${label} 실패:`, error);
      });
    return;
  }

  void writeSelectedText(services, inputHandler)
    .then((copiedSelection) => {
      const currentSelection = inputHandler.getSelection?.();
      if (
        action === 'cut' &&
        copiedSelection !== null &&
        currentSelection &&
        copiedSelection === serializeSelection(currentSelection)
      ) {
        inputHandler.performDelete?.();
      }
    })
    .catch((error) => {
      console.warn(`[edit:${action}] ${label} 실패:`, error);
    });
}

const canExecuteCut = (ctx: ReturnType<CommandServices['getContext']>) =>
  ctx.hasDocument &&
  !ctx.isFormMode &&
  (ctx.hasSelection || ctx.inCellSelectionMode || ctx.inPictureObjectSelection || ctx.inTableObjectSelection);

const canExecuteCopy = (ctx: ReturnType<CommandServices['getContext']>) =>
  ctx.hasDocument &&
  (ctx.hasSelection || ctx.inCellSelectionMode || ctx.inPictureObjectSelection || ctx.inTableObjectSelection);

const hopEditCommands: CommandDef[] = [
  overrideCommand('edit:cut', (services) => executeClipboardAction(services, 'cut'), canExecuteCut),
  overrideCommand('edit:copy', (services) => executeClipboardAction(services, 'copy'), canExecuteCopy),
  overrideCommand('edit:paste', (services) => {
    const inputHandler = services.getInputHandler() as ClipboardInputHandler | null;
    const pending = inputHandler?.performPaste?.();
    if (pending === false && inputHandler) {
      void readClipboardData()
        .then((data) => {
          pasteDataWithUpstreamHandler(inputHandler, data);
        })
        .catch((error) => {
          console.warn('[edit:paste] 붙이기 실패:', error);
        });
      return;
    }
    if (pending && typeof (pending as Promise<unknown>).then === 'function') {
      void Promise.resolve(pending).catch((error) => {
        console.warn('[edit:paste] 붙이기 실패:', error);
      });
    }
  }),
];

export const editCommands = replaceUpstreamCommands(upstreamEditCommands, hopEditCommands);
