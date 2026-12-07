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

type CellPathEntry = {
  controlIndex: number;
  cellIndex: number;
  cellParaIndex: number;
};

type PictureLikeRef = {
  sec: number;
  ppi: number;
  ci: number;
  type?: string;
  cellPath?: CellPathEntry[];
};

type TableLikeRef = {
  sec: number;
  ppi: number;
  ci: number;
  cellPath?: CellPathEntry[];
};

type CellRange = {
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
};

type CellBbox = {
  cellIdx: number;
  row: number;
  col: number;
  rowSpan?: number;
  colSpan?: number;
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

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function cellParaIndexOf(pos: DocumentPosition): number {
  return pos.cellParaIndex ?? pos.cellPath?.[pos.cellPath.length - 1]?.cellParaIndex ?? 0;
}

function withCellPathTarget(cellPath: CellPathEntry[], cellIndex: number, cellParaIndex = 0): CellPathEntry[] {
  const head = cellPath.slice(0, -1);
  const last = cellPath[cellPath.length - 1];
  return [...head, { ...last, cellIndex, cellParaIndex }];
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

function readCellText(
  wasm: Record<string, unknown>,
  ctx: TableLikeRef,
  cellIdx: number,
): string {
  const isNested = Boolean(ctx.cellPath && ctx.cellPath.length > 1);
  if (isNested) {
    const countFn = wasm.getCellParagraphCountByPath as Function | undefined;
    const lenFn = wasm.getCellParagraphLengthByPath as Function | undefined;
    const textFn = wasm.getTextInCellByPath as Function | undefined;
    if (!countFn || !lenFn || !textFn) return '';
    const count = Number(countFn.call(wasm, ctx.sec, ctx.ppi, JSON.stringify(withCellPathTarget(ctx.cellPath!, cellIdx))));
    const lines: string[] = [];
    for (let p = 0; p < count; p += 1) {
      const pathJson = JSON.stringify(withCellPathTarget(ctx.cellPath!, cellIdx, p));
      const len = Number(lenFn.call(wasm, ctx.sec, ctx.ppi, pathJson));
      lines.push(len > 0 ? String(textFn.call(wasm, ctx.sec, ctx.ppi, pathJson, 0, len) ?? '') : '');
    }
    return lines.join('\n');
  }
  const countFn = wasm.getCellParagraphCount as Function | undefined;
  const lenFn = wasm.getCellParagraphLength as Function | undefined;
  const textFn = wasm.getTextInCell as Function | undefined;
  if (!countFn || !lenFn || !textFn) return '';
  const count = Number(countFn.call(wasm, ctx.sec, ctx.ppi, ctx.ci, cellIdx));
  const lines: string[] = [];
  for (let p = 0; p < count; p += 1) {
    const len = Number(lenFn.call(wasm, ctx.sec, ctx.ppi, ctx.ci, cellIdx, p));
    lines.push(len > 0 ? String(textFn.call(wasm, ctx.sec, ctx.ppi, ctx.ci, cellIdx, p, 0, len) ?? '') : '');
  }
  return lines.join('\n');
}

function buildTableBlockPayload(cellsByRow: Map<number, Array<CellBbox & { text: string }>>): {
  tsv: string;
  html: string;
} {
  const sortedRows = [...cellsByRow.keys()].sort((a, b) => a - b);
  const tsvRows: string[] = [];
  const htmlRows: string[] = [];
  for (const row of sortedRows) {
    const cols = [...(cellsByRow.get(row) ?? [])].sort((a, b) => a.col - b.col);
    tsvRows.push(cols.map((cell) => cell.text.replace(/\r?\n/g, ' ')).join('\t'));
    const htmlCells = cols.map((cell) => {
      const colAttr = (cell.colSpan ?? 1) > 1 ? ` colspan="${cell.colSpan}"` : '';
      const rowAttr = (cell.rowSpan ?? 1) > 1 ? ` rowspan="${cell.rowSpan}"` : '';
      return `<td${colAttr}${rowAttr}>${escapeHtml(cell.text).replace(/\r?\n/g, '<br>')}</td>`;
    });
    htmlRows.push(`<tr>${htmlCells.join('')}</tr>`);
  }
  return {
    tsv: tsvRows.join('\n'),
    html: `<table><tbody>${htmlRows.join('')}</tbody></table>`,
  };
}

async function copyCellBlockSelection(
  services: CommandServices,
  inputHandler: ClipboardInputHandler,
): Promise<boolean> {
  const range = inputHandler.cursor?.getSelectedCellRange?.() ?? inputHandler.getSelectedCellRange?.();
  const tableCtx = inputHandler.cursor?.getCellTableContext?.() ?? inputHandler.getCellTableContext?.();
  const wasm = services.wasm as unknown as Record<string, Function> | undefined;
  if (!range || !tableCtx || !wasm) return false;

  const bboxes: CellBbox[] = tableCtx.cellPath && tableCtx.cellPath.length > 1
    ? (wasm.getTableCellBboxesByPath?.(tableCtx.sec, tableCtx.ppi, JSON.stringify(tableCtx.cellPath)) ?? [])
    : (wasm.getTableCellBboxes?.(tableCtx.sec, tableCtx.ppi, tableCtx.ci) ?? []);
  const uniqueByIdx = new Map<number, CellBbox>();
  for (const bbox of bboxes) {
    if (!uniqueByIdx.has(bbox.cellIdx)) uniqueByIdx.set(bbox.cellIdx, bbox);
  }
  const excluded = inputHandler.cursor?.getExcludedCells?.() ?? new Set<string>();
  const selected = [...uniqueByIdx.values()].filter((cell) =>
    cell.row >= range.startRow &&
    cell.row <= range.endRow &&
    cell.col >= range.startCol &&
    cell.col <= range.endCol &&
    !excluded.has(`${cell.row},${cell.col}`) &&
    !excluded.has(String(cell.cellIdx)),
  );
  if (selected.length === 0) return false;

  const cellsByRow = new Map<number, Array<CellBbox & { text: string }>>();
  for (const cell of selected) {
    const list = cellsByRow.get(cell.row) ?? [];
    list.push({ ...cell, text: readCellText(wasm, tableCtx, cell.cellIdx) });
    cellsByRow.set(cell.row, list);
  }
  const { tsv, html } = buildTableBlockPayload(cellsByRow);

  let markedHtml = html;
  const fullTableSelected = selected.length === uniqueByIdx.size && excluded.size === 0;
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
  const fallbackLabel = isTable ? '[표]' : '[그림]';
  const text = wasm.getClipboardText?.() || fallbackLabel;
  let html = '';
  try {
    html = wasm.exportControlHtml?.(ref.sec, ref.ppi, ci, cellPathJson) || '';
  } catch {
    html = '';
  }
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
