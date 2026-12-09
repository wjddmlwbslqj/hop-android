/**
 * Test-only: a WasmBridge-shaped adapter over the real rhwp engine with exactly the surface the
 * document-graphics bridges use (insert/replace picture, split paragraph, snapshots) plus a history
 * harness that runs `executeOperation` descriptors through the REAL upstream SnapshotCommand /
 * CommandHistory (injected by the caller, because only *.test.ts files may import upstream code).
 */
import type { HwpDocument } from '@wasm/rhwp.js';

const parse = <T = any>(value: unknown): T => (typeof value === 'string' ? JSON.parse(value) : (value as T));

export interface CursorPos {
  sectionIndex: number;
  paragraphIndex: number;
  charOffset: number;
  parentParaIndex?: number;
  controlIndex?: number;
  cellIndex?: number;
  cellParaIndex?: number;
  cellPath?: Array<{ controlIndex: number; cellIndex: number; cellParaIndex: number }>;
}

export function createRealDocBridge(doc: HwpDocument) {
  return {
    doc,
    get pageCount() { return doc.pageCount(); },
    getSectionCount: () => doc.getSectionCount(),
    getParagraphCount: (sec: number) => doc.getParagraphCount(sec),
    getParagraphLength: (sec: number, para: number) => doc.getParagraphLength(sec, para),
    getTextRange: (sec: number, para: number, start: number, count: number) => doc.getTextRange(sec, para, start, count),
    getPageDef: (sec: number) => parse<Record<string, number>>(doc.getPageDef(sec)),
    insertText: (sec: number, para: number, off: number, text: string) => doc.insertText(sec, para, off, text),
    /** like WasmBridge.splitParagraph: returns the JSON text */
    splitParagraph: (sec: number, para: number, off: number): string => (doc as any).splitParagraph(sec, para, off, undefined),
    getLogicalLength: (sec: number, para: number): number => (doc as any).getLogicalLength(sec, para),
    textToLogicalOffset: (sec: number, para: number, off: number): number => (doc as any).textToLogicalOffset(sec, para, off),
    logicalToTextOffset: (sec: number, para: number, logical: number): number => (doc as any).logicalToTextOffset(sec, para, logical),
    getControlTextPositions: (sec: number, para: number): number[] => parse((doc as any).getControlTextPositions(sec, para)),
    createTable: (sec: number, para: number, off: number, rows: number, cols: number) =>
      parse<{ ok: boolean; paraIdx: number; controlIdx: number }>(doc.createTable(sec, para, off, rows, cols)),
    exportHwp: () => doc.exportHwp(),
    exportHwpx: () => doc.exportHwpx(),
    insertPicture: (
      sec: number, para: number, off: number, cellPath: string, data: Uint8Array, w: number, h: number,
      natW: number, natH: number, ext: string, desc = '', ox?: number, oy?: number,
    ) => parse(doc.insertPicture(sec, para, off, cellPath, data, w, h, natW, natH, ext, desc, ox, oy)),
    insertPictureInCell: (
      sec: number, para: number, off: number, cellPath: string, data: Uint8Array, w: number, h: number,
      natW: number, natH: number, ext: string, desc = '', ox?: number, oy?: number,
    ) => parse(doc.insertPictureInCell(sec, para, off, cellPath, data, w, h, natW, natH, ext, desc, ox, oy)),
    assignPictureImage: (
      sec: number, para: number, cellPath: string, ci: number, data: Uint8Array, natW: number, natH: number, ext: string,
    ) => parse(doc.assignPictureImage(sec, para, cellPath, ci, data, natW, natH, ext)),
    getPictureProperties: (sec: number, para: number, ci: number) => parse(doc.getPictureProperties(sec, para, ci)),
    setPictureProperties: (sec: number, para: number, ci: number, props: Record<string, unknown>) =>
      parse(doc.setPictureProperties(sec, para, ci, JSON.stringify(props))),
    getCellPicturePropertiesByPath: (sec: number, para: number, path: unknown[], ci: number) =>
      parse((doc as any).getCellPicturePropertiesByPath(sec, para, JSON.stringify(path), ci)),
    setCellPicturePropertiesByPath: (sec: number, para: number, path: unknown[], ci: number, props: Record<string, unknown>) =>
      parse((doc as any).setCellPicturePropertiesByPath(sec, para, JSON.stringify(path), ci, JSON.stringify(props))),
    deletePictureControl: (sec: number, para: number, ci: number) => parse(doc.deletePictureControl(sec, para, ci)),
    getControlImageData: (sec: number, para: number, cellPath: string, ci: number) => doc.getControlImageData(sec, para, cellPath, ci),
    getPageControlLayout: (page: number) => parse<{ controls: any[] }>(doc.getPageControlLayout(page)),
    snapshotCapacity: (): number => doc.snapshotCapacity(),
    saveSnapshot: () => doc.saveSnapshot(),
    restoreSnapshot: (id: number) => { doc.restoreSnapshot(id); },
    discardSnapshot: (id: number) => { doc.discardSnapshot(id); },
  };
}

export type RealDocBridge = ReturnType<typeof createRealDocBridge>;

interface HistoryLike {
  execute(command: unknown, wasm: unknown): CursorPos;
  undo(wasm: unknown): CursorPos | null;
  redo(wasm: unknown): CursorPos | null;
}

export interface HistoryClasses {
  CommandHistory: new () => HistoryLike;
  SnapshotCommand: new (
    operationType: string,
    cursorBefore: CursorPos,
    cursorAfter: CursorPos,
    operation: ((wasm: unknown) => CursorPos | null) | null,
  ) => unknown;
}

/** An input handler stand-in whose `executeOperation` has the same undo semantics as the real one. */
export function createHistoryInputHandler(
  classes: HistoryClasses,
  bridge: RealDocBridge,
  options: { cursor?: CursorPos; selectedPicture?: { sec: number; ppi: number; ci: number; type: 'image' } | null } = {},
) {
  const history = new classes.CommandHistory();
  const state = {
    cursor: options.cursor ?? ({ sectionIndex: 0, paragraphIndex: 0, charOffset: 0 } as CursorPos),
    selectedPicture: options.selectedPicture ?? null,
    operations: [] as string[],
    noOps: 0,
  };
  return {
    state,
    getPosition: () => state.cursor,
    getCursorPosition: () => state.cursor,
    getSelectedPictureRef: () => state.selectedPicture,
    executeOperation(desc: { kind: 'snapshot'; operationType: string; operation: (wasm: unknown) => CursorPos | null }) {
      state.operations.push(desc.operationType);
      const command = new classes.SnapshotCommand(desc.operationType, state.cursor, state.cursor, desc.operation);
      const after = history.execute(command, bridge);
      if ((command as { isNoOp?: () => boolean }).isNoOp?.()) {
        state.noOps += 1;
        return;
      }
      state.cursor = after;
    },
    undo: () => {
      const pos = history.undo(bridge);
      if (pos) state.cursor = pos;
      return pos;
    },
    redo: () => {
      const pos = history.redo(bridge);
      if (pos) state.cursor = pos;
      return pos;
    },
  };
}

export function paragraphTexts(bridge: RealDocBridge, sec = 0): string[] {
  const out: string[] = [];
  for (let p = 0; p < bridge.getParagraphCount(sec); p += 1) {
    const len = bridge.getParagraphLength(sec, p);
    out.push(len > 0 ? bridge.getTextRange(sec, p, 0, len) : '');
  }
  return out;
}

/** All body pictures of the document (sec 0), found through the page control layout. */
export function listPictures(bridge: RealDocBridge): Array<{ paraIdx: number; controlIdx: number; w: number; h: number }> {
  const found = new Map<string, { paraIdx: number; controlIdx: number; w: number; h: number }>();
  for (let page = 0; page < bridge.pageCount; page += 1) {
    for (const c of bridge.getPageControlLayout(page).controls) {
      if (c.type !== 'image' || (Array.isArray(c.cellPath) && c.cellPath.length > 0) || c.headerFooter) continue;
      found.set(`${c.paraIdx}:${c.controlIdx}`, { paraIdx: c.paraIdx, controlIdx: c.controlIdx, w: c.w, h: c.h });
    }
  }
  return [...found.values()];
}
