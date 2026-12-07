import { insertCommands as upstreamInsertCommands } from '@/upstream/commands';
import type { CommandDef, CommandServices } from '@/upstream/commands';
import { showToast } from '@/upstream/ui';
import { detectDesktopPlatform } from '@/core/platform';
import { replaceUpstreamCommands } from '../replace-upstream-commands';
import { optimizeImageForDocument, type PreparedImage } from '../../core/image-optimizer';
import { t } from '../../hop-i18n';
import {
  applyMixedObjectZOrder,
  type ArrangeOperation,
  type ArrangeTargetRef,
  type ZOrderWasm,
} from '../../host/z-order';

interface CursorPositionLike {
  sectionIndex?: number;
  paragraphIndex?: number;
  charOffset?: number;
  parentParaIndex?: number;
  cellPath?: unknown[];
}

interface ImageInputHandler {
  enterImagePlacementMode(
    data: Uint8Array,
    ext: string,
    naturalWidth: number,
    naturalHeight: number,
    fileName?: string,
  ): void;
  insertDroppedImageAtClientPoint?(
    data: Uint8Array,
    ext: string,
    naturalWidth: number,
    naturalHeight: number,
    fileName: string,
    clientX: number,
    clientY: number,
  ): { ok: boolean; error?: string };
  executeOperation?: (desc: {
    kind: 'snapshot';
    operationType: string;
    operation: (wasm: Record<string, unknown>) => unknown;
  }) => void;
  getPosition?: () => CursorPositionLike;
  getCursorPosition?: () => CursorPositionLike;
  getSelectedPictureRef?: () => (ArrangeTargetRef & { headerFooter?: unknown; pageIndex?: number }) | null;
  renderPictureObjectSelection?: () => void;
  renderTableObjectSelection?: () => void;
  cursor?: {
    getPosition?: () => CursorPositionLike;
    getRect?: () => { pageIndex?: number } | null;
    getSelectedPictureRef?: () => (ArrangeTargetRef & { headerFooter?: unknown; pageIndex?: number }) | null;
    isInTableObjectSelection?: () => boolean;
    getSelectedTableRef?: () => { sec: number; ppi: number; ci: number; cellPath?: unknown[] } | null;
    enterPictureObjectSelectionDirect?: (...args: unknown[]) => void;
  };
}

function insertImageAtCurrentCaret(ih: ImageInputHandler, image: PreparedImage): boolean {
  if (typeof ih.insertDroppedImageAtClientPoint !== 'function' || typeof document === 'undefined') {
    return false;
  }

  const caretEl = document.querySelector<HTMLElement>('.caret');
  const caretRect = caretEl?.getBoundingClientRect();
  let clientX: number | undefined;
  let clientY: number | undefined;

  if (caretRect && (caretRect.width > 0 || caretRect.height > 0)) {
    clientX = caretRect.left + caretRect.width / 2;
    clientY = caretRect.top + caretRect.height / 2;
  } else {
    const container = document.getElementById('scroll-container');
    const containerRect = container?.getBoundingClientRect();
    if (containerRect && containerRect.width > 0 && containerRect.height > 0) {
      clientX = containerRect.left + containerRect.width / 2;
      clientY = containerRect.top + containerRect.height / 2;
    }
  }

  if (clientX === undefined || clientY === undefined) return false;
  const result = ih.insertDroppedImageAtClientPoint(
    image.data,
    image.ext,
    image.width,
    image.height,
    image.fileName,
    clientX,
    clientY,
  );
  return result.ok;
}

function insertFloatingImageAtViewport(
  services: CommandServices,
  ih: ImageInputHandler,
  image: PreparedImage,
): boolean {
  const wasm = services.wasm as unknown as {
    insertPicture?: Function;
    setPictureProperties?: Function;
    getPageDef?: (sec: number) => {
      width?: number;
      height?: number;
      marginLeft?: number;
      marginRight?: number;
      marginTop?: number;
      marginBottom?: number;
    };
    getPageControlLayout?: (page: number) => { controls?: Array<{ type?: string; cellPath?: unknown[]; headerFooter?: unknown }> };
  } | undefined;

  if (typeof wasm?.insertPicture !== 'function' || typeof ih.executeOperation !== 'function') {
    return insertImageAtCurrentCaret(ih, image);
  }

  const pos = ih.cursor?.getPosition?.() ?? ih.getPosition?.() ?? { sectionIndex: 0, paragraphIndex: 0, charOffset: 0 };
  const sec = pos.sectionIndex ?? 0;
  const paraIdx = pos.parentParaIndex !== undefined ? pos.parentParaIndex : (pos.paragraphIndex ?? 0);
  const charOffset = pos.parentParaIndex !== undefined ? 0 : (pos.charOffset ?? 0);
  const pageDef = wasm.getPageDef?.(sec);
  const pageWidth = Number(pageDef?.width ?? 59528);
  const pageHeight = Number(pageDef?.height ?? 84188);
  const marginLeft = Number(pageDef?.marginLeft ?? 8504);
  const marginRight = Number(pageDef?.marginRight ?? 8504);
  const marginTop = Number(pageDef?.marginTop ?? 8504);
  const marginBottom = Number(pageDef?.marginBottom ?? 8504);
  const contentWidth = Math.max(12000, pageWidth - marginLeft - marginRight);
  const contentHeight = Math.max(12000, pageHeight - marginTop - marginBottom);

  const rawW = Math.max(1, image.width) * 75;
  const rawH = Math.max(1, image.height) * 75;
  const maxWidthHwp = Math.max(6000, Math.min(Math.round(contentWidth * 0.65), 36000));
  const scale = Math.min(1, maxWidthHwp / rawW, (contentHeight * 0.6) / rawH);
  const widthHwp = Math.max(6000, Math.round(rawW * scale));
  const heightHwp = Math.max(4000, Math.round(rawH * scale));

  const curPage = ih.cursor?.getRect?.()?.pageIndex ?? 0;
  const pageControls = wasm.getPageControlLayout?.(curPage)?.controls ?? [];
  const existingCount = pageControls.filter(
    (c) => c.type === 'image' && (!c.cellPath || c.cellPath.length === 0) && !c.headerFooter,
  ).length;
  const step = (existingCount % 6) * 2100;
  const horzOffset = Math.min(marginLeft + 1500 + step, Math.max(marginLeft, pageWidth - marginRight - widthHwp));
  const vertOffset = Math.min(marginTop + 1500 + step, Math.max(marginTop, pageHeight - marginBottom - heightHwp));
  const desc = `그림입니다.\r\n원본 그림의 이름: ${image.fileName}\r\n원본 그림의 크기: 가로 ${image.width}pixel, 세로 ${image.height}pixel`;

  let insertedPara = paraIdx;
  let insertedCtrl: number | null = null;

  ih.executeOperation({
    kind: 'snapshot',
    operationType: 'insertPicture',
    operation: (opWasm) => {
      const picWasm = opWasm as {
        insertPicture?: (
          sec: number,
          paraIdx: number,
          charOffset: number,
          cellPathJson: string,
          data: Uint8Array,
          width: number,
          height: number,
          natW: number,
          natH: number,
          ext: string,
          desc: string,
          horzOffset: number,
          vertOffset: number,
        ) => { ok?: boolean; paraIdx?: number; controlIdx?: number; logicalOffset?: number };
        setPictureProperties?: (sec: number, para: number, ci: number, props: Record<string, unknown>) => unknown;
      };
      if (typeof picWasm.insertPicture !== 'function') return pos;
      const res = picWasm.insertPicture(
        sec,
        paraIdx,
        charOffset,
        '',
        image.data,
        widthHwp,
        heightHwp,
        image.width,
        image.height,
        image.ext,
        desc,
        horzOffset,
        vertOffset,
      );
      if (!res?.ok || typeof res.controlIdx !== 'number') {
        return pos;
      }
      insertedPara = res.paraIdx ?? paraIdx;
      insertedCtrl = res.controlIdx;
      picWasm.setPictureProperties?.(sec, insertedPara, insertedCtrl, {
        treatAsChar: false,
        vertRelTo: 'Paper',
        horzRelTo: 'Paper',
        vertAlign: 'Top',
        horzAlign: 'Left',
        textWrap: 'Square',
        allowOverlap: true,
        horzOffset,
        vertOffset,
        width: widthHwp,
        height: heightHwp,
      });
      return {
        sectionIndex: sec,
        paragraphIndex: insertedPara,
        charOffset: typeof res.logicalOffset === 'number' ? res.logicalOffset : charOffset + 1,
      };
    },
  });

  if (insertedCtrl === null) return false;
  ih.cursor?.enterPictureObjectSelectionDirect?.(
    sec,
    insertedPara,
    insertedCtrl,
    'image',
    undefined,
    undefined,
    undefined,
    undefined,
    undefined,
    undefined,
    false,
    curPage,
  );
  ih.renderPictureObjectSelection?.();
  services.eventBus.emit('picture-object-selection-changed', true);
  return true;
}

function createOptimizedImageCommand(services: CommandServices): void {
  const ih = services.getInputHandler() as ImageInputHandler | null;
  if (!ih) return;

  const isAndroid = detectDesktopPlatform() === 'android';
  const input = document.createElement('input');
  input.type = 'file';
  input.accept = isAndroid
    ? 'image/*'
    : 'image/png,image/jpeg,image/gif,image/bmp,image/webp,image/heic,image/heif';

  input.onchange = async () => {
    const file = input.files?.[0];
    if (!file) return;

    try {
      services.eventBus.emit('desktop-status', t('hop.status.optimizingImage'));
      const prepared = await optimizeImageForDocument(file, {
        maxEdgePx: isAndroid ? 1600 : 1920,
      });

      if (isAndroid && insertFloatingImageAtViewport(services, ih, prepared)) {
        services.refreshDocumentStatus();
        return;
      }

      ih.enterImagePlacementMode(
        prepared.data,
        prepared.ext,
        prepared.width,
        prepared.height,
        prepared.fileName,
      );
      services.refreshDocumentStatus();
      showToast({
        message: t('command.insert.execute.message'),
        durationMs: 3500,
      });
    } catch (error) {
      const msg = error instanceof Error ? error.message : String(error);
      console.warn('[insert:image] 이미지 준비 실패:', error);
      services.refreshDocumentStatus();
      showToast({
        message: t('command.insert.execute.message.x56c45a', { p1: msg }),
        durationMs: 6000,
      });
    }
  };

  input.click();
}

function executeArrangeCommand(services: CommandServices, operation: ArrangeOperation): void {
  const ih = services.getInputHandler() as ImageInputHandler | null;
  if (!ih) return;
  const picRef = ih.getSelectedPictureRef?.() ?? ih.cursor?.getSelectedPictureRef?.() ?? null;
  const tableRef = !picRef && ih.cursor?.isInTableObjectSelection?.()
    ? ih.cursor?.getSelectedTableRef?.() ?? null
    : null;
  const targetRef: ArrangeTargetRef | null = picRef
    ?? (tableRef ? { sec: tableRef.sec, ppi: tableRef.ppi, ci: tableRef.ci, type: 'table', cellPath: tableRef.cellPath } : null);
  if (!targetRef) return;

  if (typeof ih.executeOperation === 'function') {
    ih.executeOperation({
      kind: 'snapshot',
      operationType: 'changeZOrder',
      operation: (opWasm) => {
        applyMixedObjectZOrder(opWasm as unknown as ZOrderWasm, targetRef, operation);
        return ih.cursor?.getPosition?.() ?? ih.getCursorPosition?.() ?? {
          sectionIndex: targetRef.sec,
          paragraphIndex: targetRef.ppi,
          charOffset: 0,
        };
      },
    });
  } else {
    applyMixedObjectZOrder(services.wasm as unknown as ZOrderWasm, targetRef, operation);
  }

  if (picRef) {
    ih.cursor?.enterPictureObjectSelectionDirect?.(
      picRef.sec,
      picRef.ppi,
      picRef.ci,
      picRef.type,
      undefined,
      undefined,
      picRef.headerFooter,
      undefined,
      picRef.cellPath,
      undefined,
      undefined,
      picRef.pageIndex,
    );
    ih.renderPictureObjectSelection?.();
  } else if (tableRef) {
    ih.renderTableObjectSelection?.();
  }
}

function overrideInsertCommand(
  id: string,
  execute: CommandDef['execute'],
  canExecute?: CommandDef['canExecute'],
): CommandDef {
  const upstream = upstreamInsertCommands.find((cmd) => cmd.id === id);
  if (!upstream) {
    throw new Error(`Upstream insert command is missing: ${id}`);
  }
  return {
    ...upstream,
    ...(canExecute ? { canExecute } : {}),
    execute,
  };
}

const canArrangeObject = (ctx: ReturnType<CommandServices['getContext']>) =>
  ctx.hasDocument && !ctx.isFormMode && (ctx.inPictureObjectSelection || ctx.inTableObjectSelection);

const hopInsertCommands: CommandDef[] = [
  overrideInsertCommand('insert:image', (services) => createOptimizedImageCommand(services)),
  overrideInsertCommand('insert:arrange-front', (services) => executeArrangeCommand(services, 'front'), canArrangeObject),
  overrideInsertCommand('insert:arrange-forward', (services) => executeArrangeCommand(services, 'forward'), canArrangeObject),
  overrideInsertCommand('insert:arrange-backward', (services) => executeArrangeCommand(services, 'backward'), canArrangeObject),
  overrideInsertCommand('insert:arrange-back', (services) => executeArrangeCommand(services, 'back'), canArrangeObject),
];

export const insertCommands = replaceUpstreamCommands(upstreamInsertCommands, hopInsertCommands);
