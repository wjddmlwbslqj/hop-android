/**
 * "Bring to front / send to back" commands for pictures, shapes and tables. The engine work lives
 * in host/z-order.ts; this module resolves the selection, runs the change as one undo step,
 * explains when nothing can change, and keeps the (possibly re-anchored) object selected.
 */
import type { CommandServices } from '@/upstream/commands';
import { showToast } from '@/upstream/ui';
import { t } from '../../hop-i18n';
import {
  applyMixedObjectZOrder,
  canAttemptArrange,
  prepareArrange,
  type ArrangeOperation,
  type ArrangeResult,
  type ArrangeTargetRef,
  type ZOrderWasm,
} from '../../host/z-order';

type PictureRef = ArrangeTargetRef & { headerFooter?: unknown; pageIndex?: number };

interface CursorPositionLike {
  sectionIndex?: number;
  paragraphIndex?: number;
  charOffset?: number;
}

export interface ArrangeInputHandler {
  executeOperation?: (desc: {
    kind: 'snapshot';
    operationType: string;
    operation: (wasm: Record<string, unknown>) => unknown;
  }) => void;
  getCursorPosition?: () => CursorPositionLike;
  getSelectedPictureRef?: () => PictureRef | null;
  renderPictureObjectSelection?: () => void;
  renderTableObjectSelection?: () => void;
  cursor?: {
    getPosition?: () => CursorPositionLike;
    getSelectedPictureRef?: () => PictureRef | null;
    isInTableObjectSelection?: () => boolean;
    getSelectedTableRef?: () => { sec: number; ppi: number; ci: number; cellPath?: unknown[] } | null;
    enterPictureObjectSelectionDirect?: (...args: unknown[]) => void;
  };
}

const REASON_MESSAGES: Record<string, string> = {
  plane: 'hop.arrange.plane',
  flow: 'hop.arrange.flow',
  inline: 'hop.arrange.inline',
  tied: 'hop.arrange.unavailable',
  unsupported: 'hop.arrange.unavailable',
  mismatch: 'hop.arrange.unavailable',
};

function resolveTarget(ih: ArrangeInputHandler): { target: ArrangeTargetRef; picture: PictureRef | null } | null {
  const picture = ih.getSelectedPictureRef?.() ?? ih.cursor?.getSelectedPictureRef?.() ?? null;
  if (picture) return { target: picture, picture };
  if (!ih.cursor?.isInTableObjectSelection?.()) return null;
  const table = ih.cursor.getSelectedTableRef?.() ?? null;
  if (!table) return null;
  return { target: { sec: table.sec, ppi: table.ppi, ci: table.ci, type: 'table', cellPath: table.cellPath }, picture: null };
}

function runArrange(services: CommandServices, ih: ArrangeInputHandler, target: ArrangeTargetRef, op: ArrangeOperation): ArrangeResult {
  const wasm = services.wasm as unknown as ZOrderWasm;
  if (!canAttemptArrange(wasm, target, op)) {
    const prep = prepareArrange(wasm, target, op);
    return 'desired' in prep ? { ok: true, moved: false } : prep;
  }
  if (typeof ih.executeOperation !== 'function') return applyMixedObjectZOrder(wasm, target, op);
  const holder: { result: ArrangeResult } = { result: { ok: false, moved: false, reason: 'unsupported' } };
  ih.executeOperation({
    kind: 'snapshot',
    operationType: 'changeZOrder',
    operation: (opWasm) => {
      holder.result = applyMixedObjectZOrder(opWasm as unknown as ZOrderWasm, target, op);
      return ih.cursor?.getPosition?.() ?? ih.getCursorPosition?.() ?? {
        sectionIndex: target.sec,
        paragraphIndex: target.ppi,
        charOffset: 0,
      };
    },
  });
  return holder.result;
}

function explain(result: ArrangeResult): void {
  // "already" needs no message; "plane" is ok (nothing to do) but the user expected a change.
  if (!result.reason || result.reason === 'already') return;
  const key = result.moved && !result.ok ? 'hop.arrange.partial' : REASON_MESSAGES[result.reason];
  if (key) showToast({ message: t(key), durationMs: 4000 });
}

function reselect(ih: ArrangeInputHandler, picture: PictureRef | null, result: ArrangeResult): void {
  if (!picture) {
    ih.renderTableObjectSelection?.();
    return;
  }
  const ppi = result.ref?.ppi ?? picture.ppi;
  const ci = result.ref?.ci ?? picture.ci;
  ih.cursor?.enterPictureObjectSelectionDirect?.(
    picture.sec, ppi, ci, picture.type, undefined, undefined, picture.headerFooter,
    undefined, picture.cellPath, undefined, undefined, picture.pageIndex,
  );
  ih.renderPictureObjectSelection?.();
}

export function executeArrangeCommand(services: CommandServices, operation: ArrangeOperation): void {
  const ih = services.getInputHandler() as ArrangeInputHandler | null;
  if (!ih) return;
  const resolved = resolveTarget(ih);
  if (!resolved) return;
  const result = runArrange(services, ih, resolved.target, operation);
  explain(result);
  reselect(ih, resolved.picture, result);
}

export const canArrangeObject = (ctx: ReturnType<CommandServices['getContext']>) =>
  ctx.hasDocument && !ctx.isFormMode && (ctx.inPictureObjectSelection || ctx.inTableObjectSelection);
