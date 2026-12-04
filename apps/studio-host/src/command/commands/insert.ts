import { insertCommands as upstreamInsertCommands } from '@/upstream/commands';
import type { CommandDef, CommandServices } from '@/upstream/commands';
import { showToast } from '@/upstream/ui';
import { detectDesktopPlatform } from '@/core/platform';
import { replaceUpstreamCommands } from '../replace-upstream-commands';
import { optimizeImageForDocument, type PreparedImage } from '../../core/image-optimizer';
import { t } from '../../hop-i18n';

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

      if (isAndroid && insertImageAtCurrentCaret(ih, prepared)) {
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

const upstreamInsertImage = upstreamInsertCommands.find((cmd) => cmd.id === 'insert:image');
if (!upstreamInsertImage) {
  throw new Error('Upstream insert command is missing: insert:image');
}

const hopInsertCommands: CommandDef[] = [
  {
    ...upstreamInsertImage,
    execute: (services) => {
      createOptimizedImageCommand(services);
    },
  },
];

export const insertCommands = replaceUpstreamCommands(upstreamInsertCommands, hopInsertCommands);
