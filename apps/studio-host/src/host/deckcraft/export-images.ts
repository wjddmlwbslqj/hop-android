import type { CommandDef } from '@/upstream/commands';
import { showToast } from '@/upstream/ui';
import { openOrShareFileOnAndroid } from '../../core/android-bridge';
import { writeZipEntries } from '../../core/docx/zip';
import { detectDesktopPlatform } from '../../core/platform';
import { t } from '../../hop-i18n';

export interface ExportImagesWasmLike {
  readonly pageCount: number;
  getPageInfo(pageIndex: number): { width: number; height: number };
  renderPageToCanvasFiltered(
    pageIndex: number,
    canvas: HTMLCanvasElement,
    scale: number,
    filter?: string,
    mode?: string,
  ): void;
  getSourceFileName?: () => string | null;
}

export async function buildSlidesZip(
  pages: ReadonlyArray<{ name: string; pngBytes: Uint8Array }>,
): Promise<Uint8Array> {
  return writeZipEntries(pages.map((p) => ({ name: p.name, data: p.pngBytes })));
}

function baseDocName(wasm: ExportImagesWasmLike): string {
  const raw = wasm.getSourceFileName?.()?.trim() || 'document';
  return raw.replace(/\.(hwp|hwpx|docx|md|markdown|txt)$/i, '') || 'document';
}

function triggerDownload(bytes: Uint8Array, fileName: string, mimeType: string): void {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  const blob = new Blob([copy], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  a.click();
  window.setTimeout(() => URL.revokeObjectURL(url), 4000);
}

async function canvasToPngBytes(canvas: HTMLCanvasElement): Promise<Uint8Array> {
  return new Promise<Uint8Array>((resolve, reject) => {
    canvas.toBlob((blob) => {
      if (!blob) {
        reject(new Error('Failed to encode PNG slide image'));
        return;
      }
      void blob.arrayBuffer().then((buf) => resolve(new Uint8Array(buf)), reject);
    }, 'image/png');
  });
}

export async function exportDocumentPagesAsImages(wasm: ExportImagesWasmLike): Promise<{
  fileName: string;
  count: number;
}> {
  const total = wasm.pageCount;
  if (total <= 0) throw new Error(t('hop.deck.noPagesToExport'));

  const base = baseDocName(wasm);
  const rendered: Array<{ name: string; pngBytes: Uint8Array }> = [];
  const canvas = document.createElement('canvas');

  for (let i = 0; i < total; i += 1) {
    wasm.renderPageToCanvasFiltered(i, canvas, 2, 'all', 'screen');
    const pngBytes = await canvasToPngBytes(canvas);
    const num = String(i + 1).padStart(3, '0');
    rendered.push({ name: `page-${num}.png`, pngBytes });
  }

  const isSingle = rendered.length === 1;
  const outBytes = isSingle ? rendered[0].pngBytes : await buildSlidesZip(rendered);
  const fileName = isSingle ? `${base}.png` : `${base}-slides.zip`;
  const mime = isSingle ? 'image/png' : 'application/zip';

  if (detectDesktopPlatform() === 'android' && openOrShareFileOnAndroid(outBytes, fileName, mime, 'share')) {
    return { fileName, count: rendered.length };
  }
  triggerDownload(outBytes, fileName, mime);
  return { fileName, count: rendered.length };
}

export const exportImagesCommand: CommandDef = {
  id: 'file:export-images',
  label: t('hop.menu.exportImages'),
  canExecute: (ctx) => ctx.hasDocument,
  async execute(services) {
    const wasm = services.wasm as unknown as ExportImagesWasmLike;
    try {
      const { fileName, count } = await exportDocumentPagesAsImages(wasm);
      showToast({ message: t('hop.deck.exportedImages', { fileName, count: String(count) }) });
    } catch (error) {
      console.error('[export] page images failed:', error);
      showToast({ message: t('hop.slideExport.errFailed') });
    }
  },
};
