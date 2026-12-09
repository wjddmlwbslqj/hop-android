/**
 * Pictures for the side canvas: file picker, drag and drop, paste. Files are downscaled/re-encoded like pictures that go
 * into a document (`optimizeImageForDocument`), then kept as small inline data URLs inside the diagram.
 */
import { optimizeImageForDocument } from '../../core/image-optimizer';
import { bytesToDataUrl } from '../ui/svg-raster';

const MAX_FILE_BYTES = 25 * 1024 * 1024;
/** One drop or paste adds at most this many pictures. */
export const MAX_PICTURES_PER_DROP = 6;
const MIME_BY_EXT: Record<string, string> = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', webp: 'image/webp' };

export interface PictureData {
  dataUrl: string;
  mime: string;
  width: number;
  height: number;
  name: string;
}

export function isImageFile(file: File | null | undefined): file is File {
  return Boolean(file) && /^image\/(png|jpe?g|gif|webp|bmp)$/i.test(file!.type);
}

/** Image files out of a FileList / DataTransfer list, capped. */
export function imageFilesOf(files: ArrayLike<File> | null | undefined): File[] {
  return Array.from(files ?? []).filter(isImageFile).slice(0, MAX_PICTURES_PER_DROP);
}

/** Decodes, downsizes and inlines one picture; null when the browser cannot read it. */
export async function readPictureFile(file: File): Promise<PictureData | null> {
  if (!isImageFile(file) || file.size > MAX_FILE_BYTES) return null;
  try {
    const prepared = await optimizeImageForDocument(file, { maxEdgePx: 1000, jpegQuality: 0.82, maxPassthroughBytes: 0 });
    const mime = MIME_BY_EXT[prepared.ext.toLowerCase()];
    if (!mime || prepared.width <= 0 || prepared.height <= 0) return null;
    return { dataUrl: bytesToDataUrl(prepared.data, mime), mime, width: prepared.width, height: prepared.height, name: prepared.fileName };
  } catch {
    return null;
  }
}
