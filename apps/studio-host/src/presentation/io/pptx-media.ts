/**
 * Image parts of a PPTX (pure apart from the injected rasterizer): which bytes may be stored under which extension and
 * content type, and how a data URL becomes such a part.
 *
 * The extension is decided by the BYTES (magic numbers), never by the declared MIME type, so SVG text can not end up as
 * `image1.png`. Formats PowerPoint opens natively are stored as they are; everything else the browser can show (SVG,
 * AVIF, ICO, ...) is rasterized to PNG by the caller-supplied `rasterize`. Nothing is ever written without a content
 * type: an image that can not be stored is reported to the caller instead.
 */

export type MediaExt = 'png' | 'jpeg' | 'gif' | 'bmp' | 'tiff' | 'webp' | 'emf' | 'wmf';

export const MEDIA_CONTENT_TYPES: Readonly<Record<MediaExt, string>> = {
  png: 'image/png',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  tiff: 'image/tiff',
  webp: 'image/webp',
  emf: 'image/x-emf',
  wmf: 'image/x-wmf',
};

/** Kinds of image bytes the writer tells apart; `svg` and `other` are never stored as they are. */
export type SniffedImage = MediaExt | 'svg' | 'other';

const startsWith = (bytes: Uint8Array, signature: readonly number[], offset = 0): boolean =>
  signature.every((value, i) => bytes[offset + i] === value);

const ascii = (bytes: Uint8Array, start: number, end: number): string => {
  let out = '';
  for (let i = start; i < Math.min(end, bytes.length); i += 1) out += String.fromCharCode(bytes[i]);
  return out;
};

/** The image format of `bytes` by magic number. SVG is recognised by an `<svg` root within the first 4 KiB. */
export function sniffImage(bytes: Uint8Array): SniffedImage {
  if (startsWith(bytes, [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])) return 'png';
  if (startsWith(bytes, [0xff, 0xd8, 0xff])) return 'jpeg';
  if (ascii(bytes, 0, 4) === 'GIF8') return 'gif';
  if (ascii(bytes, 0, 2) === 'BM' && bytes.length > 26) return 'bmp';
  if (startsWith(bytes, [0x49, 0x49, 0x2a, 0x00]) || startsWith(bytes, [0x4d, 0x4d, 0x00, 0x2a])) return 'tiff';
  if (ascii(bytes, 0, 4) === 'RIFF' && ascii(bytes, 8, 12) === 'WEBP') return 'webp';
  if (startsWith(bytes, [0x01, 0x00, 0x00, 0x00]) && ascii(bytes, 40, 44) === ' EMF') return 'emf';
  if (startsWith(bytes, [0xd7, 0xcd, 0xc6, 0x9a])) return 'wmf';
  const head = new TextDecoder().decode(bytes.subarray(0, 4096));
  return /<svg[\s>]/i.test(head) ? 'svg' : 'other';
}

export interface DecodedDataUrl {
  mime: string;
  bytes: Uint8Array;
}

function base64ToBytes(payload: string): Uint8Array | null {
  try {
    const bin = atob(payload.replace(/\s+/g, ''));
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i += 1) bytes[i] = bin.charCodeAt(i);
    return bytes;
  } catch {
    return null;
  }
}

/** `data:<mime>[;param]*[;base64],<payload>` (base64 or percent-encoded text, e.g. an inline SVG). Null when malformed. */
export function decodeImageDataUrl(dataUrl: string): DecodedDataUrl | null {
  const match = /^data:([^,;]*)((?:;[^,;]*)*),(.*)$/s.exec(String(dataUrl ?? '').trim());
  if (!match) return null;
  const mime = match[1].trim().toLowerCase();
  const isBase64 = match[2].toLowerCase().split(';').includes('base64');
  if (isBase64) {
    const bytes = base64ToBytes(match[3]);
    return bytes && bytes.length > 0 ? { mime, bytes } : null;
  }
  try {
    const bytes = new TextEncoder().encode(decodeURIComponent(match[3]));
    return bytes.length > 0 ? { mime, bytes } : null;
  } catch {
    return null;
  }
}

/**
 * Draws an image the file format can not hold (SVG, AVIF, ICO, ...) into a PNG of `widthPx` x `heightPx`; null when the
 * environment can not (no canvas, undecodable). `mime` is `image/svg+xml` for SVG, else the declared type.
 */
export type ImageRasterizer = (source: { bytes: Uint8Array; mime: string }, widthPx: number, heightPx: number) => Promise<Uint8Array | null>;

export interface StoredImage {
  ext: MediaExt;
  bytes: Uint8Array;
}

/**
 * The part to store for `dataUrl`, or null when it can not be stored faithfully (undecodable data, a format neither
 * PowerPoint nor the rasterizer handles). `widthPx` / `heightPx` size the PNG made from an SVG or other non-native image.
 */
export async function prepareImagePart(
  dataUrl: string,
  size: { widthPx: number; heightPx: number },
  rasterize: ImageRasterizer | undefined,
): Promise<StoredImage | null> {
  const decoded = decodeImageDataUrl(dataUrl);
  if (!decoded) return null;
  const kind = sniffImage(decoded.bytes);
  if (kind !== 'svg' && kind !== 'other') return { ext: kind, bytes: decoded.bytes };
  const mime = kind === 'svg' ? 'image/svg+xml' : decoded.mime;
  const png = rasterize ? await rasterize({ bytes: decoded.bytes, mime }, size.widthPx, size.heightPx) : null;
  return png && sniffImage(png) === 'png' ? { ext: 'png', bytes: png } : null;
}

const EXT_TO_MIME: Readonly<Record<string, string>> = {
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  bmp: 'image/bmp',
  tif: 'image/tiff',
  tiff: 'image/tiff',
  webp: 'image/webp',
  svg: 'image/svg+xml',
  emf: 'image/x-emf',
  wmf: 'image/x-wmf',
};

/** MIME type of a media part by its file extension, or undefined for an extension no browser or PowerPoint image uses. */
export function mimeForMediaPath(path: string): string | undefined {
  const ext = /\.([a-z0-9]+)$/i.exec(path)?.[1].toLowerCase();
  return ext && Object.hasOwn(EXT_TO_MIME, ext) ? EXT_TO_MIME[ext] : undefined;
}

/** Formats a browser `<img>` can not draw but that are kept in the file as they are (so a re-save loses nothing). */
export function isBrowserRenderable(mime: string): boolean {
  return mime !== 'image/x-emf' && mime !== 'image/x-wmf' && mime !== 'image/tiff';
}
