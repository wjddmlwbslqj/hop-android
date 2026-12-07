import type { ImageFormat } from '../model';

export interface PixelSize {
  width: number;
  height: number;
}

/** Reads pixel dimensions from PNG/JPEG/GIF/BMP headers; null when the header is unreadable. */
export function imagePixelSize(bytes: Uint8Array, format: ImageFormat): PixelSize | null {
  try {
    switch (format) {
      case 'png': return bytes.length >= 24 ? { width: readUint32BE(bytes, 16), height: readUint32BE(bytes, 20) } : null;
      case 'gif': return bytes.length >= 10 ? { width: readUint16LE(bytes, 6), height: readUint16LE(bytes, 8) } : null;
      case 'bmp': return bytes.length >= 26 ? { width: Math.abs(readInt32LE(bytes, 18)), height: Math.abs(readInt32LE(bytes, 22)) } : null;
      case 'jpeg': return jpegSize(bytes);
      default: return null;
    }
  } catch {
    return null;
  }
}

function jpegSize(bytes: Uint8Array): PixelSize | null {
  let offset = 2;
  while (offset + 9 < bytes.length) {
    if (bytes[offset] !== 0xff) {
      offset += 1;
      continue;
    }
    const marker = bytes[offset + 1];
    const length = readUint16BE(bytes, offset + 2);
    const isStartOfFrame = marker >= 0xc0 && marker <= 0xcf && marker !== 0xc4 && marker !== 0xc8 && marker !== 0xcc;
    if (isStartOfFrame) return { height: readUint16BE(bytes, offset + 5), width: readUint16BE(bytes, offset + 7) };
    if (length < 2) return null;
    offset += 2 + length;
  }
  return null;
}

function readUint16BE(bytes: Uint8Array, offset: number): number {
  return (bytes[offset] << 8) | bytes[offset + 1];
}

function readUint16LE(bytes: Uint8Array, offset: number): number {
  return bytes[offset] | (bytes[offset + 1] << 8);
}

function readUint32BE(bytes: Uint8Array, offset: number): number {
  return ((bytes[offset] << 24) >>> 0) + (bytes[offset + 1] << 16) + (bytes[offset + 2] << 8) + bytes[offset + 3];
}

function readInt32LE(bytes: Uint8Array, offset: number): number {
  return bytes[offset] | (bytes[offset + 1] << 8) | (bytes[offset + 2] << 16) | (bytes[offset + 3] << 24);
}
