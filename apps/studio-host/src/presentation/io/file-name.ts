/**
 * The one sanitizer for every file name HOP offers or writes for an export (pure, no DOM).
 *
 * A name is safe when it is never empty, never a path, never a Windows device name (with or without an
 * extension), has no control / bidi / zero-width characters, no trailing dots or spaces, is NFC (so the byte
 * budget holds on HFS+/APFS too) and fits the 255 BYTE limit of ext4, APFS and Android storage (UTF-8
 * bytes, never a split code point). Used by the PPTX / Markdown / handout / PNG-ZIP exporters and by the
 * document -> deck flow.
 */

/** NAME_MAX of ext4, APFS and the Android storage layer, in UTF-8 bytes. */
export const MAX_FILE_NAME_BYTES = 255;

// C0/C1 controls, DEL, zero-width + bidi marks/embeddings/isolates, word joiner & invisible operators, line/paragraph
// separators, soft hyphen, Arabic letter mark, Mongolian vowel separator, BOM, interlinear annotation, noncharacters.
// eslint-disable-next-line no-control-regex
const FORBIDDEN_CHARS = /[\\/:*?"<>|\u0000-\u001f\u007f-\u009f\u00ad\u061c\u180e\u200b-\u200f\u2028-\u202e\u2060-\u2069\ufeff\ufff9-\ufffb\ufffe\uffff]/g;
const DEVICE_NAME = /^(con|prn|aux|nul|conin\$|conout\$|clock\$|com[1-9\u00b9\u00b2\u00b3]|lpt[1-9\u00b9\u00b2\u00b3])$/i;
const PRESENTATION_EXT = /\.(pptx?|ppsx?|potx?)$/i;

const encoder = new TextEncoder();

export function utf8ByteLength(text: string): number {
  return encoder.encode(text).length;
}

/** The longest prefix of `text` of at most `maxBytes` UTF-8 bytes and `maxChars` code points; a code point is never split. */
export function clipUtf8(text: string, maxBytes: number, maxChars = Number.POSITIVE_INFINITY): string {
  let bytes = 0;
  let chars = 0;
  let out = '';
  for (const ch of text) {
    const size = ch.codePointAt(0)! < 0x80 ? 1 : encoder.encode(ch).length;
    if (bytes + size > maxBytes || chars + 1 > maxChars) break;
    bytes += size;
    chars += 1;
    out += ch;
  }
  return out;
}

/** Lone UTF-16 surrogates cannot be encoded as UTF-8; they become `_` (iterating by code point keeps valid pairs together). */
function replaceLoneSurrogates(text: string): string {
  let out = '';
  for (const ch of text) out += ch.length === 1 && ch >= '\ud800' && ch <= '\udfff' ? '_' : ch;
  return out;
}

/** "Q3 plan.pptx" -> "Q3 plan". */
export function stripPresentationExtension(name: string): string {
  return name.replace(PRESENTATION_EXT, '');
}

/** Windows treats `CON`, `con.txt`, `Con .txt` and `COM¹` as the device, whatever follows the first dot. */
export function isReservedDeviceName(name: string): boolean {
  return DEVICE_NAME.test(name.split('.')[0].trimEnd());
}

export interface FileBaseLimits {
  /** UTF-8 bytes the stem may take; callers subtract the bytes of everything they append (default 255). */
  maxBytes?: number;
  maxChars?: number;
}

/**
 * A safe file name STEM (no extension): never empty (`fallback` is returned instead), never a path, never longer
 * than `limits.maxBytes` UTF-8 bytes. A presentation extension at the end of `raw` is dropped.
 */
export function sanitizeFileBase(raw: string, fallback: string, limits: FileBaseLimits = {}): string {
  const maxBytes = Math.max(1, Math.trunc(limits.maxBytes ?? MAX_FILE_NAME_BYTES));
  const cleaned = replaceLoneSurrogates(stripPresentationExtension(String(raw ?? '')).normalize('NFC'))
    .replace(FORBIDDEN_CHARS, '_')
    .replace(/\s+/g, ' ')
    .trim();
  const name = clipUtf8(cleaned, maxBytes, limits.maxChars).replace(/^[.\s]+|[.\s]+$/g, '');
  if (name === '' || /^_+$/.test(name)) return fallback;
  return isReservedDeviceName(name) ? clipUtf8(`_${name}`, maxBytes).replace(/[.\s]+$/g, '') : name;
}

/**
 * `stem` + `suffix` + `.ext` with the stem clipped so that the whole name stays within 255 bytes. Returns '' when
 * nothing usable is left and `fallback` is ''.
 */
export function fileNameWithinLimit(raw: string, fallback: string, ext: string, suffix = ''): string {
  const overhead = utf8ByteLength(`${suffix}.${ext}`);
  const stem = sanitizeFileBase(raw, fallback, { maxBytes: MAX_FILE_NAME_BYTES - overhead });
  return stem === '' ? '' : `${stem}${suffix}.${ext}`;
}
