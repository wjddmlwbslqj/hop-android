/**
 * Text encoding of an opened CSV/TSV file. Korean spreadsheet users often get CSV files written in the
 * legacy CP949 (EUC-KR superset) encoding; decoding those as UTF-8 turns every Hangul cell into U+FFFD
 * and the damage is then saved back. Detection order: UTF-8 BOM, strict UTF-8, strict CP949, and only
 * then a lossy UTF-8 decode that the caller must announce (`ambiguous`).
 */
export type CsvEncoding = 'utf-8' | 'cp949';

export interface DecodedCsv {
  text: string;
  encoding: CsvEncoding;
  /** Neither encoding decoded cleanly: the text holds replacement characters; let the user choose. */
  ambiguous: boolean;
}

const UTF8_BOM = [0xef, 0xbb, 0xbf];

function hasUtf8Bom(bytes: Uint8Array): boolean {
  return bytes.length >= 3 && UTF8_BOM.every((b, i) => bytes[i] === b);
}

function tryDecode(label: string, bytes: Uint8Array): string | null {
  try {
    return new TextDecoder(label, { fatal: true }).decode(bytes);
  } catch {
    return null;
  }
}

/** Decodes with an explicit encoding (the user's manual choice); invalid bytes become U+FFFD. */
export function decodeCsvAs(bytes: Uint8Array, encoding: CsvEncoding): string {
  if (encoding === 'cp949') return new TextDecoder('euc-kr').decode(bytes);
  // The decoder strips a leading BOM by default.
  return new TextDecoder('utf-8').decode(bytes);
}

export function decodeCsvBytes(bytes: Uint8Array): DecodedCsv {
  if (hasUtf8Bom(bytes)) return { text: decodeCsvAs(bytes, 'utf-8'), encoding: 'utf-8', ambiguous: false };
  const utf8 = tryDecode('utf-8', bytes);
  if (utf8 !== null) return { text: utf8, encoding: 'utf-8', ambiguous: false };
  const cp949 = tryDecode('euc-kr', bytes);
  if (cp949 !== null) return { text: cp949, encoding: 'cp949', ambiguous: false };
  return { text: decodeCsvAs(bytes, 'utf-8'), encoding: 'utf-8', ambiguous: true };
}

/** CSV bytes for export; `bom` prefixes the UTF-8 byte order mark that older spreadsheet apps need. */
export function encodeCsvText(text: string, bom: boolean): Uint8Array {
  const body = new TextEncoder().encode(text);
  if (!bom) return body;
  const out = new Uint8Array(body.length + UTF8_BOM.length);
  out.set(UTF8_BOM, 0);
  out.set(body, UTF8_BOM.length);
  return out;
}
