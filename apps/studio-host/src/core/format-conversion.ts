export type ConvertibleFormat = 'hwp' | 'hwpx' | 'doc' | 'docx' | 'xls' | 'xlsx' | 'ppt' | 'pptx';

const COUNTERPART: Record<ConvertibleFormat, ConvertibleFormat> = {
  hwp: 'hwpx',
  hwpx: 'hwp',
  doc: 'docx',
  docx: 'doc',
  xls: 'xlsx',
  xlsx: 'xls',
  ppt: 'pptx',
  pptx: 'ppt',
};

/** What a conversion could not carry over; shown to the user, never dropped silently. */
export interface ConversionNotice {
  /** i18n key of the message */
  key: string;
  params?: Record<string, string | number>;
}

export interface ConversionResult {
  bytes: Uint8Array;
  fileName: string;
  notices: ConversionNotice[];
}

export function formatOfFileName(fileName: string): ConvertibleFormat | null {
  const ext = /\.([a-z]+)$/i.exec(fileName)?.[1]?.toLowerCase();
  return ext && ext in COUNTERPART ? (ext as ConvertibleFormat) : null;
}

export function counterpartFormat(format: ConvertibleFormat): ConvertibleFormat {
  return COUNTERPART[format];
}

export function renameToFormat(fileName: string, format: ConvertibleFormat): string {
  const base = fileName.replace(/\.[a-z]+$/i, '') || 'document';
  return `${base}.${format}`;
}
