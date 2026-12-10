import { t } from '../../hop-i18n';
import { parseDocxBytes, type DocxDocument } from '../docx';
import { renameToFormat, type ConversionNotice, type ConversionResult } from '../format-conversion';
import { docParagraphsToDocxDocument, docReadNotices, docxDocumentToDocParagraphs } from './doc-docx-model';
import { writeDocParagraphsAsDocx } from './doc-docx-write';
import { DocReadError, isDocBytes, readDoc, type DocReadResult } from './doc-read';
import { writeDoc } from './doc-write';

export { isDocBytes, DocReadError };

const READ_ERROR_KEYS: Record<DocReadError['reason'], string> = {
  notWord97: 'hop.docLegacy.errorNotWord97',
  encrypted: 'hop.docLegacy.errorEncrypted',
  corrupt: 'hop.docLegacy.errorCorrupt',
};

function readDocOrThrow(bytes: Uint8Array): DocReadResult {
  try {
    return readDoc(bytes);
  } catch (error) {
    if (error instanceof DocReadError) throw new Error(t(READ_ERROR_KEYS[error.reason]));
    throw new Error(t('hop.docLegacy.errorCorrupt'));
  }
}

/** Reads a Word 97-2003 .doc for the DOCX import pipeline; throws a translated Error when it cannot. */
export function readDocAsDocxDocument(bytes: Uint8Array): { document: DocxDocument; notices: ConversionNotice[] } {
  const { paragraphs, stats } = readDocOrThrow(bytes);
  return { document: docParagraphsToDocxDocument(paragraphs), notices: docReadNotices(stats) };
}

/** .doc → .docx: keeps text, paragraph and page breaks; the notices list everything else. */
export async function docToDocx(bytes: Uint8Array, name: string): Promise<ConversionResult> {
  const { paragraphs, stats } = readDocOrThrow(bytes);
  return {
    bytes: await writeDocParagraphsAsDocx(paragraphs),
    fileName: renameToFormat(name, 'docx'),
    notices: docReadNotices(stats),
  };
}

/** .docx → genuine Word 97-2003 binary .doc: keeps text, paragraph and page breaks, bold / italic / underline. */
export async function docxToDoc(docxBytes: Uint8Array, name: string): Promise<ConversionResult> {
  const { paragraphs, notices } = docxDocumentToDocParagraphs(await parseDocxBytes(docxBytes));
  return { bytes: writeDoc(paragraphs), fileName: renameToFormat(name, 'doc'), notices };
}
