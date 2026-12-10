import type { ConversionNotice } from '../format-conversion';
import { DEFAULT_DOCX_PAGE_SETUP, type DocxBlock, type DocxDocument, type DocxParagraph } from '../docx/docx-model';
import type { DocParagraph, DocReadStats, DocRun } from './doc-model';

/** DocxDocument for the HOP DOCX import pipeline; .doc paragraphs carry no style beyond the run flags. */
export function docParagraphsToDocxDocument(paragraphs: DocParagraph[]): DocxDocument {
  const blocks: DocxBlock[] = paragraphs.map((paragraph) => ({
    kind: 'paragraph',
    style: paragraph.pageBreakBefore ? { pageBreakBefore: true } : {},
    runs: paragraph.runs.map((run) => ({
      text: run.text,
      style: { ...(run.bold ? { bold: true } : {}), ...(run.italic ? { italic: true } : {}), ...(run.underline ? { underline: true } : {}) },
    })),
  }));
  return { pageSetup: { ...DEFAULT_DOCX_PAGE_SETUP }, blocks };
}

/** What the plain-text .doc reader leaves behind, one notice per kind of loss. */
export function docReadNotices(stats: DocReadStats): ConversionNotice[] {
  const notices: ConversionNotice[] = [{ key: 'hop.docLegacy.readKeepsTextOnly' }];
  if (stats.tableCells > 0) notices.push({ key: 'hop.docLegacy.readTablesAsText', params: { count: stats.tableCells } });
  if (stats.pictures > 0) notices.push({ key: 'hop.docLegacy.readPicturesDropped', params: { count: stats.pictures } });
  if (stats.fields > 0) notices.push({ key: 'hop.docLegacy.readFieldsAsResult', params: { count: stats.fields } });
  if (stats.hasHeadersOrNotes || stats.noteReferences > 0) notices.push({ key: 'hop.docLegacy.readNotesDropped' });
  return notices;
}

interface FlattenStats {
  tables: number;
  pictures: number;
}

function toDocParagraph(paragraph: DocxParagraph, stats: FlattenStats): DocParagraph {
  const runs: DocRun[] = [];
  for (const run of paragraph.runs) {
    if (run.image) stats.pictures += 1;
    if (!run.text) continue;
    runs.push({ text: run.text, bold: run.style.bold, italic: run.style.italic, underline: run.style.underline });
  }
  return { runs, ...(paragraph.style.pageBreakBefore ? { pageBreakBefore: true } : {}) };
}

/** Flattens a parsed DOCX into .doc paragraphs; table cells become consecutive paragraphs. */
export function docxDocumentToDocParagraphs(doc: DocxDocument): { paragraphs: DocParagraph[]; notices: ConversionNotice[] } {
  const stats: FlattenStats = { tables: 0, pictures: 0 };
  const paragraphs: DocParagraph[] = [];
  for (const block of doc.blocks) {
    if (block.kind === 'paragraph') {
      paragraphs.push(toDocParagraph(block, stats));
      continue;
    }
    stats.tables += 1;
    for (const cell of block.rows.flatMap((row) => row.cells)) {
      if (!cell.mergedSkip) cell.paragraphs.forEach((p) => paragraphs.push(toDocParagraph(p, stats)));
    }
  }
  const notices: ConversionNotice[] = [{ key: 'hop.docLegacy.writeKeepsTextAndEmphasis' }];
  if (stats.tables > 0) notices.push({ key: 'hop.docLegacy.writeTablesFlattened', params: { count: stats.tables } });
  if (stats.pictures > 0) notices.push({ key: 'hop.docLegacy.writePicturesDropped', params: { count: stats.pictures } });
  return { paragraphs, notices };
}
