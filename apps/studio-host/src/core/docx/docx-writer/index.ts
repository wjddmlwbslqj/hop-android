// DocModel -> DOCX (WordprocessingML) package. Formatting is written as direct
// properties on paragraphs and runs (the model is fully resolved); styles.xml
// only carries document defaults plus the built-in styles Word expects.

import type { DocModel } from '../model';
import type { WarningSink } from '../warnings';
import { writeBlockList } from './blocks';
import { createCounter, Relationships, type DocxWriterContext } from './context';
import { baseCharFormat } from './base-format';
import { buildDocument } from './document';
import { CONTENT_TYPES, REL_TYPES } from './namespaces';
import { NotesCollector, noteSettings } from './notes';
import { buildNumbering } from './numbering';
import { buildPackage, mediaEntries, type PackagePart } from './package';
import { HeaderFooterParts } from './section';
import { buildSettings, buildStyles } from './styles';

const NOTE_KINDS = ['footnote', 'endnote'] as const;

export function writeDocx(model: DocModel, warnings: WarningSink): Uint8Array {
  const baseChar = baseCharFormat(model);
  const numbering = buildNumbering(model.lists, baseChar);
  const media = mediaEntries(model.images);
  const notes = new NotesCollector();
  const ctx: DocxWriterContext = {
    baseChar,
    media,
    numIds: numbering.numIds,
    notes,
    warnings,
    nextDrawingId: createCounter(1),
    writeBlocks: (blocks, scope) => writeBlockList(blocks, scope, ctx),
  };
  const documentRels = new Relationships();
  documentRels.add(REL_TYPES.styles, 'styles.xml');
  documentRels.add(REL_TYPES.settings, 'settings.xml');
  if (numbering.root) documentRels.add(REL_TYPES.numbering, 'numbering.xml');
  const stories = new HeaderFooterParts(ctx, documentRels);
  const document = buildDocument(model.sections, ctx, documentRels, stories);
  const noteParts = NOTE_KINDS.flatMap((kind) => notes.part(kind, ctx, documentRels) ?? []);
  const parts: PackagePart[] = [
    { path: 'word/document.xml', contentType: CONTENT_TYPES.document, root: document, rels: documentRels },
    { path: 'word/styles.xml', contentType: CONTENT_TYPES.styles, root: buildStyles(baseChar) },
    {
      path: 'word/settings.xml',
      contentType: CONTENT_TYPES.settings,
      root: buildSettings(NOTE_KINDS.filter((kind) => notes.has(kind)).map(noteSettings)),
    },
    ...(numbering.root ? [{ path: 'word/numbering.xml', contentType: CONTENT_TYPES.numbering, root: numbering.root }] : []),
    ...stories.parts,
    ...noteParts,
  ];
  return buildPackage(parts, media);
}
