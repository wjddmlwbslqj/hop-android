import type { DocModel, ListDefinition } from '../model';
import { WarningSink } from '../warnings';
import { childElements } from '../xml';
import { readBlocks } from './body';
import { ImageCollector, type ReaderContext } from './context';
import { readDocumentSections } from './document';
import { NotesFlattener } from './notes';
import { NumberingDefinitions } from './numbering';
import { DocxPackage } from './package';
import { StyleSheet } from './styles';
import { ThemeFonts } from './theme';

export interface DocxReadResult {
  model: DocModel;
  warnings: WarningSink;
}

/** Parses DOCX bytes into the format-neutral model with fully resolved formatting. */
export function readDocx(bytes: Uint8Array, warnings = new WarningSink()): DocxReadResult {
  const pkg = DocxPackage.open(bytes);
  const documentPath = pkg.documentPath;
  if (!pkg.has(documentPath)) throw new Error('DOCX_INVALID');
  const styles = new StyleSheet(pkg.xml(pkg.relatedPart(documentPath, '/styles') ?? 'word/styles.xml'));
  const numberingRoot = pkg.xml(pkg.relatedPart(documentPath, '/numbering') ?? 'word/numbering.xml');
  const notes = new NotesFlattener((kind) => warnings.add(kind === 'footnote' ? 'docx:footnotes-flattened' : 'docx:endnotes-flattened'));
  const ctx: ReaderContext = {
    pkg,
    styles,
    numbering: new NumberingDefinitions(numberingRoot, (styleId) => styles.numberingStyleNumId(styleId)),
    theme: ThemeFonts.fromXml(pkg.xml(pkg.relatedPart(documentPath, '/theme') ?? 'word/theme/theme1.xml')),
    warnings,
    images: new ImageCollector(pkg, warnings),
    lists: new Map<string, ListDefinition>(),
    notes,
    fieldStack: [],
    readBlocks: (container, scope) => readBlocks(container, ctx, scope),
  };
  const sections = readDocumentSections(ctx);
  if (hasComments(pkg, documentPath)) warnings.add('docx:comments-dropped');
  const noteBlocks = notes.noteBlocks(ctx);
  if (noteBlocks.length > 0) sections[sections.length - 1].blocks.push(...noteBlocks);
  return {
    model: { sections, lists: [...ctx.lists.values()], images: ctx.images.assets },
    warnings,
  };
}

function hasComments(pkg: DocxPackage, documentPath: string): boolean {
  const part = pkg.relatedPart(documentPath, '/comments');
  const root = part ? pkg.xml(part) : null;
  return root !== null && childElements(root, 'w:comment').length > 0;
}
