import type { Block } from '../model';
import { el, type XmlElement } from '../xml';
import { Relationships, type DocxWriterContext, type NoteSink } from './context';
import { CONTENT_TYPES, REL_TYPES, WORD_PART_NAMESPACES } from './namespaces';
import type { StoryPart } from './section';

type NoteKind = 'footnote' | 'endnote';

const NOTE_NAMES: Record<NoteKind, { root: string; item: string; ref: string }> = {
  footnote: { root: 'w:footnotes', item: 'w:footnote', ref: 'w:footnoteRef' },
  endnote: { root: 'w:endnotes', item: 'w:endnote', ref: 'w:endnoteRef' },
};

/** Collects foot/endnote bodies while the main document is written; ids start at 1 (-1/0 are separators). */
export class NotesCollector implements NoteSink {
  private readonly bodies: Record<NoteKind, Block[][]> = { footnote: [], endnote: [] };

  add(kind: NoteKind, blocks: Block[]): number {
    this.bodies[kind].push(blocks);
    return this.bodies[kind].length;
  }

  has(kind: NoteKind): boolean {
    return this.bodies[kind].length > 0;
  }

  /** `word/footnotes.xml` / `word/endnotes.xml`, or null when there are no notes of that kind. */
  part(kind: NoteKind, ctx: DocxWriterContext, documentRels: Relationships): StoryPart | null {
    if (!this.has(kind)) return null;
    const names = NOTE_NAMES[kind];
    const rels = new Relationships();
    const notes = this.bodies[kind].map((blocks, index) => el(names.item, { 'w:id': index + 1 }, noteContent(blocks, names.ref, ctx, rels)));
    const fileName = `${kind}s.xml`;
    documentRels.add(REL_TYPES[`${kind}s`], fileName);
    return {
      path: `word/${fileName}`,
      contentType: CONTENT_TYPES[`${kind}s`],
      root: el(names.root, { ...WORD_PART_NAMESPACES }, [
        separator(names.item, 'separator', -1),
        separator(names.item, 'continuationSeparator', 0),
        ...notes,
      ]),
      rels,
    };
  }
}

/** `w:footnotePr` / `w:endnotePr` for settings.xml, listing the separator notes. */
export function noteSettings(kind: NoteKind): XmlElement {
  const item = NOTE_NAMES[kind].item;
  return el(`w:${kind}Pr`, {}, [el(item, { 'w:id': -1 }), el(item, { 'w:id': 0 })]);
}

function separator(item: string, type: 'separator' | 'continuationSeparator', id: number): XmlElement {
  return el(item, { 'w:type': type, 'w:id': id }, [
    el('w:p', {}, [el('w:r', {}, [el(`w:${type}`)])]),
  ]);
}

/** Note paragraphs with the automatic note number (`w:footnoteRef`) at the start of the first one. */
function noteContent(blocks: Block[], refName: string, ctx: DocxWriterContext, rels: Relationships): XmlElement[] {
  const content = ctx.writeBlocks(blocks, { rels, story: 'note', inCell: false });
  if (content.length === 0 || content[0].name !== 'w:p') content.unshift(el('w:p'));
  if (content[content.length - 1].name !== 'w:p') content.push(el('w:p'));
  const mark = el('w:r', {}, [el('w:rPr', {}, [el('w:vertAlign', { 'w:val': 'superscript' })]), el(refName)]);
  const space = el('w:r', {}, [el('w:t', { 'xml:space': 'preserve' }, [' '])]);
  const first = content[0];
  const hasProps = typeof first.children[0] === 'object' && first.children[0].name === 'w:pPr';
  first.children.splice(hasProps ? 1 : 0, 0, mark, space);
  return content;
}
