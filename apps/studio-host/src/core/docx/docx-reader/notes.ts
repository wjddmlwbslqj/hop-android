import type { Block, ParagraphBlock } from '../model';
import { attr, childElements, type XmlElement } from '../xml';
import type { BlockScope, NoteCollector, ReaderContext } from './context';

type NoteKind = 'footnote' | 'endnote';

interface NoteReference {
  kind: NoteKind;
  id: string;
  number: number;
}

const PART_TYPES: Record<NoteKind, { rel: string; element: string }> = {
  footnote: { rel: '/footnotes', element: 'w:footnote' },
  endnote: { rel: '/endnotes', element: 'w:endnote' },
};

/**
 * Keeps foot/endnote text visible: the reference becomes a superscript number
 * and the note bodies are appended after the last section's content.
 */
export class NotesFlattener implements NoteCollector {
  private readonly references: NoteReference[] = [];
  private readonly counters: Record<NoteKind, number> = { footnote: 0, endnote: 0 };

  constructor(private readonly onReference: (kind: NoteKind) => void) {}

  reference(kind: NoteKind, id: string): number {
    this.onReference(kind);
    this.counters[kind] += 1;
    const number = this.counters[kind];
    this.references.push({ kind, id, number });
    return number;
  }

  /** Note bodies in reference order, footnotes first. Each body starts with "n) ". */
  noteBlocks(ctx: ReaderContext): Block[] {
    const blocks: Block[] = [];
    for (const kind of ['footnote', 'endnote'] as const) {
      const part = ctx.pkg.relatedPart(ctx.pkg.documentPath, PART_TYPES[kind].rel);
      const root = part ? ctx.pkg.xml(part) : null;
      if (!part || !root) continue;
      const bodies = new Map<string, XmlElement>();
      for (const note of childElements(root, PART_TYPES[kind].element)) bodies.set(attr(note, 'w:id') ?? '', note);
      for (const ref of this.references.filter((entry) => entry.kind === kind)) {
        const body = bodies.get(ref.id);
        if (!body) continue;
        const scope: BlockScope = { partPath: part, table: null, depth: 1, trailing: [] };
        const noteBlocks = ctx.readBlocks(body, scope);
        prefixFirstParagraph(noteBlocks, `${ref.number}) `);
        blocks.push(...noteBlocks);
      }
    }
    return blocks;
  }
}

/** Replaces the note's own leading separator (space or tab after the mark) with "n) ". */
function prefixFirstParagraph(blocks: Block[], label: string): void {
  const first = blocks.find((block): block is ParagraphBlock => block.kind === 'paragraph');
  if (!first) return;
  const { inlines } = first;
  while (inlines[0]?.kind === 'tab') inlines.shift();
  const head = inlines[0];
  if (head?.kind === 'text') {
    head.text = head.text.trimStart();
    if (!head.text) inlines.shift();
  }
  inlines.unshift({ kind: 'text', text: label, char: inlines[0]?.char ?? first.markChar });
}
