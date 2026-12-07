import type { Block, PageSetup, SectionModel } from '../model';
import { el, type XmlElement } from '../xml';
import { hwpToTwips } from '../units';
import { Relationships, type DocxWriterContext } from './context';
import { CONTENT_TYPES, REL_TYPES, WORD_PART_NAMESPACES } from './namespaces';

export interface HeaderFooterRefs {
  header: string | null;
  footer: string | null;
}

/** CT_SectPr order: headerReference, footerReference, (type), pgSz, pgMar, cols. */
export function sectionProperties(page: PageSetup, refs: HeaderFooterRefs): XmlElement {
  const children: XmlElement[] = [];
  if (refs.header) children.push(el('w:headerReference', { 'w:type': 'default', 'r:id': refs.header }));
  if (refs.footer) children.push(el('w:footerReference', { 'w:type': 'default', 'r:id': refs.footer }));
  const size: Record<string, string | number> = { 'w:w': hwpToTwips(page.width), 'w:h': hwpToTwips(page.height) };
  if (page.landscape) size['w:orient'] = 'landscape';
  children.push(el('w:pgSz', size));
  children.push(el('w:pgMar', {
    'w:top': hwpToTwips(page.marginTop),
    'w:right': hwpToTwips(page.marginRight),
    'w:bottom': hwpToTwips(page.marginBottom),
    'w:left': hwpToTwips(page.marginLeft),
    'w:header': hwpToTwips(page.marginHeader),
    'w:footer': hwpToTwips(page.marginFooter),
    'w:gutter': hwpToTwips(page.marginGutter),
  }));
  const cols: Record<string, number> = {};
  if (page.columns > 1) cols['w:num'] = page.columns;
  if (page.columnGap > 0) cols['w:space'] = hwpToTwips(page.columnGap);
  children.push(el('w:cols', cols));
  return el('w:sectPr', {}, children);
}

/** A header or footer package part. */
export interface StoryPart {
  path: string;
  contentType: string;
  root: XmlElement;
  rels: Relationships;
}

type StoryKind = 'header' | 'footer';

/**
 * Creates the header/footer parts of each section. Word, like HWP, lets a
 * section without its own header continue the previous one, so a section that
 * shares the previous section's blocks gets no reference at all. A section
 * without a header after one that had a header references a shared empty
 * part instead, which stops that inheritance.
 */
export class HeaderFooterParts {
  readonly parts: StoryPart[] = [];
  private readonly counters: Record<StoryKind, number> = { header: 0, footer: 0 };
  private readonly previous: Record<StoryKind, Block[] | null> = { header: null, footer: null };
  private readonly empty: Partial<Record<StoryKind, string>> = {};

  constructor(private readonly ctx: DocxWriterContext, private readonly documentRels: Relationships) {}

  forSection(section: SectionModel): HeaderFooterRefs {
    return { header: this.reference('header', section.header), footer: this.reference('footer', section.footer) };
  }

  private reference(kind: StoryKind, blocks: Block[] | null): string | null {
    const content = blocks && blocks.length > 0 ? blocks : null;
    const previous = this.previous[kind];
    this.previous[kind] = content;
    if (content) return content === previous ? null : this.createPart(kind, content);
    if (!previous && !this.empty[kind]) return null;
    this.empty[kind] ??= this.createPart(kind, []);
    return this.empty[kind] ?? null;
  }

  private createPart(kind: StoryKind, blocks: Block[]): string {
    this.counters[kind] += 1;
    const fileName = `${kind}${this.counters[kind]}.xml`;
    const rels = new Relationships();
    const content = this.ctx.writeBlocks(blocks, { rels, story: 'header', inCell: false });
    if (content.length === 0 || content[content.length - 1].name !== 'w:p') content.push(el('w:p'));
    this.parts.push({
      path: `word/${fileName}`,
      contentType: CONTENT_TYPES[kind],
      root: el(kind === 'header' ? 'w:hdr' : 'w:ftr', { ...WORD_PART_NAMESPACES }, content),
      rels,
    });
    return this.documentRels.add(REL_TYPES[kind], fileName);
  }
}
