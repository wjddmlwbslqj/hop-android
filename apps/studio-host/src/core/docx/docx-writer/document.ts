import { DEFAULT_PAGE_SETUP, type SectionModel } from '../model';
import { el, type XmlElement } from '../xml';
import { attachSectionProperties, writeBlockList } from './blocks';
import type { DocxWriterContext, Relationships } from './context';
import { WORD_PART_NAMESPACES } from './namespaces';
import { HeaderFooterParts, sectionProperties } from './section';

/**
 * `w:document`: every section but the last ends with a paragraph whose mark
 * carries its `w:sectPr`; the last section's `w:sectPr` closes the body.
 */
export function buildDocument(
  sections: SectionModel[], ctx: DocxWriterContext, rels: Relationships, stories: HeaderFooterParts,
): XmlElement {
  const body: XmlElement[] = [];
  sections.forEach((section, index) => {
    const content = writeBlockList(section.blocks, { rels, story: 'body', inCell: false }, ctx, { suppressLeadingBreak: true });
    // A body or section must end with a paragraph (Word adds one after a trailing table anyway).
    if (content.length === 0 || content[content.length - 1].name !== 'w:p') content.push(el('w:p'));
    const sectPr = sectionProperties(section.page, stories.forSection(section));
    body.push(...content);
    if (index < sections.length - 1) attachSectionProperties(content[content.length - 1], sectPr);
    else body.push(sectPr);
  });
  if (sections.length === 0) body.push(el('w:p'), sectionProperties({ ...DEFAULT_PAGE_SETUP }, { header: null, footer: null }));
  return el('w:document', { ...WORD_PART_NAMESPACES }, [el('w:body', {}, body)]);
}
