import type { Block, SectionModel } from '../model';
import { childPath, type XmlElement } from '../xml';
import { blockChildren, BlockSink, readBlockInto, readBlocks } from './body';
import type { BlockScope, ReaderContext } from './context';
import { readSectionProps, samePageSetup, type SectionProps } from './section';

interface PendingSection {
  props: SectionProps;
  blocks: Block[];
}

/** Reads `w:body`, splitting it into sections at paragraph-level `w:sectPr` marks. */
export function readDocumentSections(ctx: ReaderContext): SectionModel[] {
  const body = childPath(ctx.pkg.xml(ctx.pkg.documentPath), 'w:body');
  if (!body) throw new Error('DOCX_INVALID');
  const scope: BlockScope = { partPath: ctx.pkg.documentPath, table: null, depth: 0, trailing: [] };
  const pending: PendingSection[] = [];
  let finalSectPr: XmlElement | null = null;
  let sink = new BlockSink();
  for (const child of blockChildren(body)) {
    if (child.name === 'w:sectPr') {
      finalSectPr = child;
      continue;
    }
    readBlockInto(child, ctx, scope, sink);
    const sectPr = child.name === 'w:p' ? childPath(child, 'w:pPr', 'w:sectPr') : null;
    if (sectPr) {
      pending.push({ props: readSectionProps(sectPr, ctx.pkg), blocks: sink.blocks });
      sink = new BlockSink();
    }
  }
  pending.push({ props: readSectionProps(finalSectPr, ctx.pkg), blocks: sink.blocks });
  return buildSections(pending, ctx);
}

function buildSections(pending: PendingSection[], ctx: ReaderContext): SectionModel[] {
  const sections: SectionModel[] = [];
  const parts = new Map<string, Block[]>();
  let header: Block[] | null = null;
  let footer: Block[] | null = null;
  for (const { props, blocks } of pending) {
    if (props.headerPart !== undefined) header = readHeaderFooter(props.headerPart, ctx, parts);
    if (props.footerPart !== undefined) footer = readHeaderFooter(props.footerPart, ctx, parts);
    if (props.hasVariants) ctx.warnings.add('docx:header-variants-dropped');
    const previous = sections[sections.length - 1];
    if (previous && props.startType === 'continuous' && samePageSetup(previous.page, props.page)) {
      previous.blocks.push(...blocks);
      continue;
    }
    if (previous && props.startType === 'continuous') ctx.warnings.add('docx:continuous-section-paged');
    sections.push({ page: props.page, blocks, header, footer });
  }
  return sections;
}

function readHeaderFooter(part: string, ctx: ReaderContext, cache: Map<string, Block[]>): Block[] | null {
  const cached = cache.get(part);
  if (cached) return cached;
  const root = ctx.pkg.xml(part);
  if (!root || (root.name !== 'w:hdr' && root.name !== 'w:ftr')) return null;
  const blocks = readBlocks(root, ctx, { partPath: part, table: null, depth: 0, trailing: [] });
  const hasContent = blocks.some((block) => block.kind === 'table' || block.inlines.length > 0);
  const result = hasContent ? blocks : null;
  if (result) cache.set(part, result);
  return result;
}
