import type { ListMembership, ParagraphBlock } from '../model';
import { firstChild, type XmlElement } from '../xml';
import type { BlockScope, ReaderContext } from './context';
import { resolveCharFormat, resolveParaFormat } from './format-resolver';
import { valAttr } from './ooxml-values';
import { mergeParaProps, parseParagraphProps, type ParaProps } from './para-props';
import { mergeRunProps, type RunProps } from './run-props';
import { InlineCollector } from './runs';

export interface ParagraphResult {
  blocks: ParagraphBlock[];
  /** Style id and contextual-spacing flag, used to suppress spacing between same-style paragraphs. */
  styleKey: string;
  contextualSpacing: boolean;
}

interface Cascade {
  para: ParaProps;
  run: RunProps;
  mark: RunProps;
  list: ListMembership | null;
}

export function readParagraph(p: XmlElement, ctx: ReaderContext, scope: BlockScope): ParagraphResult {
  const pPr = firstChild(p, 'w:pPr');
  const styleId = valAttr(firstChild(pPr, 'w:pStyle'));
  const cascade = resolveCascade(ctx, scope, styleId, parseParagraphProps(pPr));
  const collector = new InlineCollector(ctx, scope, cascade.run);
  collector.collect(p);

  const para = resolveParaFormat(cascade.para);
  const markChar = resolveCharFormat(cascade.mark, ctx.theme);
  const outlineLevel = cascade.para.outlineLevel !== undefined && cascade.para.outlineLevel <= 8
    ? cascade.para.outlineLevel
    : ctx.styles.headingLevel(styleId);
  const segments = [...collector.segments];
  // A paragraph that starts with a page break simply starts on the next page.
  const startsWithBreak = segments.length > 1 && segments[0].length === 0;
  if (startsWithBreak) segments.shift();
  const breakBefore = startsWithBreak || (cascade.para.pageBreakBefore ?? false);
  const blocks = segments.map((inlines, index): ParagraphBlock => ({
    kind: 'paragraph',
    para: {
      ...para,
      spaceBefore: index === 0 ? para.spaceBefore : 0,
      spaceAfter: index === segments.length - 1 ? para.spaceAfter : 0,
    },
    inlines,
    markChar,
    pageBreakBefore: index > 0 || breakBefore,
    list: index === 0 ? cascade.list : null,
    outlineLevel,
  }));
  return {
    blocks,
    styleKey: styleId ?? ctx.styles.defaultParagraphStyleId ?? '',
    contextualSpacing: cascade.para.contextualSpacing ?? false,
  };
}

/**
 * Word's property cascade: document defaults -> table style -> paragraph
 * style -> numbering level -> direct formatting. Word applies table style
 * properties above the default paragraph style ("Normal"), so a table style
 * can override Normal's spacing for text in cells.
 */
function resolveCascade(ctx: ReaderContext, scope: BlockScope, styleId: string | undefined, direct: ParaProps): Cascade {
  const style = ctx.styles.paragraphStyle(styleId);
  const tableFirst = scope.table !== null && !ctx.styles.isDefaultParagraphStyle(styleId);
  let para = ctx.styles.defaults.para;
  let run = ctx.styles.defaults.run;
  if (scope.table && tableFirst) ({ para, run } = applyLayer(para, run, scope.table));
  ({ para, run } = applyLayer(para, run, style));
  if (scope.table && !tableFirst) ({ para, run } = applyLayer(para, run, scope.table));

  const numPr = { ...para.numPr, ...direct.numPr };
  let list: ListMembership | null = null;
  if (numPr.numId && numPr.numId !== '0') {
    const level = numPr.level ?? 0;
    const numbering = ctx.numbering.level(numPr.numId, level);
    if (numbering) {
      para = mergeParaProps(para, numbering.para);
      list = { listId: numPr.numId, level };
      if (!ctx.lists.has(numPr.numId)) ctx.lists.set(numPr.numId, ctx.numbering.definition(numPr.numId));
    }
  }
  para = mergeParaProps(para, direct);
  const mark = mergeRunProps(run, direct.markRun ?? {});
  return { para, run, mark, list };
}

function applyLayer(para: ParaProps, run: RunProps, layer: { para: ParaProps; run: RunProps }): { para: ParaProps; run: RunProps } {
  return { para: mergeParaProps(para, layer.para), run: mergeRunProps(run, layer.run) };
}
