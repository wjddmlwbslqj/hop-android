import { DEFAULT_PAGE_SETUP, type Block, type PageSetup, type SectionModel } from '../model';
import { attr, childElements, findDescendant, firstChild, type XmlElement } from '../xml';
import type { HwpxReaderContext } from './context';
import { pageNumberParagraph } from './page-number';
import { intAttr } from './values';

interface SectionControls {
  secPr: XmlElement | null;
  colPr: XmlElement | null;
  headers: XmlElement[];
  footers: XmlElement[];
  pageNumber: XmlElement | null;
}

/**
 * `hs:sec` -> model section (page setup, body blocks, default header/footer).
 * HWP headers and footers continue into later sections until a section
 * defines its own, so a section without one shares `previous`'s blocks.
 */
export function readSection(root: XmlElement, ctx: HwpxReaderContext, previous: SectionModel | null): SectionModel {
  const controls = collectControls(root);
  const page = readPageSetup(controls.secPr, controls.colPr);
  ctx.outlineNumberingId = intAttr(controls.secPr, 'outlineShapeIDRef', 1);
  ctx.columns = page.columns;
  const blocks = ctx.readParagraphs(root, { depth: 0, body: true });
  let header = controls.headers.length > 0 ? headerFooter(controls.headers, ctx) : previous?.header ?? null;
  let footer = controls.footers.length > 0 ? headerFooter(controls.footers, ctx) : previous?.footer ?? null;
  const pageNumber = controls.pageNumber ? pageNumberParagraph(controls.pageNumber, ctx) : null;
  if (pageNumber) {
    if (pageNumber.position === 'top') header = [...(header ?? []), pageNumber.block];
    else footer = [...(footer ?? []), pageNumber.block];
  }
  return { page, blocks, header, footer };
}

/** Section-level controls live in the runs of top-level paragraphs (normally the first one). */
function collectControls(root: XmlElement): SectionControls {
  const controls: SectionControls = { secPr: null, colPr: null, headers: [], footers: [], pageNumber: null };
  for (const run of childElements(root, 'hp:p').flatMap((p) => childElements(p, 'hp:run'))) {
    controls.secPr ??= firstChild(run, 'hp:secPr');
    for (const ctrl of childElements(run, 'hp:ctrl')) {
      for (const control of childElements(ctrl)) {
        if (control.name === 'hp:colPr') controls.colPr ??= control;
        else if (control.name === 'hp:header') controls.headers.push(control);
        else if (control.name === 'hp:footer') controls.footers.push(control);
        else if (control.name === 'hp:pageNum') controls.pageNumber = control;
      }
    }
  }
  return controls;
}

/**
 * HWPX margins: `top` is the edge-to-header distance and `header` the header
 * height (body starts at top + header); `footer` is the edge-to-footer distance
 * and `bottom` the footer height. Inverse of the HWPX writer's mapping.
 */
function readPageSetup(secPr: XmlElement | null, colPr: XmlElement | null): PageSetup {
  const pagePr = firstChild(secPr, 'hp:pagePr');
  const margin = firstChild(pagePr, 'hp:margin');
  if (!pagePr || !margin) return { ...DEFAULT_PAGE_SETUP };
  const width = intAttr(pagePr, 'width', DEFAULT_PAGE_SETUP.width);
  const height = intAttr(pagePr, 'height', DEFAULT_PAGE_SETUP.height);
  const landscape = attr(pagePr, 'landscape') === 'NARROWLY';
  const top = intAttr(margin, 'top');
  const footer = intAttr(margin, 'footer');
  const columns = Math.max(1, Math.min(255, intAttr(colPr, 'colCount', 1)));
  return {
    width: landscape ? Math.max(width, height) : width,
    height: landscape ? Math.min(width, height) : height,
    landscape,
    marginLeft: intAttr(margin, 'left'),
    marginRight: intAttr(margin, 'right'),
    marginTop: top + intAttr(margin, 'header'),
    marginBottom: footer + intAttr(margin, 'bottom'),
    marginHeader: top,
    marginFooter: footer,
    marginGutter: intAttr(margin, 'gutter'),
    columns,
    columnGap: columns > 1 ? intAttr(colPr, 'sameGap') : 0,
  };
}

/** Default (both-pages) header/footer; odd/even-only variants fall back with a warning. */
function headerFooter(candidates: XmlElement[], ctx: HwpxReaderContext): Block[] | null {
  if (candidates.length === 0) return null;
  const byType = (type: string) => candidates.find((candidate) => (attr(candidate, 'applyPageType') ?? 'BOTH') === type);
  const chosen = byType('BOTH') ?? byType('ODD') ?? candidates[0];
  if (candidates.length > 1 || attr(chosen, 'applyPageType') === 'EVEN') ctx.warnings.add('docx:header-variants-dropped');
  const subList = findDescendant(chosen, 'hp:subList');
  if (!subList) return null;
  const blocks = ctx.readParagraphs(subList, { depth: 1, body: false });
  const hasContent = blocks.some((block) => block.kind === 'table' || block.inlines.length > 0);
  return hasContent ? blocks : null;
}
