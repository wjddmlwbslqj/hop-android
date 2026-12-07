import type { Block, PageSetup, SectionModel } from '../model';
import { childElements, el, firstChild, type XmlElement } from '../xml';
import type { WriterContext } from './context';
import { subListElement } from './elements';

/** Pieces of the template's `section0.xml` reused for every generated section. */
export interface SectionTemplate {
  rootAttrs: Record<string, string>;
  secPr: XmlElement;
  columnCtrl: XmlElement | null;
}

export function readSectionTemplate(section0: XmlElement): SectionTemplate {
  const firstParagraph = firstChild(section0, 'hp:p');
  const setupRun = childElements(firstParagraph ?? section0, 'hp:run').find((run) => firstChild(run, 'hp:secPr'));
  const secPr = setupRun ? firstChild(setupRun, 'hp:secPr') : null;
  if (!secPr) throw new Error('HWPX_TEMPLATE_INVALID');
  const columnCtrl = childElements(setupRun!, 'hp:ctrl').find((ctrl) => firstChild(ctrl, 'hp:colPr')) ?? null;
  return { rootAttrs: { ...section0.attrs }, secPr, columnCtrl };
}

function cloneElement(element: XmlElement): XmlElement {
  return {
    name: element.name,
    attrs: { ...element.attrs },
    children: element.children.map((child) => (typeof child === 'string' ? child : cloneElement(child))),
    ...(element.expanded ? { expanded: true } : {}),
  };
}

/**
 * HWPX page margins (engine `PageAreas`): `top` is the edge-to-header
 * distance and `header` the header height (body starts at top + header);
 * `footer` is the edge-to-footer distance and `bottom` the footer height.
 * The model stores edge-to-body margins plus edge-to-header/footer distances.
 */
function applyPageSetup(secPr: XmlElement, page: PageSetup): void {
  const pagePr = firstChild(secPr, 'hp:pagePr');
  const margin = firstChild(pagePr, 'hp:margin');
  if (!pagePr || !margin) throw new Error('HWPX_TEMPLATE_INVALID');
  pagePr.attrs.landscape = page.landscape ? 'NARROWLY' : 'WIDELY';
  pagePr.attrs.width = String(Math.min(page.width, page.height));
  pagePr.attrs.height = String(Math.max(page.width, page.height));
  const headerDistance = Math.min(page.marginHeader, page.marginTop);
  const footerDistance = Math.min(page.marginFooter, page.marginBottom);
  Object.assign(margin.attrs, {
    left: String(page.marginLeft),
    right: String(page.marginRight),
    gutter: String(page.marginGutter),
    top: String(headerDistance),
    header: String(page.marginTop - headerDistance),
    footer: String(footerDistance),
    bottom: String(page.marginBottom - footerDistance),
  });
}

function headerFooterCtrl(kind: 'hp:header' | 'hp:footer', blocks: Block[], page: PageSetup, ctx: WriterContext): XmlElement {
  const paragraphs = ctx.writeBlocks(blocks, { allowPageBreaks: false });
  const textWidth = page.width - page.marginLeft - page.marginRight;
  return el('hp:ctrl', {}, [
    el(kind, { id: ctx.nextInstanceId(), applyPageType: 'BOTH' }, [
      subListElement(paragraphs, { vertAlign: kind === 'hp:header' ? 'TOP' : 'BOTTOM', textWidth: Math.max(0, textWidth) }),
    ]),
  ]);
}

export function writeSection(section: SectionModel, template: SectionTemplate, ctx: WriterContext): XmlElement {
  const paragraphs = ctx.writeBlocks(section.blocks, { allowPageBreaks: true });
  const first = paragraphs[0];
  first.attrs.pageBreak = '0';
  const secPr = cloneElement(template.secPr);
  applyPageSetup(secPr, section.page);
  const setupChildren: XmlElement[] = [secPr];
  if (template.columnCtrl) {
    const columnCtrl = cloneElement(template.columnCtrl);
    const colPr = firstChild(columnCtrl, 'hp:colPr')!;
    colPr.attrs.colCount = String(section.page.columns);
    colPr.attrs.sameGap = String(section.page.columns > 1 ? section.page.columnGap : 0);
    setupChildren.push(columnCtrl);
  }
  if (section.header) setupChildren.push(headerFooterCtrl('hp:header', section.header, section.page, ctx));
  if (section.footer) setupChildren.push(headerFooterCtrl('hp:footer', section.footer, section.page, ctx));
  const firstRun = firstChild(first, 'hp:run');
  const charPrId = firstRun?.attrs.charPrIDRef ?? '0';
  first.children.unshift(el('hp:run', { charPrIDRef: charPrId }, setupChildren));
  return el('hs:sec', template.rootAttrs, paragraphs);
}
