import { DEFAULT_PAGE_SETUP, type PageSetup } from '../model';
import { attr, childElements, firstChild, type XmlElement } from '../xml';
import { twipsToHwp } from '../units';
import { numberAttr, onOff, valAttr } from './ooxml-values';
import type { DocxPackage } from './package';

export interface SectionProps {
  page: PageSetup;
  /** How this section starts relative to the previous one. */
  startType: 'nextPage' | 'continuous' | 'evenPage' | 'oddPage' | 'nextColumn';
  /** Archive paths of the default header/footer parts; undefined = inherit from the previous section. */
  headerPart: string | undefined;
  footerPart: string | undefined;
  /** Active first-page (titlePg) or even-page header/footer variants exist; HWPX import keeps only the default one. */
  hasVariants: boolean;
}

/** Word shows even-page headers only when settings.xml enables them. */
function usesEvenPageHeaders(pkg: DocxPackage): boolean {
  const part = pkg.relatedPart(pkg.documentPath, '/settings');
  const settings = part ? pkg.xml(part) : null;
  return onOff(firstChild(settings, 'w:evenAndOddHeaders')) === true;
}

export function readSectionProps(sectPr: XmlElement | null, pkg: DocxPackage): SectionProps {
  const rels = pkg.relationships(pkg.documentPath);
  const titlePage = onOff(firstChild(sectPr, 'w:titlePg')) === true;
  const activeVariants = new Set([...(titlePage ? ['first'] : []), ...(usesEvenPageHeaders(pkg) ? ['even'] : [])]);
  const reference = (name: string): { part: string | undefined; variants: boolean } => {
    let part: string | undefined;
    let variants = false;
    for (const ref of sectPr ? childElements(sectPr, name) : []) {
      const type = attr(ref, 'w:type') ?? 'default';
      const rel = rels.get(attr(ref, 'r:id') ?? '');
      if (type === 'default') part = rel && !rel.external ? rel.target : undefined;
      else if (activeVariants.has(type)) variants = true;
    }
    return { part, variants };
  };
  const header = reference('w:headerReference');
  const footer = reference('w:footerReference');
  const type = valAttr(firstChild(sectPr, 'w:type'));
  return {
    page: readPageSetup(sectPr),
    startType: type === 'continuous' || type === 'evenPage' || type === 'oddPage' || type === 'nextColumn' ? type : 'nextPage',
    headerPart: header.part,
    footerPart: footer.part,
    hasVariants: header.variants || footer.variants || titlePage,
  };
}

function readPageSetup(sectPr: XmlElement | null): PageSetup {
  const pgSz = firstChild(sectPr, 'w:pgSz');
  const pgMar = firstChild(sectPr, 'w:pgMar');
  const cols = firstChild(sectPr, 'w:cols');
  const twips = (element: XmlElement | null, name: string, fallback: number): number => {
    const value = numberAttr(element, name);
    return value === undefined ? fallback : twipsToHwp(Math.abs(value));
  };
  const width = twips(pgSz, 'w:w', DEFAULT_PAGE_SETUP.width);
  const height = twips(pgSz, 'w:h', DEFAULT_PAGE_SETUP.height);
  const columns = Math.max(1, Math.min(255, numberAttr(cols, 'w:num') ?? 1));
  return {
    width,
    height,
    landscape: attr(pgSz, 'w:orient') === 'landscape' || width > height,
    marginLeft: twips(pgMar, 'w:left', DEFAULT_PAGE_SETUP.marginLeft),
    marginRight: twips(pgMar, 'w:right', DEFAULT_PAGE_SETUP.marginRight),
    marginTop: twips(pgMar, 'w:top', DEFAULT_PAGE_SETUP.marginTop),
    marginBottom: twips(pgMar, 'w:bottom', DEFAULT_PAGE_SETUP.marginBottom),
    marginHeader: twips(pgMar, 'w:header', DEFAULT_PAGE_SETUP.marginHeader),
    marginFooter: twips(pgMar, 'w:footer', DEFAULT_PAGE_SETUP.marginFooter),
    marginGutter: twips(pgMar, 'w:gutter', 0),
    columns,
    columnGap: twips(cols, 'w:space', columns > 1 ? twipsToHwp(720) : 0),
  };
}

export function samePageSetup(a: PageSetup, b: PageSetup): boolean {
  return (Object.keys(a) as Array<keyof PageSetup>).every((key) => a[key] === b[key]);
}
