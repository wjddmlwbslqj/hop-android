import type { PageInfo } from '@/upstream/core';
import { t } from '../hop-i18n';
import { namespaceSvgReferenceValue, pxToPrintMm } from '@/upstream/print-pages';
import { PRINT_ROOT_ID, runPrintJob, type PrintOrientation } from './print-job';

interface PrintableDocument {
  fileName: string;
  pageCount: number;
  getPageInfo(pageNum: number): PageInfo;
  renderPageSvg(pageNum: number): string;
  renderPageSvgWithProfile?(pageNum: number, profile: 'print'): string;
}

interface PrintPageBox {
  widthMm: number;
  heightMm: number;
  pageName: string;
}

interface PrintDialogOptions {
  onStatus?(message: string): void;
  print?(jobName: string, orientation: PrintOrientation): void | Promise<void>;
}

const PRINT_PAGE_HEIGHT_GUARD_MM = 0.1;

export async function openPrintDialog(
  document: PrintableDocument,
  options: PrintDialogOptions = {},
): Promise<void> {
  const pageCount = document.pageCount;
  if (pageCount === 0) return;

  const pageBoxes = Array.from({ length: pageCount }, (_, index) => printPageBox(document.getPageInfo(index), index));
  const firstPage = pageBoxes[0]!;

  await runPrintJob({
    jobName: document.fileName,
    pageCss: `@page { size: ${firstPage.widthMm}mm ${firstPage.heightMm}mm; margin: 0; }`,
    extraPrintCss: pageBoxCss(pageBoxes),
    rootData: { fileName: document.fileName, pageCount: String(pageCount) },
    async buildContent(root) {
      for (let i = 0; i < pageCount; i += 1) {
        options.onStatus?.(t('hop.status.preparingPrint', { current: i + 1, total: pageCount }));
        appendPrintPage(root, renderPrintSvg(document, i), pageBoxes[i]!);
        if ((i + 1) % 5 === 0 && i + 1 < pageCount) {
          await nextTask();
        }
      }
    },
    print: options.print,
    onStatus: options.onStatus,
  });
}

function printPageBox(pageInfo: PageInfo, index: number): PrintPageBox {
  return {
    widthMm: pxToPrintMm(pageInfo.width),
    heightMm: pxToPrintMm(pageInfo.height),
    pageName: `hop-print-page-${index + 1}`,
  };
}

function renderPrintSvg(document: PrintableDocument, index: number): string {
  if (typeof document.renderPageSvgWithProfile !== 'function') return document.renderPageSvg(index);
  try {
    return document.renderPageSvgWithProfile(index, 'print');
  } catch {
    return document.renderPageSvg(index);
  }
}

function pageBoxCss(pages: readonly PrintPageBox[]): string {
  const namedPageRules = pages.map((page) => `
    @page ${page.pageName} { size: ${page.widthMm}mm ${page.heightMm}mm; margin: 0; }
    #${PRINT_ROOT_ID} .${page.pageName} {
      page: ${page.pageName};
      width: ${page.widthMm}mm;
      height: calc(${page.heightMm}mm - ${PRINT_PAGE_HEIGHT_GUARD_MM}mm);
    }`).join('');
  return `
    #${PRINT_ROOT_ID} {
      max-width: 100%;
      box-sizing: border-box;
    }
    #${PRINT_ROOT_ID} .hop-print-page {
      max-width: 100%;
      box-sizing: border-box;
      margin: 0 !important;
      padding: 0 !important;
      overflow: hidden;
      break-after: page;
      page-break-after: always;
      background: #fff;
    }${namedPageRules}
    #${PRINT_ROOT_ID} .hop-print-page:last-child {
      break-after: auto;
      page-break-after: auto;
    }
    #${PRINT_ROOT_ID} svg {
      display: block;
      width: 100% !important;
      height: 100% !important;
      max-width: 100%;
      max-height: 100%;
      box-sizing: border-box;
    }
`;
}

function appendPrintPage(root: HTMLElement, svg: string, pageBox: PrintPageBox): void {
  const page = document.createElement('div');
  page.className = `hop-print-page ${pageBox.pageName}`;
  const svgNode = parsePrintableSvg(svg, pageBox.pageName);
  if (svgNode) page.appendChild(svgNode);
  root.appendChild(page);
}

function parsePrintableSvg(svg: string, idNamespace: string): SVGSVGElement | null {
  const parsed = new DOMParser().parseFromString(svg, 'image/svg+xml');
  if (parsed.querySelector('parsererror')) return null;

  const svgElement = parsed.documentElement;
  if (svgElement.tagName.toLowerCase() !== 'svg') return null;

  sanitizeSvg(svgElement);
  namespaceSvgIds(svgElement, idNamespace);
  ensureViewBox(svgElement);
  return document.importNode(svgElement, true) as unknown as SVGSVGElement;
}

// Without a viewBox the 100%-sized print svg would crop instead of scaling into the page box.
function ensureViewBox(svg: Element): void {
  if (svg.hasAttribute('viewBox')) return;
  const width = parseFloat(svg.getAttribute('width') ?? '');
  const height = parseFloat(svg.getAttribute('height') ?? '');
  if (width > 0 && height > 0) svg.setAttribute('viewBox', `0 0 ${width} ${height}`);
  if (!svg.hasAttribute('preserveAspectRatio')) svg.setAttribute('preserveAspectRatio', 'xMidYMid meet');
}

function namespaceSvgIds(root: Element, namespace: string): void {
  const elements = [root, ...Array.from(root.querySelectorAll('*'))];
  const idMap = new Map<string, string>();
  for (const element of elements) {
    const id = element.getAttribute('id');
    if (id) idMap.set(id, `${namespace}-${id}`);
  }
  if (idMap.size === 0) return;

  for (const element of elements) {
    for (const attribute of Array.from(element.attributes)) {
      const nextValue = attribute.name === 'id'
        ? idMap.get(attribute.value) ?? attribute.value
        : namespaceSvgReferenceValue(attribute.value, idMap);
      if (nextValue !== attribute.value) element.setAttribute(attribute.name, nextValue);
    }
  }
}

function sanitizeSvg(root: Element): void {
  root.querySelectorAll('script, foreignObject, iframe, object, embed, link, meta').forEach((node) => {
    node.remove();
  });

  const elements = [root, ...Array.from(root.querySelectorAll('*'))];
  for (const element of elements) {
    for (const attribute of Array.from(element.attributes)) {
      const name = attribute.name.toLowerCase();
      const value = attribute.value.trim().toLowerCase();
      if (name.startsWith('on') || value.includes('javascript:')) {
        element.removeAttribute(attribute.name);
      } else if (['href', 'src', 'xlink:href'].includes(name) && !isSafePrintSvgReference(value)) {
        element.removeAttribute(attribute.name);
      }
    }
  }
}

export function isSafePrintSvgReference(value: string): boolean {
  const normalized = value.trim().toLowerCase();
  return normalized === ''
    || normalized.startsWith('#')
    || normalized.startsWith('data:image/png;')
    || normalized.startsWith('data:image/jpeg;')
    || normalized.startsWith('data:image/jpg;')
    || normalized.startsWith('data:image/gif;')
    || normalized.startsWith('data:image/webp;')
    || normalized.startsWith('data:image/bmp;')
    || normalized.startsWith('data:image/svg+xml;');
}

function nextTask(): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, 0));
}
