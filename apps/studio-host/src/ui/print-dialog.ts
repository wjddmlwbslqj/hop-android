import type { PageInfo } from '@/upstream/core';
import { t } from '../hop-i18n';
import { PRINT_ROOT_ID, runPrintJob, type PrintOrientation } from './print-job';

interface PrintableDocument {
  fileName: string;
  pageCount: number;
  getPageInfo(pageNum: number): PageInfo;
  renderPageSvg(pageNum: number): string;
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

  const pageInfo = document.getPageInfo(0);
  const widthMm = Math.round((pageInfo.width * 25.4) / 96);
  const heightMm = Math.round((pageInfo.height * 25.4) / 96);

  await runPrintJob({
    jobName: document.fileName,
    pageCss: `@page { size: ${widthMm}mm ${heightMm}mm; margin: 0; }`,
    extraPrintCss: pageBoxCss(widthMm, heightMm),
    rootData: { fileName: document.fileName, pageCount: String(pageCount) },
    async buildContent(root) {
      for (let i = 0; i < pageCount; i += 1) {
        options.onStatus?.(t('hop.status.preparingPrint', { current: i + 1, total: pageCount }));
        appendPrintPage(root, document.renderPageSvg(i));
        if ((i + 1) % 5 === 0 && i + 1 < pageCount) {
          await nextTask();
        }
      }
    },
    print: options.print,
    onStatus: options.onStatus,
  });
}

/** Page boxes of a document print: one SVG per physical page, kept just inside the page height. */
function pageBoxCss(widthMm: number, heightMm: number): string {
  return `
    #${PRINT_ROOT_ID} {
      max-width: 100%;
      box-sizing: border-box;
    }
    #${PRINT_ROOT_ID} .hop-print-page {
      width: ${widthMm}mm;
      max-width: 100%;
      box-sizing: border-box;
      height: calc(${heightMm}mm - ${PRINT_PAGE_HEIGHT_GUARD_MM}mm);
      margin: 0 !important;
      padding: 0 !important;
      overflow: hidden;
      break-after: page;
      page-break-after: always;
      background: #fff;
    }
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

function appendPrintPage(root: HTMLElement, svg: string): void {
  const page = document.createElement('div');
  page.className = 'hop-print-page';
  const svgNode = parsePrintableSvg(svg);
  if (svgNode) page.appendChild(svgNode);
  root.appendChild(page);
}

function parsePrintableSvg(svg: string): SVGSVGElement | null {
  const parsed = new DOMParser().parseFromString(svg, 'image/svg+xml');
  if (parsed.querySelector('parsererror')) return null;

  const svgElement = parsed.documentElement;
  if (svgElement.tagName.toLowerCase() !== 'svg') return null;

  sanitizeSvg(svgElement);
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
