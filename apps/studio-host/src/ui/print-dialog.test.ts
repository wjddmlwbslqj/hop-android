import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import type { PageInfo } from '@/core/types';
import { isSafePrintSvgReference, openPrintDialog } from './print-dialog';

class FakeElement {
  id = '';
  className = '';
  textContent: string | null = '';
  hidden = false;
  children: FakeElement[] = [];
  dataset: Record<string, string> = {};
  style: Record<string, string> = {};
  tagName: string;
  private attrs = new Map<string, string>();

  constructor(tagName = 'div') {
    this.tagName = tagName.toUpperCase();
  }

  setAttribute(name: string, value: string) { this.attrs.set(name, value); }
  getAttribute(name: string) { return this.attrs.get(name) ?? null; }
  hasAttribute(name: string) { return this.attrs.has(name); }
  removeAttribute(name: string) { this.attrs.delete(name); }
  get attributes() { return [...this.attrs].map(([name, value]) => ({ name, value })); }
  descendants: FakeElement[] = [];

  appendChild(child: FakeElement): FakeElement {
    this.children.push(child);
    return child;
  }

  remove(): void {}

  querySelector(_selector: string): FakeElement | null {
    return null;
  }

  querySelectorAll(selector: string): FakeElement[] {
    return selector === '*' ? this.descendants : [];
  }
}

class FakeDocument {
  head = new FakeElement('head');
  body = new FakeElement('body');

  createElement(tag: string): FakeElement {
    return new FakeElement(tag);
  }

  getElementById(id: string): FakeElement | null {
    return findById(this.head, id) ?? findById(this.body, id) ?? null;
  }

  importNode(node: unknown, _deep: boolean): unknown {
    return node;
  }
}

function findById(root: FakeElement, id: string): FakeElement | null {
  if (root.id === id) return root;
  for (const child of root.children) {
    const found = findById(child, id);
    if (found) return found;
  }
  return null;
}

let parsedSvgs: FakeElement[] = [];

function makeFakeDOMParser(hasParseerror = false) {
  return class {
    parseFromString(source: string) {
      const [root, ...descendants] = [...source.matchAll(/<([\w:-]+)([^>]*)>/g)].map(([, tag, attrs]) => {
        const element = new FakeElement(tag);
        element.tagName = tag!;
        for (const [, name, value] of attrs!.matchAll(/\s([\w:-]+)="([^"]*)"/g)) element.setAttribute(name!, value!);
        return element;
      });
      if (hasParseerror) root!.tagName = 'html';
      root!.descendants = descendants;
      parsedSvgs.push(root!);
      return {
        querySelector: (sel: string) => (hasParseerror && sel === 'parsererror' ? {} : null),
        documentElement: root,
      };
    }
  };
}

function pageInfo(overrides: Partial<PageInfo> = {}): PageInfo {
  return {
    pageIndex: 0,
    width: 595,
    height: 842,
    sectionIndex: 0,
    marginLeft: 0,
    marginRight: 0,
    marginTop: 0,
    marginBottom: 0,
    marginHeader: 0,
    marginFooter: 0,
    bodyLeft: 0,
    bodyRight: 595,
    ...overrides,
  };
}

describe('isSafePrintSvgReference', () => {
  it('allows image data URIs emitted by rhwp SVG export', () => {
    expect(isSafePrintSvgReference('data:image/png;base64,AAAA')).toBe(true);
    expect(isSafePrintSvgReference('data:image/svg+xml;base64,PHN2Zy8+')).toBe(true);
  });

  it('rejects scriptable or remote references', () => {
    expect(isSafePrintSvgReference('javascript:alert(1)')).toBe(false);
    expect(isSafePrintSvgReference('https://example.com/image.png')).toBe(false);
  });
});

describe('openPrintDialog', () => {
  let fakeDocument: FakeDocument;
  let printMock: ReturnType<typeof vi.fn<() => void>>;

  beforeEach(() => {
    fakeDocument = new FakeDocument();
    printMock = vi.fn<() => void>();
    (globalThis as Record<string, unknown>).document = fakeDocument;
    (globalThis as Record<string, unknown>).window = {
      print: printMock,
      setTimeout: vi.fn(() => 0),
      clearTimeout: vi.fn(),
      addEventListener: vi.fn(),
      removeEventListener: vi.fn(),
    };
    (globalThis as Record<string, unknown>).DOMParser = makeFakeDOMParser();
    (globalThis as Record<string, unknown>).requestAnimationFrame = (cb: () => void) => {
      cb();
      return 0;
    };
  });

  afterEach(() => {
    delete (globalThis as Record<string, unknown>).document;
    delete (globalThis as Record<string, unknown>).window;
    delete (globalThis as Record<string, unknown>).DOMParser;
    delete (globalThis as Record<string, unknown>).requestAnimationFrame;
  });

  it('returns immediately when page count is 0', async () => {
    const doc = {
      fileName: 'empty.hwp',
      pageCount: 0,
      getPageInfo: vi.fn(),
      renderPageSvg: vi.fn(),
    };

    await openPrintDialog(doc);

    expect(doc.getPageInfo).not.toHaveBeenCalled();
    expect(doc.renderPageSvg).not.toHaveBeenCalled();
    expect(printMock).not.toHaveBeenCalled();
  });

  it('calls onStatus with progress messages during preparation', async () => {
    const onStatus = vi.fn();
    const doc = {
      fileName: 'test.hwp',
      pageCount: 2,
      getPageInfo: vi.fn(() => pageInfo()),
      renderPageSvg: vi.fn(() => '<svg></svg>'),
    };

    await openPrintDialog(doc, { onStatus, print: printMock });

    expect(onStatus).toHaveBeenCalledWith('인쇄 준비 중... (1/2)');
    expect(onStatus).toHaveBeenCalledWith('인쇄 준비 중... (2/2)');
    expect(onStatus).toHaveBeenCalledWith('인쇄 대화상자를 여는 중...');
  });

  it('renders all pages via renderPageSvg', async () => {
    const doc = {
      fileName: 'test.hwp',
      pageCount: 3,
      getPageInfo: vi.fn(() => pageInfo()),
      renderPageSvg: vi.fn(() => '<svg></svg>'),
    };

    await openPrintDialog(doc, { print: printMock });

    expect(doc.renderPageSvg).toHaveBeenCalledTimes(3);
    expect(doc.renderPageSvg).toHaveBeenCalledWith(0);
    expect(doc.renderPageSvg).toHaveBeenCalledWith(1);
    expect(doc.renderPageSvg).toHaveBeenCalledWith(2);

    const printRoot = fakeDocument.body.children.find((child) => child.id === 'hop-print-root');
    expect(printRoot?.dataset.pageCount).toBe('3');
    expect(printRoot?.children).toHaveLength(3);
    expect(printRoot?.children.every((page) => (
      page.className.split(' ').includes('hop-print-page')
      && page.children.length === 1
      && page.children[0]?.tagName.toLowerCase() === 'svg'
    ))).toBe(true);
  });

  it('keeps print content just inside the physical page height', async () => {
    const doc = {
      fileName: 'test.hwp',
      pageCount: 1,
      getPageInfo: vi.fn(() => pageInfo({ width: 793.7, height: 1122.5 })),
      renderPageSvg: vi.fn(() => '<svg></svg>'),
    };

    await openPrintDialog(doc, { print: printMock });

    const printStyle = fakeDocument.head.children.find((child) => child.id === 'hop-print-style');
    expect(printStyle?.textContent).toContain('@page { size: 210mm 297mm; margin: 0; }');
    expect(printStyle?.textContent).toContain('height: calc(297mm - 0.1mm);');
    expect(printStyle?.textContent).toContain('.hop-print-page:last-child');
    expect(printStyle?.textContent).toContain('break-after: auto;');
  });

  it('fits pages into the print area without fixed-width overflow', async () => {
    const doc = {
      fileName: 'test.hwp',
      pageCount: 1,
      getPageInfo: vi.fn(() => pageInfo({ width: 793.7, height: 1122.5 })),
      renderPageSvg: vi.fn(() => '<svg></svg>'),
    };

    await openPrintDialog(doc, { print: printMock });

    const css = fakeDocument.head.children.find((child) => child.id === 'hop-print-style')?.textContent ?? '';
    expect(css).toMatch(/\.hop-print-page \{[^}]*max-width: 100%;[^}]*box-sizing: border-box;/);
    expect(css).toMatch(/ svg \{[^}]*max-width: 100%;[^}]*max-height: 100%;/);
    expect(css).not.toMatch(/#hop-print-root \{\s*width: \d/);
  });

  it('adds a viewBox from width/height so the svg scales into the page box', async () => {
    parsedSvgs = [];
    const doc = {
      fileName: 'test.hwp',
      pageCount: 2,
      getPageInfo: vi.fn(() => pageInfo()),
      renderPageSvg: vi.fn((i: number) => (i === 0
        ? '<svg width="595.3" height="842"></svg>'
        : '<svg width="10" height="10" viewBox="0 0 20 20" preserveAspectRatio="none"></svg>')),
    };

    await openPrintDialog(doc, { print: printMock });

    expect(parsedSvgs[0]?.getAttribute('viewBox')).toBe('0 0 595.3 842');
    expect(parsedSvgs[0]?.getAttribute('preserveAspectRatio')).toBe('xMidYMid meet');
    expect(parsedSvgs[1]?.getAttribute('viewBox')).toBe('0 0 20 20');
    expect(parsedSvgs[1]?.getAttribute('preserveAspectRatio')).toBe('none');
  });

  it('namespaces SVG ids and their url(#)/href="#" references per page so pages do not share defs', async () => {
    parsedSvgs = [];
    const pageSvg = '<svg width="10" height="10"><defs><clipPath id="clip0"></clipPath><linearGradient id="grad"></linearGradient></defs>'
      + '<rect clip-path="url(#clip0)" fill="url(\'#grad\')"></rect><use href="#grad" xlink:href="#clip0"></use><rect fill="#grad2"></rect></svg>';
    const doc = {
      fileName: 'multi.hwp',
      pageCount: 2,
      getPageInfo: vi.fn(() => pageInfo()),
      renderPageSvg: vi.fn(() => pageSvg),
    };

    await openPrintDialog(doc, { print: printMock });

    const [first, second] = parsedSvgs;
    const attr = (root: FakeElement | undefined, tag: string, name: string) =>
      root?.descendants.find((el) => el.tagName === tag)?.getAttribute(name);
    expect(attr(first, 'clipPath', 'id')).toBe('hop-print-page-1-clip0');
    expect(attr(second, 'clipPath', 'id')).toBe('hop-print-page-2-clip0');
    expect(attr(first, 'linearGradient', 'id')).toBe('hop-print-page-1-grad');
    expect(attr(second, 'rect', 'clip-path')).toBe('url(#hop-print-page-2-clip0)');
    expect(attr(second, 'rect', 'fill')).toBe('url(#hop-print-page-2-grad)');
    expect(attr(second, 'use', 'href')).toBe('#hop-print-page-2-grad');
    expect(attr(second, 'use', 'xlink:href')).toBe('#hop-print-page-2-clip0');
    expect(second?.descendants.filter((el) => el.tagName === 'rect')[1]?.getAttribute('fill')).toBe('#grad2');
  });

  it('renders with the print profile when the document supports it and falls back to renderPageSvg', async () => {
    const withProfile = {
      fileName: 'p.hwp',
      pageCount: 2,
      getPageInfo: vi.fn(() => pageInfo()),
      renderPageSvg: vi.fn(() => '<svg></svg>'),
      renderPageSvgWithProfile: vi.fn(() => '<svg></svg>'),
    };
    await openPrintDialog(withProfile, { print: printMock });
    expect(withProfile.renderPageSvgWithProfile).toHaveBeenNthCalledWith(1, 0, 'print');
    expect(withProfile.renderPageSvgWithProfile).toHaveBeenNthCalledWith(2, 1, 'print');
    expect(withProfile.renderPageSvg).not.toHaveBeenCalled();

    const unsupportedWasm = {
      ...withProfile,
      renderPageSvg: vi.fn(() => '<svg></svg>'),
      renderPageSvgWithProfile: vi.fn(() => { throw new Error('profile rendering unsupported'); }),
    };
    await openPrintDialog(unsupportedWasm, { print: printMock });
    expect(unsupportedWasm.renderPageSvg).toHaveBeenCalledTimes(2);
  });

  it('sizes each page box from its own page info', async () => {
    const sizes = [{ width: 793.7, height: 1122.5 }, { width: 1122.5, height: 793.7 }];
    const doc = {
      fileName: 'mixed.hwp',
      pageCount: 2,
      getPageInfo: vi.fn((i: number) => pageInfo(sizes[i])),
      renderPageSvg: vi.fn(() => '<svg></svg>'),
    };

    await openPrintDialog(doc, { print: printMock });

    expect(doc.getPageInfo).toHaveBeenCalledWith(1);
    const css = fakeDocument.head.children.find((child) => child.id === 'hop-print-style')?.textContent ?? '';
    expect(css).toContain('@page hop-print-page-1 { size: 210mm 297mm; margin: 0; }');
    expect(css).toContain('@page hop-print-page-2 { size: 297mm 210mm; margin: 0; }');
    expect(css).toMatch(/\.hop-print-page-2 \{\s*page: hop-print-page-2;\s*width: 297mm;\s*height: calc\(210mm - 0\.1mm\);/);
    const pages = fakeDocument.body.children.find((child) => child.id === 'hop-print-root')?.children ?? [];
    expect(pages.map((page) => page.className)).toEqual(['hop-print-page hop-print-page-1', 'hop-print-page hop-print-page-2']);
  });

  it('rejects malformed SVG gracefully', async () => {
    (globalThis as Record<string, unknown>).DOMParser = makeFakeDOMParser(true);

    const doc = {
      fileName: 'bad.hwp',
      pageCount: 1,
      getPageInfo: vi.fn(() => pageInfo()),
      renderPageSvg: vi.fn(() => '<not-valid-svg>'),
    };

    await openPrintDialog(doc, { print: printMock });

    expect(doc.renderPageSvg).toHaveBeenCalledTimes(1);

    const printRoot = fakeDocument.body.children.find((c) => c.id === 'hop-print-root');
    expect(printRoot).toBeDefined();
    const pageDiv = printRoot!.children.find((c) => c.className.split(' ').includes('hop-print-page'));
    expect(pageDiv).toBeDefined();
    expect(pageDiv!.children.length).toBe(0);

    expect(printMock).toHaveBeenCalled();

    const win = (globalThis as Record<string, unknown>).window as Record<string, ReturnType<typeof vi.fn>>;
    expect(win.addEventListener).toHaveBeenCalledWith('afterprint', expect.any(Function), { once: true });
  });
});
