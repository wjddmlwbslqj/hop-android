// Minimal, dependency-free XML tree used by both DOCX reading and HWPX writing.
//
// Why not DOMParser: Vitest runs in Node (no DOMParser), and the Android
// WebView / desktop webviews differ in namespace handling. A small parser
// that behaves identically everywhere keeps the converter synchronous and
// deterministic. It is non-validating: DOCTYPE declarations are skipped and
// custom entities are never expanded (no XXE / entity-expansion attacks).

export interface XmlElement {
  name: string;
  attrs: Record<string, string>;
  children: XmlNode[];
  /** Serialize as `<x></x>` instead of `<x/>` when there are no children. */
  expanded?: boolean;
}

export type XmlNode = XmlElement | string;

export interface ParseXmlOptions {
  /** Namespace URI -> canonical prefix ('' = unprefixed). Unknown URIs keep their prefix. */
  canonicalPrefixes?: Readonly<Record<string, string>>;
}

export function el(
  name: string,
  attrs: Record<string, string | number> = {},
  children: XmlNode[] = [],
  expanded = false,
): XmlElement {
  const stringAttrs: Record<string, string> = {};
  for (const [key, value] of Object.entries(attrs)) stringAttrs[key] = String(value);
  return expanded ? { name, attrs: stringAttrs, children, expanded } : { name, attrs: stringAttrs, children };
}

export function isElement(node: XmlNode | undefined): node is XmlElement {
  return typeof node === 'object' && node !== null;
}

export function childElements(parent: XmlElement, name?: string): XmlElement[] {
  const out: XmlElement[] = [];
  for (const node of parent.children) {
    if (isElement(node) && (name === undefined || node.name === name)) out.push(node);
  }
  return out;
}

export function firstChild(parent: XmlElement | null | undefined, name: string): XmlElement | null {
  if (!parent) return null;
  for (const node of parent.children) {
    if (isElement(node) && node.name === name) return node;
  }
  return null;
}

/** Follows a path of direct child names, e.g. path(sectPr, 'w:pgSz'). */
export function childPath(parent: XmlElement | null | undefined, ...names: string[]): XmlElement | null {
  let current: XmlElement | null = parent ?? null;
  for (const name of names) current = firstChild(current, name);
  return current;
}

export function findDescendant(parent: XmlElement, name: string): XmlElement | null {
  const stack: XmlElement[] = [parent];
  while (stack.length > 0) {
    const current = stack.pop()!;
    for (let i = current.children.length - 1; i >= 0; i -= 1) {
      const node = current.children[i];
      if (!isElement(node)) continue;
      if (node.name === name) return node;
      stack.push(node);
    }
  }
  return null;
}

/** All matching descendants in document order; matches are not searched further. */
export function findDescendants(parent: XmlElement, name: string): XmlElement[] {
  const out: XmlElement[] = [];
  const visit = (node: XmlElement): void => {
    for (const child of node.children) {
      if (!isElement(child)) continue;
      if (child.name === name) out.push(child);
      else visit(child);
    }
  };
  visit(parent);
  return out;
}

export function attr(element: XmlElement | null | undefined, name: string): string | undefined {
  return element ? element.attrs[name] : undefined;
}

export function textContent(element: XmlElement): string {
  let text = '';
  for (const node of element.children) text += isElement(node) ? textContent(node) : node;
  return text;
}

export function parseXml(source: string, options: ParseXmlOptions = {}): XmlElement {
  return new XmlParser(source, options.canonicalPrefixes ?? {}).parse();
}

const NAMED_ENTITIES: Record<string, string> = { lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" };

export function decodeEntities(value: string): string {
  if (!value.includes('&')) return value;
  return value.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|[a-zA-Z]+);/g, (match, body: string) => {
    if (body[0] !== '#') return NAMED_ENTITIES[body] ?? match;
    const code = body[1] === 'x' || body[1] === 'X' ? parseInt(body.slice(2), 16) : parseInt(body.slice(1), 10);
    return Number.isFinite(code) && code >= 0 && code <= 0x10ffff ? String.fromCodePoint(code) : match;
  });
}

type NamespaceScope = Map<string, string>;

class XmlParser {
  private pos = 0;
  private readonly root: XmlElement = { name: '#document', attrs: {}, children: [] };
  private readonly stack: XmlElement[] = [this.root];
  private readonly scopes: NamespaceScope[] = [new Map()];

  constructor(
    private readonly src: string,
    private readonly canonical: Readonly<Record<string, string>>,
  ) {}

  parse(): XmlElement {
    const { src } = this;
    while (this.pos < src.length) {
      const lt = src.indexOf('<', this.pos);
      if (lt < 0) {
        this.appendText(decodeEntities(src.slice(this.pos)));
        break;
      }
      if (lt > this.pos) this.appendText(decodeEntities(src.slice(this.pos, lt)));
      this.pos = lt;
      this.parseMarkup();
    }
    const element = this.root.children.find(isElement);
    if (!element || this.stack.length !== 1) throw new Error('XML_MALFORMED');
    return element;
  }

  private parseMarkup(): void {
    const { src, pos } = this;
    if (src.startsWith('<!--', pos)) this.pos = this.skipPast('-->', pos + 4);
    else if (src.startsWith('<![CDATA[', pos)) {
      const end = src.indexOf(']]>', pos + 9);
      if (end < 0) throw new Error('XML_MALFORMED');
      this.appendText(src.slice(pos + 9, end));
      this.pos = end + 3;
    } else if (src.startsWith('<?', pos)) this.pos = this.skipPast('?>', pos + 2);
    else if (src.startsWith('<!', pos)) this.pos = this.skipDeclaration(pos);
    else if (src.startsWith('</', pos)) this.closeTag();
    else this.openTag();
  }

  private skipPast(token: string, from: number): number {
    const end = this.src.indexOf(token, from);
    if (end < 0) throw new Error('XML_MALFORMED');
    return end + token.length;
  }

  private skipDeclaration(from: number): number {
    const close = this.src.indexOf('>', from);
    const bracket = this.src.indexOf('[', from);
    if (bracket >= 0 && (close < 0 || bracket < close)) return this.skipPast(']>', bracket);
    return this.skipPast('>', from);
  }

  private closeTag(): void {
    const end = this.skipPast('>', this.pos);
    this.pos = end;
    if (this.stack.length <= 1) throw new Error('XML_MALFORMED');
    const element = this.stack.pop()!;
    this.scopes.pop();
    if (element.children.length === 0) element.expanded = true;
  }

  private openTag(): void {
    const { src } = this;
    let i = this.pos + 1;
    const nameStart = i;
    while (i < src.length && !/[\s/>]/.test(src[i])) i += 1;
    const rawName = src.slice(nameStart, i);
    const rawAttrs: Array<[string, string]> = [];
    let selfClosing = false;
    while (i < src.length) {
      const ch = src[i];
      if (ch === '>') { i += 1; break; }
      if (ch === '/' && src[i + 1] === '>') { selfClosing = true; i += 2; break; }
      if (/\s/.test(ch)) { i += 1; continue; }
      i = this.readAttribute(i, rawAttrs);
    }
    this.pos = i;
    this.pushElement(rawName, rawAttrs, selfClosing);
  }

  private readAttribute(start: number, out: Array<[string, string]>): number {
    const { src } = this;
    let i = start;
    while (i < src.length && !/[\s=/>]/.test(src[i])) i += 1;
    const name = src.slice(start, i);
    while (i < src.length && /\s/.test(src[i])) i += 1;
    if (src[i] !== '=') throw new Error('XML_MALFORMED');
    i += 1;
    while (i < src.length && /\s/.test(src[i])) i += 1;
    const quote = src[i];
    if (quote !== '"' && quote !== "'") throw new Error('XML_MALFORMED');
    const end = src.indexOf(quote, i + 1);
    if (end < 0) throw new Error('XML_MALFORMED');
    out.push([name, decodeEntities(src.slice(i + 1, end))]);
    return end + 1;
  }

  private pushElement(rawName: string, rawAttrs: Array<[string, string]>, selfClosing: boolean): void {
    const scope = new Map(this.scopes[this.scopes.length - 1]);
    for (const [name, value] of rawAttrs) {
      if (name === 'xmlns') scope.set('', value);
      else if (name.startsWith('xmlns:')) scope.set(name.slice(6), value);
    }
    const attrs: Record<string, string> = {};
    for (const [name, value] of rawAttrs) {
      const isDeclaration = name === 'xmlns' || name.startsWith('xmlns:');
      attrs[isDeclaration ? name : this.canonicalName(name, scope, false)] = value;
    }
    const element: XmlElement = { name: this.canonicalName(rawName, scope, true), attrs, children: [] };
    this.stack[this.stack.length - 1].children.push(element);
    if (!selfClosing) {
      this.stack.push(element);
      this.scopes.push(scope);
    }
  }

  private canonicalName(raw: string, scope: NamespaceScope, isElementName: boolean): string {
    const colon = raw.indexOf(':');
    const prefix = colon >= 0 ? raw.slice(0, colon) : '';
    if (prefix === '' && !isElementName) return raw;
    const uri = scope.get(prefix);
    const mapped = uri === undefined ? undefined : this.canonical[uri];
    if (mapped === undefined) return raw;
    const local = colon >= 0 ? raw.slice(colon + 1) : raw;
    return mapped === '' ? local : `${mapped}:${local}`;
  }

  private appendText(text: string): void {
    if (text.length === 0 || this.stack.length <= 1) return;
    const children = this.stack[this.stack.length - 1].children;
    const last = children[children.length - 1];
    if (typeof last === 'string') children[children.length - 1] = last + text;
    else children.push(text);
  }
}
