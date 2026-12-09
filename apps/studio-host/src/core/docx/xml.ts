export interface XmlElement {
  name: string;
  local: string;
  attrs: Record<string, string>;
  children: Array<XmlElement | string>;
}

const ENTITY_MAP: Record<string, string> = {
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'",
};

export function localName(name: string): string {
  const colon = name.indexOf(':');
  return colon === -1 ? name : name.slice(colon + 1);
}

export function decodeXmlEntities(text: string): string {
  if (!text.includes('&')) return text;
  return text.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|[a-zA-Z]+);/g, (full, entity: string) => {
    if (entity.startsWith('#x')) {
      const cp = Number.parseInt(entity.slice(2), 16);
      return Number.isFinite(cp) ? String.fromCodePoint(cp) : full;
    }
    if (entity.startsWith('#')) {
      const cp = Number.parseInt(entity.slice(1), 10);
      return Number.isFinite(cp) ? String.fromCodePoint(cp) : full;
    }
    return ENTITY_MAP[entity] ?? full;
  });
}

/**
 * Code points outside the XML 1.0 `Char` production: C0 controls except TAB/LF/CR, the noncharacters
 * U+FFFE/U+FFFF and LONE surrogates. The `u` flag makes the regex walk code points, so the two halves of a
 * valid surrogate pair (emoji, rare CJK) are consumed together and never match.
 */
// eslint-disable-next-line no-control-regex
const ILLEGAL_XML_CHARS = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uD800-\uDFFF\uFFFE\uFFFF]/gu;

/**
 * THE shared XML 1.0 text sanitizer: every OOXML writer (docx, xlsx, pptx, charts) and the SVG builders go
 * through it (via `escapeXml`). A single illegal character makes a part not well-formed and Office reports the
 * whole file as damaged.
 */
export function stripIllegalXmlChars(text: string): string {
  return text.replace(ILLEGAL_XML_CHARS, '');
}

export function escapeXml(text: string): string {
  return stripIllegalXmlChars(text)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

function parseAttributes(raw: string): Record<string, string> {
  const attrs: Record<string, string> = {};
  const re = /([^\s=/>]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  let match: RegExpExecArray | null;
  while ((match = re.exec(raw)) !== null) {
    attrs[match[1]] = decodeXmlEntities(match[2] ?? match[3] ?? '');
  }
  return attrs;
}

function skipSpecialTag(source: string, start: number): number {
  if (source.startsWith('<!--', start)) {
    const end = source.indexOf('-->', start + 4);
    return end === -1 ? source.length : end + 3;
  }
  if (source.startsWith('<?', start)) {
    const end = source.indexOf('?>', start + 2);
    return end === -1 ? source.length : end + 2;
  }
  if (source.startsWith('<!', start)) {
    const end = source.indexOf('>', start + 2);
    return end === -1 ? source.length : end + 1;
  }
  return -1;
}

export function parseXml(rawSource: string): XmlElement {
  const source = rawSource.charCodeAt(0) === 0xfeff ? rawSource.slice(1) : rawSource;
  const root: XmlElement = { name: '#root', local: '#root', attrs: {}, children: [] };
  const stack: XmlElement[] = [root];
  let cursor = 0;

  while (cursor < source.length) {
    const lt = source.indexOf('<', cursor);
    if (lt === -1) {
      const tail = source.slice(cursor);
      if (tail) stack[stack.length - 1].children.push(decodeXmlEntities(tail));
      break;
    }
    if (lt > cursor) {
      stack[stack.length - 1].children.push(decodeXmlEntities(source.slice(cursor, lt)));
    }
    if (source.startsWith('<![CDATA[', lt)) {
      const end = source.indexOf(']]>', lt + 9);
      const closeIdx = end === -1 ? source.length : end;
      stack[stack.length - 1].children.push(source.slice(lt + 9, closeIdx));
      cursor = end === -1 ? source.length : end + 3;
      continue;
    }
    const specialEnd = skipSpecialTag(source, lt);
    if (specialEnd !== -1) {
      cursor = specialEnd;
      continue;
    }
    const gt = source.indexOf('>', lt + 1);
    if (gt === -1) break;
    const rawTag = source.slice(lt + 1, gt);
    cursor = gt + 1;

    if (rawTag.startsWith('/')) {
      const closeName = rawTag.slice(1).trim();
      while (stack.length > 1) {
        const popped = stack.pop()!;
        if (popped.name === closeName || popped.local === localName(closeName)) break;
      }
      continue;
    }

    const selfClosing = rawTag.endsWith('/');
    const body = (selfClosing ? rawTag.slice(0, -1) : rawTag).trim();
    const spaceIdx = body.search(/\s/);
    const name = spaceIdx === -1 ? body : body.slice(0, spaceIdx);
    const attrText = spaceIdx === -1 ? '' : body.slice(spaceIdx + 1);
    const element: XmlElement = {
      name,
      local: localName(name),
      attrs: parseAttributes(attrText),
      children: [],
    };
    stack[stack.length - 1].children.push(element);
    if (!selfClosing) stack.push(element);
  }

  const first = root.children.find((node): node is XmlElement => typeof node !== 'string');
  if (!first) throw new Error('Invalid XML document: missing root element');
  return first;
}

export function childElements(el: XmlElement | null | undefined, local?: string): XmlElement[] {
  if (!el) return [];
  const result: XmlElement[] = [];
  for (const child of el.children) {
    if (typeof child === 'string') continue;
    if (!local || child.local === local) result.push(child);
  }
  return result;
}

export function firstChild(el: XmlElement | null | undefined, local: string): XmlElement | null {
  if (!el) return null;
  for (const child of el.children) {
    if (typeof child !== 'string' && child.local === local) return child;
  }
  return null;
}

export function findDescendants(el: XmlElement | null | undefined, local: string): XmlElement[] {
  if (!el) return [];
  const matches: XmlElement[] = [];
  const visit = (node: XmlElement) => {
    for (const child of node.children) {
      if (typeof child === 'string') continue;
      if (child.local === local) matches.push(child);
      visit(child);
    }
  };
  visit(el);
  return matches;
}

export function attr(el: XmlElement | null | undefined, name: string): string | undefined {
  if (!el) return undefined;
  if (el.attrs[name] !== undefined) return el.attrs[name];
  const wantLocal = localName(name);
  for (const [key, value] of Object.entries(el.attrs)) {
    if (localName(key) === wantLocal) return value;
  }
  return undefined;
}

export function textContent(el: XmlElement | null | undefined): string {
  if (!el) return '';
  let out = '';
  for (const child of el.children) {
    out += typeof child === 'string' ? child : textContent(child);
  }
  return out;
}
