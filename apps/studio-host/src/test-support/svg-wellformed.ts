/**
 * Strict-enough XML well-formedness check for the SVG strings produced by the pure builders (Vitest runs in node,
 * where DOMParser does not exist). Catches unescaped text/attributes, unbalanced tags and duplicate attributes.
 * Returns null when well formed, otherwise a short reason.
 */
const ENTITY = /&(?:amp|lt|gt|quot|apos|#\d+|#x[0-9a-fA-F]+);/y;
// eslint-disable-next-line no-control-regex
const FORBIDDEN_CHAR = /[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/;

function checkText(text: string): string | null {
  if (FORBIDDEN_CHAR.test(text)) return 'forbidden control character';
  for (let i = 0; i < text.length; i += 1) {
    if (text[i] === '<') return 'raw "<" in text';
    if (text[i] === '&') {
      ENTITY.lastIndex = i;
      if (!ENTITY.test(text)) return `bad entity near "${text.slice(i, i + 8)}"`;
    }
  }
  return null;
}

export function svgWellFormedError(source: string): string | null {
  const stack: string[] = [];
  let rootCount = 0;
  let i = 0;
  while (i < source.length) {
    const lt = source.indexOf('<', i);
    if (lt === -1) {
      const tail = checkText(source.slice(i));
      if (tail) return tail;
      if (source.slice(i).trim() && stack.length === 0) return 'text outside root';
      break;
    }
    const text = source.slice(i, lt);
    const textError = checkText(text);
    if (textError) return textError;
    if (text.trim() && stack.length === 0) return 'text outside root';

    const tag = /^<(\/?)([A-Za-z_][\w:.-]*)((?:\s+[A-Za-z_][\w:.-]*\s*=\s*(?:"[^"<]*"|'[^'<]*'))*)\s*(\/?)>/.exec(source.slice(lt));
    if (!tag) return `malformed tag at ${lt}: ${source.slice(lt, lt + 40)}`;
    const [whole, closing, name, attrText, selfClose] = tag;
    const attrNames = [...attrText.matchAll(/([A-Za-z_][\w:.-]*)\s*=\s*("[^"<]*"|'[^'<]*')/g)];
    const seen = new Set<string>();
    for (const [, attrName, quoted] of attrNames) {
      if (seen.has(attrName)) return `duplicate attribute ${attrName} on <${name}>`;
      seen.add(attrName);
      const valueError = checkText(quoted.slice(1, -1));
      if (valueError) return `attribute ${attrName}: ${valueError}`;
    }
    if (closing) {
      if (stack.pop() !== name) return `mismatched </${name}>`;
    } else {
      if (stack.length === 0) rootCount += 1;
      if (!selfClose) stack.push(name);
    }
    i = lt + whole.length;
  }
  if (stack.length) return `unclosed <${stack[stack.length - 1]}>`;
  if (rootCount !== 1) return `expected exactly 1 root element, found ${rootCount}`;
  return null;
}
