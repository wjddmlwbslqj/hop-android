import { isElement, type XmlElement } from './xml';

const XML_DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

// XML 1.0 forbids most C0 control characters even when escaped.
// eslint-disable-next-line no-control-regex
const INVALID_XML_CHARS = /[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g;

export function escapeXmlText(value: string): string {
  return value
    .replace(INVALID_XML_CHARS, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

export function escapeXmlAttr(value: string): string {
  return escapeXmlText(value)
    .replace(/"/g, '&quot;')
    .replace(/\t/g, '&#9;')
    .replace(/\n/g, '&#10;')
    .replace(/\r/g, '&#13;');
}

export function serializeXml(root: XmlElement, withDeclaration = true): string {
  const parts: string[] = withDeclaration ? [XML_DECLARATION] : [];
  writeElement(root, parts);
  return parts.join('');
}

function writeElement(element: XmlElement, parts: string[]): void {
  parts.push('<', element.name);
  for (const [key, value] of Object.entries(element.attrs)) {
    parts.push(' ', key, '="', escapeXmlAttr(value), '"');
  }
  if (element.children.length === 0) {
    parts.push(element.expanded ? `></${element.name}>` : '/>');
    return;
  }
  parts.push('>');
  for (const child of element.children) {
    if (isElement(child)) writeElement(child, parts);
    else parts.push(escapeXmlText(child));
  }
  parts.push('</', element.name, '>');
}
