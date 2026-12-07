// Test-only helpers for reading WordprocessingML produced by the DOCX writer.

import { attr, childElements, findDescendants, firstChild, isElement, textContent, type XmlElement } from '../xml';

/** All descendants named `name`, including ones nested inside other matches. */
export function allDescendants(root: XmlElement, name: string): XmlElement[] {
  const out: XmlElement[] = [];
  const visit = (element: XmlElement): void => {
    for (const child of element.children) {
      if (!isElement(child)) continue;
      if (child.name === name) out.push(child);
      visit(child);
    }
  };
  visit(root);
  return out;
}

/** Visible text of a paragraph: `w:t` text, tabs as '\t', breaks as '\n'. */
export function paragraphText(paragraph: XmlElement): string {
  let text = '';
  for (const run of allDescendants(paragraph, 'w:r')) {
    for (const child of childElements(run)) {
      if (child.name === 'w:t') text += textContent(child);
      else if (child.name === 'w:tab') text += '\t';
      else if (child.name === 'w:br') text += '\n';
    }
  }
  return text;
}

/** Top-level body paragraphs (not inside tables). */
export function bodyParagraphs(documentRoot: XmlElement): XmlElement[] {
  const body = firstChild(documentRoot, 'w:body');
  return body ? childElements(body, 'w:p') : [];
}

/** The first run whose text is exactly `text`. */
export function runWithText(root: XmlElement, text: string): XmlElement {
  const run = allDescendants(root, 'w:r').find((candidate) => childElements(candidate, 'w:t').map(textContent).join('') === text);
  if (!run) throw new Error('run not found');
  return run;
}

/** `{ childName: w:val or '' }` of a properties element such as `w:rPr` or `w:pPr`. */
export function propertyValues(properties: XmlElement | null): Record<string, string> {
  const values: Record<string, string> = {};
  for (const child of properties ? childElements(properties) : []) values[child.name] = attr(child, 'w:val') ?? '';
  return values;
}

export function attrs(element: XmlElement | null): Record<string, string> {
  return element ? { ...element.attrs } : {};
}

export { findDescendants, firstChild, childElements, textContent, attr };
