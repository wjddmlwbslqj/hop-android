/**
 * Markdown (CommonMark + GFM tables) escaping helpers (pure).
 *
 * Goal: slide text must round-trip as literal text through any CommonMark/GFM renderer, so nothing a
 * slide author typed can turn into emphasis, links, raw HTML, headings, lists, quotes or tables.
 */
import { cleanText, collapseWhitespace } from '../model/slide-text';

const LETTER_OR_DIGIT = /[\p{L}\p{N}]/u;

function escapeUnderscores(text: string): string {
  let out = '';
  for (let i = 0; i < text.length; i += 1) {
    const ch = text[i];
    if (ch !== '_') { out += ch; continue; }
    const inWord = LETTER_OR_DIGIT.test(text[i - 1] ?? ' ') && LETTER_OR_DIGIT.test(text[i + 1] ?? ' ');
    out += inWord ? ch : '\\_';
  }
  return out;
}

/** Escapes inline syntax in ONE line of text. Does not escape line-start (block) syntax or `|`. */
export function escapeMarkdownInline(line: string): string {
  let out = cleanText(line).replace(/[\\`*[\]<]/g, '\\$&');
  out = escapeUnderscores(out);
  if ((out.match(/~/g) ?? []).length >= 2) out = out.replace(/~/g, '\\~');
  return out.replace(/&(#?[A-Za-z0-9]+;)/g, '\\&$1');
}

/** Escapes syntax that is only special at the start of a line (headings, quotes, lists, rules, fences). */
export function escapeMarkdownBlockStart(line: string): string {
  return line
    .replace(/^(\s*)(#{1,6})(\s|$)/, '$1\\$2$3')
    .replace(/^(\s*)>/, '$1\\>')
    .replace(/^(\s*)(?=(?:-+|=+)\s*$)/, '$1\\')
    .replace(/^(\s*)([-+])(\s|$)/, '$1\\$2$3')
    .replace(/^(\s*)(\d{1,9})([.)])(\s|$)/, '$1$2\\$3$4');
}

/** One paragraph of body text: lines are joined with hard breaks. */
export function escapeMarkdownParagraph(text: string): string {
  return cleanText(text)
    .split(/\r?\n|\r/)
    .map((line) => escapeMarkdownBlockStart(escapeMarkdownInline(line.trim())))
    .filter((line) => line !== '')
    .join('  \n');
}

/** Text of a list item / heading: single line, inline escaped. */
export function escapeMarkdownLine(text: string): string {
  return escapeMarkdownInline(collapseWhitespace(text));
}

export function escapeMarkdownHeading(text: string): string {
  return escapeMarkdownLine(text).replace(/(^|\s)(#+)$/, '$1\\$2');
}

/** GFM table cell: pipes escaped, line breaks become `<br>`. */
export function escapeMarkdownCell(text: string): string {
  return cleanText(text)
    .split(/\r?\n|\r/)
    .map((line) => escapeMarkdownInline(line.trim()).replace(/\|/g, '\\|'))
    .join('<br>')
    .trim();
}

export function escapeMarkdownAlt(text: string): string {
  return escapeMarkdownLine(text).replace(/!/g, '\\!');
}

const SAFE_DATA_URL = /^data:image\/(?:png|jpe?g|gif|webp);base64,[A-Za-z0-9+/=]+$/;

/**
 * A URL that is safe to place in `![alt](url)`: base64 image data URLs, or relative/http(s) paths
 * (spaces and parentheses percent-encoded). Anything else (javascript:, data:text/html, ...) -> null.
 */
export function safeMarkdownImageUrl(raw: string): string | null {
  const url = cleanText(raw).trim();
  if (url === '' || /[\r\n]/.test(url)) return null;
  if (url.startsWith('data:')) return SAFE_DATA_URL.test(url) ? url : null;
  if (/^[a-z][a-z0-9+.-]*:/i.test(url) && !/^https?:/i.test(url)) return null;
  if (url.startsWith('//')) return null;
  return url.replace(/[ ()<>\\]/g, (c) => `%${c.charCodeAt(0).toString(16).toUpperCase().padStart(2, '0')}`);
}
