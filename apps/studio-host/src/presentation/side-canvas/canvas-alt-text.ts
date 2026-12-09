/**
 * Human readable first line of a picture description (PURE). It is what a screen reader announces for the picture,
 * so it names the kind of graphic and a few of its words; the machine-readable carrier follows on the next line.
 */
import type { ChartSpec } from '../../charts/chart-spec';
import type { SlideElement, TextParagraph } from '../model/slide-model';

const MAX_SNIPPETS = 6;
const MAX_SNIPPET_CHARS = 28;

function paragraphText(paragraphs: readonly TextParagraph[]): string {
  return paragraphs.map((p) => p.runs.map((r) => r.text).join('')).join(' ');
}

function clip(text: string): string {
  const flat = text.replace(/\s+/g, ' ').trim();
  return flat.length > MAX_SNIPPET_CHARS ? `${flat.slice(0, MAX_SNIPPET_CHARS - 1)}…` : flat;
}

/** Words written inside the diagram, bottom to top, at most a handful. */
export function diagramTexts(elements: readonly SlideElement[]): string[] {
  const out: string[] = [];
  for (const el of [...elements].sort((a, b) => a.zIndex - b.zIndex)) {
    if (out.length >= MAX_SNIPPETS) break;
    if (el.kind === 'text' || el.kind === 'shape') {
      const text = clip(paragraphText(el.paragraphs));
      if (text) out.push(text);
    } else if (el.kind === 'image' && el.alt) {
      out.push(clip(el.alt));
    }
  }
  return out;
}

/** `label: a · b · c`, or just the label when the diagram has no words. */
export function diagramSummary(label: string, elements: readonly SlideElement[]): string {
  const texts = diagramTexts(elements);
  return texts.length ? `${label}: ${texts.join(' · ')}` : label;
}

/** `label: title` or `label: series, series`. */
export function chartSummary(label: string, spec: ChartSpec): string {
  const title = spec.title?.trim();
  if (title) return `${label}: ${clip(title)}`;
  const names = spec.series.map((s) => clip(s.name)).filter(Boolean).slice(0, 4);
  return names.length ? `${label}: ${names.join(', ')}` : label;
}
