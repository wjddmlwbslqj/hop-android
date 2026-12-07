import { DEFAULT_CHAR_FORMAT, type Block, type CharFormat, type DocModel } from '../model';

type BaseKey = Pick<CharFormat, 'fontLatin' | 'fontEastAsian' | 'sizePt' | 'color'>;

/**
 * Run formatting for `w:docDefaults`: the fonts, size and color covering the
 * most text. Emphasis (bold, underline, highlight, ...) always stays on runs.
 */
export function baseCharFormat(model: DocModel): CharFormat {
  const weights = new Map<string, { key: BaseKey; weight: number }>();
  const visit = (blocks: Block[] | null): void => {
    for (const block of blocks ?? []) {
      if (block.kind === 'table') {
        for (const row of block.rows) for (const cell of row.cells) visit(cell.blocks);
        continue;
      }
      count(weights, block.markChar, 1);
      for (const inline of block.inlines) {
        if (inline.kind === 'text') count(weights, inline.char, inline.text.length * 2);
        else if (inline.kind === 'note') visit(inline.blocks);
      }
    }
  };
  for (const section of model.sections) {
    visit(section.blocks);
    visit(section.header);
    visit(section.footer);
  }
  let best: { key: BaseKey; weight: number } | null = null;
  for (const entry of weights.values()) if (!best || entry.weight > best.weight) best = entry;
  return { ...DEFAULT_CHAR_FORMAT, ...(best?.key ?? {}) };
}

function count(weights: Map<string, { key: BaseKey; weight: number }>, char: CharFormat, weight: number): void {
  const key: BaseKey = { fontLatin: char.fontLatin, fontEastAsian: char.fontEastAsian, sizePt: char.sizePt, color: char.color };
  const id = JSON.stringify(key);
  const entry = weights.get(id);
  if (entry) entry.weight += weight;
  else weights.set(id, { key, weight });
}
