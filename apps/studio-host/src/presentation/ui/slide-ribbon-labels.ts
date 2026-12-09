/**
 * Accessible names of the slide ribbon buttons whose face is only a glyph (↩, ⬅, ▭ …): screen readers would announce
 * the glyph otherwise (jr-10). `mkBtn` in slide-ribbon.ts sets `aria-label` and `title` from this table.
 */
export const GLYPH_BUTTON_LABEL_KEYS: Readonly<Record<string, string>> = {
  undo: 'hop.slideA11y.undo',
  redo: 'hop.slideA11y.redo',
  'font-up': 'hop.slideA11y.fontUp',
  'font-down': 'hop.slideA11y.fontDown',
  bold: 'hop.slideA11y.bold',
  italic: 'hop.slideA11y.italic',
  underline: 'hop.slideA11y.underline',
  'align-left': 'hop.slideA11y.alignLeft',
  'align-center': 'hop.slideA11y.alignCenter',
  'align-right': 'hop.slideA11y.alignRight',
  bullet: 'hop.slideA11y.bullet',
  number: 'hop.slideA11y.number',
  'shape-rect': 'hop.slideA11y.shapeRect',
  'shape-roundRect': 'hop.slideA11y.shapeRoundRect',
  'shape-ellipse': 'hop.slideA11y.shapeEllipse',
  'shape-triangle': 'hop.slideA11y.shapeTriangle',
  'shape-arrow': 'hop.slideA11y.shapeArrow',
  'shape-callout': 'hop.slideA11y.shapeCallout',
  'shape-star': 'hop.slideA11y.shapeStar',
  'shape-line': 'hop.slideA11y.shapeLine',
  'aspect-16-9': 'hop.slideA11y.aspect169',
  'aspect-4-3': 'hop.slideA11y.aspect43',
};

/** A face without any letter (only symbols / digits / punctuation) needs an explicit accessible name. */
export function isGlyphOnlyLabel(label: string): boolean {
  return !/\p{L}{2,}|[\uAC00-\uD7A3]/u.test(label);
}
