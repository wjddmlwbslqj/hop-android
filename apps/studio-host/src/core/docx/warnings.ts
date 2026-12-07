// Conversion warnings are short, content-free codes (e.g. 'docx:footnotes-dropped').
// They never contain document text, file names or other user data.

export const DOCX_WARNING_CODES = [
  'docx:footnotes-flattened',
  'docx:endnotes-flattened',
  'docx:comments-dropped',
  'docx:fields-flattened',
  'docx:tracked-deletions-dropped',
  'docx:tracked-insertions-accepted',
  'docx:unsupported-image-skipped',
  'docx:missing-image-skipped',
  'docx:shapes-dropped',
  'docx:text-boxes-flattened',
  'docx:charts-dropped',
  'docx:equations-flattened',
  'docx:header-variants-dropped',
  'docx:continuous-section-paged',
  'docx:table-grid-repaired',
  'docx:nesting-too-deep',
  'docx:ruby-flattened',
  'docx:hidden-text-dropped',
  'docx:alt-chunks-dropped',
  'docx:caps-dropped',
  'docx:hyperlinks-dropped',
  'docx:macros-dropped',
  'docx:properties-dropped',
  'docx:styles-flattened',
  // Export (HWPX -> DOCX) only:
  'docx:equations-dropped',
  'docx:objects-dropped',
  'docx:memos-dropped',
  'docx:captions-flattened',
] as const;

export type DocxWarning = (typeof DOCX_WARNING_CODES)[number];

export class WarningSink {
  private readonly codes = new Set<string>();

  add(code: DocxWarning): void {
    this.codes.add(code);
  }

  list(): string[] {
    return [...this.codes];
  }
}
