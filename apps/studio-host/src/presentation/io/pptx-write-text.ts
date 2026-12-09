/**
 * Paragraphs and runs of a text body (`a:p` / `a:r` / `a:br`) for the PPTX writer (pure).
 *
 * Line breaks inside a run become `a:br` (PowerPoint does not break a line at an LF inside `a:t`), run sizes are clamped to
 * the schema range, and the element opacity is carried as `a:alpha` on the text colour so the text fades like the rest.
 */
import { escapeXml } from '../../core/docx/xml';
import type { TextAlign, TextParagraph, TextRun } from '../model/slide-model';
import { clamp, colorXml, finiteOr, fontHundredths } from './pptx-write-fill';

const ALGN_MAP: Readonly<Record<TextAlign, string>> = { left: 'l', center: 'ctr', right: 'r' };
const DEFAULT_FONT = '맑은 고딕';
const EMPTY_PARAGRAPH = '<a:p><a:endParaRPr lang="ko-KR"/></a:p>';
/** ST_TextSpacingPercentOrPercentString: 0..13200000 (thousandths of a percent). */
const MAX_LINE_SPACING = 13_200_000;

export interface TextBodyStyle {
  /** Typeface of a run without `fontFamily`. */
  font?: string;
  /** `RRGGBB` of a run without `color`. */
  color?: string;
  /** `a:alpha` of every run colour (element opacity). */
  alpha?: number;
}

/** `lvl`/`marL`/`indent` attributes for an indented paragraph (empty string for level 0). Only bulleted paragraphs hang. */
function paragraphLevelAttrs(level: number | undefined, bulleted: boolean): string {
  const lvl = Math.max(0, Math.min(8, Math.trunc(finiteOr(level, 0))));
  if (lvl === 0) return '';
  return ` marL="${lvl * 457200}" indent="${bulleted ? -228600 : 0}" lvl="${lvl}"`;
}

function bulletXml(bullet: TextParagraph['bullet']): string {
  if (bullet === 'bullet') return '<a:buFont typeface="맑은 고딕"/><a:buChar char="•"/>';
  if (bullet === 'number') return '<a:buAutoNum type="arabicPeriod"/>';
  return '<a:buNone/>';
}

function lineSpacingXml(lineHeight: number | undefined): string {
  if (typeof lineHeight !== 'number' || !Number.isFinite(lineHeight) || lineHeight <= 0) return '';
  return `<a:lnSpc><a:spcPct val="${clamp(Math.round(lineHeight * 100000), 1000, MAX_LINE_SPACING)}"/></a:lnSpc>`;
}

function runAttrs(run: TextRun): string {
  return [
    'lang="ko-KR"',
    `sz="${fontHundredths(run.fontSize)}"`,
    run.bold ? 'b="1"' : '',
    run.italic ? 'i="1"' : '',
    run.underline ? 'u="sng"' : '',
    run.strikethrough ? 'strike="sngStrike"' : '',
  ].filter(Boolean).join(' ');
}

function runPropertiesXml(run: TextRun, style: TextBodyStyle): string {
  const font = escapeXml(run.fontFamily || style.font || DEFAULT_FONT);
  const fill = `<a:solidFill>${colorXml(run.color, style.color ?? '1E293B', style.alpha)}</a:solidFill>`;
  return `<a:rPr ${runAttrs(run)}>${fill}<a:latin typeface="${font}"/><a:ea typeface="${font}"/></a:rPr>`;
}

/** `a:r` for every line of the run, `a:br` between them (a run that is only a line break gives one `a:br`). */
function runXml(run: TextRun, style: TextBodyStyle): string {
  const lines = String(run.text ?? '').split(/\r\n|\r|\n/);
  const rPr = runPropertiesXml(run, style);
  return lines
    .map((line, idx) => {
      const br = idx === 0 ? '' : `<a:br>${rPr}</a:br>`;
      return line === '' && lines.length > 1 ? br : `${br}<a:r>${rPr}<a:t>${escapeXml(line)}</a:t></a:r>`;
    })
    .join('');
}

export function serializeParagraphs(paragraphs: TextParagraph[], style: TextBodyStyle = {}): string {
  if (paragraphs.length === 0) return EMPTY_PARAGRAPH;
  return paragraphs.map((p) => {
    const algn = p.align && Object.hasOwn(ALGN_MAP, p.align) ? ` algn="${ALGN_MAP[p.align]}"` : '';
    const level = paragraphLevelAttrs(p.level, p.bullet === 'bullet' || p.bullet === 'number');
    const pPr = `<a:pPr${level}${algn}>${lineSpacingXml(p.lineHeight)}${bulletXml(p.bullet)}</a:pPr>`;
    const runs = p.runs.map((run) => runXml(run, style)).join('');
    return `<a:p>${pPr}${runs || '<a:endParaRPr lang="ko-KR"/>'}</a:p>`;
  }).join('');
}
