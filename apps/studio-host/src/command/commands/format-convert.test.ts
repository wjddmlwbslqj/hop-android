import { describe, expect, it } from 'vitest';
import { convertFormatLabel, convertTargetFor } from './format-convert';
import { conversionNoticesMessage } from '../../ui/conversion-notices';

describe('file:convert-format', () => {
  it('offers the counterpart of word-processing formats only', () => {
    expect(convertTargetFor('a.hwp')).toBe('hwpx');
    expect(convertTargetFor('a.HWPX')).toBe('hwp');
    expect(convertTargetFor('a.docx')).toBe('doc');
    expect(convertTargetFor('a.doc')).toBe('docx');
    expect(convertTargetFor('a.xlsx')).toBeNull();
    expect(convertTargetFor('a.md')).toBeNull();
    expect(convertTargetFor('')).toBeNull();
  });

  it('names the target format in the label and falls back to the generic label', () => {
    expect(convertFormatLabel('a.hwp')).toContain('HWPX');
    expect(convertFormatLabel('a.docx')).toContain('DOC');
    expect(convertFormatLabel('a.txt')).not.toMatch(/HWPX|DOCX/);
  });
});

describe('conversionNoticesMessage', () => {
  const echo = (key: string, params?: Record<string, string>) => (params ? `${key}:${JSON.stringify(params)}` : key);

  it('is null when nothing was lost', () => {
    expect(conversionNoticesMessage([], echo)).toBeNull();
  });

  it('lists every notice under a header with stringified params', () => {
    const message = conversionNoticesMessage([{ key: 'k.a' }, { key: 'k.b', params: { n: 2 } }], echo);
    expect(message?.split('\n')).toEqual(['hop.formatConvert.noticesHeader', '• k.a', '• k.b:{"n":"2"}']);
  });
});
