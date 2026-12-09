import { describe, expect, it } from 'vitest';
import {
  escapeMarkdownBlockStart,
  escapeMarkdownCell,
  escapeMarkdownHeading,
  escapeMarkdownInline,
  escapeMarkdownParagraph,
  safeMarkdownImageUrl,
} from './markdown-escape';

describe('markdown-escape', () => {
  it('escapes inline syntax but leaves Korean text alone', () => {
    expect(escapeMarkdownInline('가*나*다 [x] `y` <b>')).toBe('가\\*나\\*다 \\[x\\] \\`y\\` \\<b>');
    expect(escapeMarkdownInline('안녕하세요 세계')).toBe('안녕하세요 세계');
  });

  it('keeps intra-word underscores but escapes standalone ones', () => {
    expect(escapeMarkdownInline('snake_case _x_')).toBe('snake_case \\_x\\_');
  });

  it('neutralises block starts so lines never become headings, lists, quotes or rules', () => {
    expect(escapeMarkdownBlockStart('# 제목')).toBe('\\# 제목');
    expect(escapeMarkdownBlockStart('> 인용')).toBe('\\> 인용');
    expect(escapeMarkdownBlockStart('- 항목')).toBe('\\- 항목');
    expect(escapeMarkdownBlockStart('1. 항목')).toBe('1\\. 항목');
    expect(escapeMarkdownBlockStart('---')).toBe('\\---');
  });

  it('never leaves a bare setext underline after a hard break', () => {
    expect(escapeMarkdownParagraph('제목\n=')).toBe('제목  \n\\=');
    expect(escapeMarkdownParagraph('제목\n--')).toBe('제목  \n\\--');
  });

  it('keeps the whole closing hash run of a heading as literal text', () => {
    expect(escapeMarkdownHeading('#')).toBe('\\#');
    expect(escapeMarkdownHeading('a ##')).toBe('a \\##');
    expect(escapeMarkdownHeading('C#')).toBe('C#');
  });

  it('escapes pipes and turns line breaks in cells into <br>', () => {
    expect(escapeMarkdownCell('a|b\nc')).toBe('a\\|b<br>c');
  });

  it('only allows safe image URLs', () => {
    expect(safeMarkdownImageUrl('javascript:alert(1)')).toBeNull();
    expect(safeMarkdownImageUrl('data:text/html;base64,AAAA')).toBeNull();
    expect(safeMarkdownImageUrl('//evil.example/x.png')).toBeNull();
    expect(safeMarkdownImageUrl('data:image/png;base64,AAAA')).toBe('data:image/png;base64,AAAA');
    expect(safeMarkdownImageUrl('images/슬라이드 1 (a).png')).toBe('images/슬라이드%201%20%28a%29.png');
  });
});
