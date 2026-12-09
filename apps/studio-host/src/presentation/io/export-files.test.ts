import { describe, expect, it } from 'vitest';
import { readZipEntries, writeZipEntries } from '../../core/docx/zip';
import {
  MAX_BUNDLE_BYTES, exportFileNames, markdownBundleEntries, planRasterScale, sanitizeFileBase, slideImageName, slideImagePath,
  stripPresentationExtension, utf8ByteLength,
} from './export-files';

describe('sanitizeFileBase', () => {
  it('keeps Korean and spaces, drops the presentation extension', () => {
    expect(sanitizeFileBase('2026 사업 계획.pptx', 'x')).toBe('2026 사업 계획');
    expect(sanitizeFileBase('Quarterly review.PPT', 'x')).toBe('Quarterly review');
    expect(stripPresentationExtension('a.b.pptx')).toBe('a.b');
  });

  it('never lets a path, a traversal or control characters through', () => {
    for (const hostile of ['../../etc/passwd', '..\\..\\win.ini', 'a/b\\c', '..', '.', ' . ', 'x\u0000y', 'a\nb\tc', '<>:"|?*']) {
      const out = sanitizeFileBase(hostile, 'fallback');
      expect(out, hostile).not.toMatch(/[\\/:*?"<>|\u0000-\u001f]/);
      expect(out, hostile).not.toMatch(/^\.+$/);
      expect(out.length, hostile).toBeGreaterThan(0);
    }
    expect(sanitizeFileBase('..', 'fallback')).toBe('fallback');
    expect(sanitizeFileBase('???', 'fallback')).toBe('fallback');
    expect(sanitizeFileBase('', 'fallback')).toBe('fallback');
  });

  it('avoids Windows reserved device names and trailing dots / spaces', () => {
    expect(sanitizeFileBase('CON', 'f')).toBe('_CON');
    expect(sanitizeFileBase('lpt1.txt', 'f')).toBe('_lpt1.txt');
    expect(sanitizeFileBase('Report. . ', 'f')).toBe('Report');
    expect(sanitizeFileBase('console', 'f')).toBe('console');
  });

  it('cuts by UTF-8 bytes so emoji and Hangul are never split, and strips bidi / zero-width controls', () => {
    const emoji = '😀'.repeat(200);
    const out = sanitizeFileBase(emoji, 'f', { maxChars: 10 });
    expect(Array.from(out)).toHaveLength(10);
    expect(out).toBe('😀'.repeat(10));
    expect(sanitizeFileBase('a\u202eb\u200bc', 'f')).toBe('a_b_c');
    expect(utf8ByteLength(sanitizeFileBase('가'.repeat(500), 'f'))).toBeLessThanOrEqual(255);
    expect(sanitizeFileBase('가'.repeat(500), 'f', { maxBytes: 10 })).toBe('가가가');
    expect(sanitizeFileBase('😀'.repeat(50), 'f', { maxBytes: 10 })).toBe('😀😀');
  });
});

describe('export names', () => {
  it('derives every file name from one safe stem', () => {
    const names = exportFileNames('발표/자료.pptx', { handout: '유인물', slides: '슬라이드' });
    expect(names).toEqual({
      base: '발표_자료',
      markdown: '발표_자료.md',
      markdownZip: '발표_자료.zip',
      handout: '발표_자료-유인물.docx',
      pngZip: '발표_자료-슬라이드.zip',
    });
    expect(exportFileNames('', { handout: 'handout', slides: 'slides' }).pngZip).toBe('presentation-slides.zip');
  });

  it('keeps every derived name within 255 UTF-8 bytes, whatever the title and the localized suffixes are', () => {
    for (const title of ['가'.repeat(120), '😀'.repeat(80), 'a'.repeat(400), '가나다.'.repeat(60) + 'pptx']) {
      const names = exportFileNames(title, { handout: '유인물', slides: '슬라이드' });
      for (const name of [names.markdown, names.markdownZip, names.handout, names.pngZip]) {
        expect(utf8ByteLength(name), name).toBeLessThanOrEqual(255);
        expect(name).not.toMatch(/[\ud800-\udfff]/u);
      }
      expect(names.base.length).toBeGreaterThan(0);
    }
    const long = exportFileNames('가'.repeat(80), { handout: '유인물', slides: '슬라이드' });
    expect(utf8ByteLength(long.pngZip)).toBeLessThanOrEqual(255);
    expect(utf8ByteLength(long.handout)).toBeLessThanOrEqual(255);
  });

  it('zero-pads slide image names to at least three digits and keeps them sortable', () => {
    expect(slideImageName(1, 9)).toBe('slide-001.png');
    expect(slideImageName(12, 120)).toBe('slide-012.png');
    expect(slideImageName(7, 1200)).toBe('slide-0007.png');
    expect(slideImageName(0, 0)).toBe('slide-001.png');
    expect(slideImagePath(3, 9)).toBe('images/slide-003.png');
  });
});

describe('markdownBundleEntries', () => {
  const png = (n: number) => new Uint8Array([0x89, 0x50, 0x4e, 0x47, n]);

  it('puts the Markdown first, images after it, and skips empty or duplicate images', () => {
    const entries = markdownBundleEntries({
      markdownName: '발표.md',
      markdown: '# 제목\n',
      images: [{ index1: 1, bytes: png(1) }, { index1: 2, bytes: new Uint8Array() }, { index1: 3, bytes: png(3) }, { index1: 3, bytes: png(9) }],
      totalSlides: 3,
    });
    expect(entries.map((e) => e.name)).toEqual(['발표.md', 'images/slide-001.png', 'images/slide-003.png']);
    expect(new TextDecoder().decode(entries[0].data)).toBe('# 제목\n');
    expect(entries[2].data).toEqual(png(3));
  });

  it('round-trips through the ZIP writer with Korean names', async () => {
    const entries = markdownBundleEntries({ markdownName: '발표.md', markdown: '# a', images: [{ index1: 1, bytes: png(1) }], totalSlides: 1 });
    const zip = await writeZipEntries(entries);
    const read = await readZipEntries(zip);
    expect([...read.keys()]).toEqual(['발표.md', 'images/slide-001.png']);
    expect(read.get('images/slide-001.png')).toEqual(png(1));
  });
});

describe('planRasterScale', () => {
  it('shrinks the images as the deck grows, earlier on Android', () => {
    expect(planRasterScale('zip', 10, 'other')).toBe(2);
    expect(planRasterScale('zip', 10, 'android')).toBe(2);
    expect(planRasterScale('zip', 30, 'android')).toBe(1.5);
    expect(planRasterScale('zip', 30, 'other')).toBe(2);
    expect(planRasterScale('zip', 100, 'other')).toBe(1.5);
    expect(planRasterScale('zip', 100, 'android')).toBe(1);
    expect(planRasterScale('zip', 400, 'other')).toBe(0.75);
  });

  it('never enlarges thumbnails beyond their purpose', () => {
    expect(planRasterScale('thumbnail', 5, 'other')).toBe(1);
    expect(planRasterScale('handout-single', 5, 'other')).toBe(1.5);
    expect(planRasterScale('handout-single', 100, 'android')).toBe(1);
    expect(planRasterScale('thumbnail', 0, 'other')).toBe(1);
    expect(MAX_BUNDLE_BYTES.android).toBeLessThan(MAX_BUNDLE_BYTES.other);
  });
});
