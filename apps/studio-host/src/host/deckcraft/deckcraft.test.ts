import { describe, expect, it } from 'vitest';
import { readZipEntries } from '../../core/docx/zip';
import { createBlankDocument, createBridgeLike, loadRhwp } from '../../test-support/real-rhwp';
import { DESIGN_THEMES } from './deckcraft-themes';
import { buildSlidesZip } from './export-images';
import { computeAlignOffset } from './selection-pane';
import { clampSlideIndex, formatPresenterElapsed, loadSpeakerNotes, saveSpeakerNotes } from './slideshow';

describe('Design theme and slide features', () => {
  it('provides 8 distinct themes with Korean and English labels and fonts', () => {
    expect(DESIGN_THEMES).toHaveLength(8);
    const ids = new Set(DESIGN_THEMES.map((item) => item.id));
    expect(ids.size).toBe(8);
    for (const theme of DESIGN_THEMES) {
      expect(theme.nameKo.length).toBeGreaterThan(0);
      expect(theme.nameEn.length).toBeGreaterThan(0);
      expect(theme.accent).toMatch(/^#[0-9a-f]{6}$/i);
    }
  });

  it('computes all 6 Selection Pane page alignments accurately', () => {
    const rect = { x: 100, y: 120, width: 80, height: 40 };
    expect(computeAlignOffset(800, 1000, rect, 'left')).toEqual({ x: 0, y: 120 });
    expect(computeAlignOffset(800, 1000, rect, 'center')).toEqual({ x: 360, y: 120 });
    expect(computeAlignOffset(800, 1000, rect, 'right')).toEqual({ x: 720, y: 120 });
    expect(computeAlignOffset(800, 1000, rect, 'top')).toEqual({ x: 100, y: 0 });
    expect(computeAlignOffset(800, 1000, rect, 'middle')).toEqual({ x: 100, y: 480 });
    expect(computeAlignOffset(800, 1000, rect, 'bottom')).toEqual({ x: 100, y: 960 });
  });

  it('builds a valid slides ZIP archive round-tripping PNG entries', async () => {
    const fakePng1 = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 1, 2, 3, 4]);
    const fakePng2 = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 5, 6, 7, 8]);
    const zipBytes = await buildSlidesZip([
      { name: 'page-001.png', pngBytes: fakePng1 },
      { name: 'page-002.png', pngBytes: fakePng2 },
    ]);
    const unpacked = await readZipEntries(zipBytes);
    expect(unpacked.size).toBe(2);
    expect(unpacked.get('page-001.png')).toEqual(fakePng1);
    expect(unpacked.get('page-002.png')).toEqual(fakePng2);
  });

  it('clamps slide indices, formats timer, and persists speaker notes cleanly', () => {
    expect(clampSlideIndex(-3, 5)).toBe(0);
    expect(clampSlideIndex(9, 5)).toBe(4);
    expect(clampSlideIndex(2, 0)).toBe(0);
    expect(formatPresenterElapsed(0)).toBe('00:00');
    expect(formatPresenterElapsed(125)).toBe('02:05');

    const map = new Map<string, string>();
    const storage = {
      getItem: (k: string) => map.get(k) ?? null,
      setItem: (k: string, v: string) => {
        map.set(k, v);
      },
    };
    saveSpeakerNotes('sample.hwp', 'Intro talking point', storage);
    expect(loadSpeakerNotes('sample.hwp', storage)).toBe('Intro talking point');
  });

  it('inspects page info and control layouts on real rhwp WASM document', async () => {
    await loadRhwp();
    const doc = createBlankDocument();
    try {
      const bridge = createBridgeLike(doc);
      const info = bridge.getPageInfo(0) as { width: number; height: number };
      expect(info.width).toBeGreaterThan(0);
      expect(info.height).toBeGreaterThan(0);
      const controls = bridge.getPageControlLayout(0) as { controls?: unknown[] };
      expect(Array.isArray(controls.controls)).toBe(true);
    } finally {
      doc.free();
    }
  });
});
