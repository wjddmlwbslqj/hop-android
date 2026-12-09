import { describe, expect, it } from 'vitest';
import { decodeGraphicSpec, encodeGraphicSpec, validateGraphicSpec, type GraphicSpec } from './graphic-spec-codec';

function spec(canvas: Record<string, unknown>): GraphicSpec {
  return {
    v: 1,
    kind: 'diagram',
    canvas: { w: 640, h: 360, ratio: '16:9', ...canvas } as GraphicSpec['canvas'],
    createdBy: 'hop',
    elements: [{ kind: 'shape', preset: 'rect', x: 1, y: 2, w: 30, h: 20 }],
  };
}

describe('GraphicCanvas.bg (side canvas background)', () => {
  it('keeps an optional transparent or white background through the carrier', () => {
    for (const bg of ['transparent', 'white'] as const) {
      expect(decodeGraphicSpec(encodeGraphicSpec(spec({ bg }))!)?.canvas.bg).toBe(bg);
    }
    expect(decodeGraphicSpec(encodeGraphicSpec(spec({}))!)?.canvas).not.toHaveProperty('bg');
  });

  it('rejects any other background value and unknown canvas keys', () => {
    for (const bg of ['red', 1, null, '', 'url(x)']) {
      expect(validateGraphicSpec(spec({ bg }))).toBeNull();
    }
    expect(validateGraphicSpec(spec({ extra: 1 }))).toBeNull();
  });
});
