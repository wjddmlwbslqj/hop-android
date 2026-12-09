import { describe, expect, it } from 'vitest';
import { bodyAreaFromPageDef, fitImageToBody, looksLikePng, mmToHu } from './doc-image-geometry';

const PNG = Uint8Array.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, ...new Array(40).fill(1)]);
const A4_BODY = { widthHu: 59528 - 17008, heightHu: 84186 - 9920 };

describe('doc-image-geometry', () => {
  it('derives the text area from a page definition (object, JSON text, garbage)', () => {
    const def = { width: 59528, height: 84186, marginLeft: 8504, marginRight: 8504, marginTop: 5668, marginBottom: 4252 };
    expect(bodyAreaFromPageDef(def)).toEqual(A4_BODY);
    expect(bodyAreaFromPageDef(JSON.stringify(def))).toEqual(A4_BODY);
    expect(bodyAreaFromPageDef('not json').widthHu).toBeGreaterThan(30000);
    expect(bodyAreaFromPageDef(undefined).heightHu).toBeGreaterThan(30000);
    expect(bodyAreaFromPageDef({ width: -5, marginLeft: Number.NaN }).widthHu).toBeGreaterThan(30000);
  });

  it('keeps the natural size when it fits and scales down proportionally when it does not', () => {
    expect(fitImageToBody(200, 100, { body: A4_BODY })).toEqual({ widthHu: 15000, heightHu: 7500 });
    const wide = fitImageToBody(2000, 1000, { body: A4_BODY });
    expect(wide.widthHu).toBe(A4_BODY.widthHu);
    expect(wide.heightHu).toBe(Math.round(A4_BODY.widthHu / 2));
    const tall = fitImageToBody(400, 4000, { body: A4_BODY });
    expect(tall.heightHu).toBe(A4_BODY.heightHu);
    expect(tall.widthHu / tall.heightHu).toBeCloseTo(0.1, 2);
  });

  it('honours a narrower caller cap but never enlarges', () => {
    const capped = fitImageToBody(800, 400, { body: A4_BODY, maxWidthHu: mmToHu(148) });
    expect(capped.widthHu).toBe(mmToHu(148));
    expect(capped.heightHu).toBe(Math.round(mmToHu(148) / 2));
    expect(fitImageToBody(100, 50, { body: A4_BODY, maxWidthHu: mmToHu(148) }).widthHu).toBe(7500);
    expect(fitImageToBody(800, 400, { body: A4_BODY, maxWidthHu: 999999 }).widthHu).toBeLessThanOrEqual(A4_BODY.widthHu);
  });

  it('survives degenerate sizes', () => {
    const tiny = fitImageToBody(0, 0, { body: A4_BODY });
    expect(tiny.widthHu).toBeGreaterThan(0);
    expect(tiny.heightHu).toBeGreaterThan(0);
  });

  it('recognises PNG bytes only', () => {
    expect(looksLikePng(PNG)).toBe(true);
    expect(looksLikePng(Uint8Array.from([1, 2, 3]))).toBe(false);
    expect(looksLikePng(new Uint8Array(100))).toBe(false);
  });
});
