import { describe, expect, it } from 'vitest';
import { sampleDeck } from '../test-support/deck-fixtures';
import { outlineToolEdit, sameOutlineContent } from './outline-tools';
import { flattenDeckToOutline, type OutlineRow } from './slide-outline-model';

let n = 0;
const key = (): string => `new:tool${(n += 1)}`;
const rows = (): OutlineRow[] => flattenDeckToOutline(sampleDeck());
const edited = (r: ReturnType<typeof outlineToolEdit>) => (r.type === 'edit' ? r.edit : null);

describe('outlineToolEdit', () => {
  it('adds a bullet after the current row, focus on the new row', () => {
    const base = rows();
    const bullet = base.findIndex((r) => r.kind === 'bullet');
    const out = edited(outlineToolEdit(base, bullet, 'addRow', key));
    expect(out?.rows).toHaveLength(base.length + 1);
    expect(out?.focus).toBe(bullet + 1);
    expect(out?.rows[bullet + 1].text).toBe('');
  });

  it('add item never promotes: repeated calls on an empty row stack siblings of the same level', () => {
    let current = rows();
    const bullet = current.findIndex((r) => r.kind === 'bullet');
    let at = bullet;
    for (let i = 0; i < 5; i += 1) {
      const out = edited(outlineToolEdit(current, at, 'addRow', key));
      expect(out).not.toBeNull();
      current = out!.rows;
      at = out!.focus;
    }
    expect(current).toHaveLength(rows().length + 5);
    expect(current.slice(bullet, bullet + 6).map((r) => r.level)).toEqual(Array(6).fill(rows()[bullet].level));
    expect(current.filter((r) => r.kind === 'title')).toHaveLength(rows().filter((r) => r.kind === 'title').length);
  });

  it('add item on a title row adds its first bullet', () => {
    const base = rows();
    const out = edited(outlineToolEdit(base, 0, 'addRow', key));
    expect(out?.rows[1]).toMatchObject({ kind: 'bullet', level: 1, text: '' });
    expect(out?.focus).toBe(1);
  });

  it('adds an empty slide after the whole slide group of the row', () => {
    const base = rows();
    const bullet = base.findIndex((r) => r.kind === 'bullet');
    const out = edited(outlineToolEdit(base, bullet, 'addSlide', key));
    expect(out).not.toBeNull();
    const added = out!.rows[out!.focus];
    expect(added).toMatchObject({ kind: 'title', level: 0, text: '', slideId: null });
    // everything of the original slide stays above it
    expect(out!.rows.slice(0, out!.focus).filter((r) => r.slideId === base[bullet].slideId)).toHaveLength(
      base.filter((r) => r.slideId === base[bullet].slideId).length,
    );
  });

  it('indent / outdent / move report no change at the edges', () => {
    const base = rows();
    expect(outlineToolEdit(base, 0, 'up', key).type).toBe('none');
    expect(outlineToolEdit(base, 0, 'outdent', key).type).toBe('none');
    expect(outlineToolEdit(base, 0, 'indent', key).type).toBe('none');
    expect(outlineToolEdit(base, base.length - 1, 'down', key).type).toBe('none');
  });

  it('delete removes a bullet and keeps a valid focus index', () => {
    const base = rows();
    const bullet = base.findIndex((r) => r.kind === 'bullet');
    const out = edited(outlineToolEdit(base, bullet, 'delete', key));
    expect(out?.rows).toHaveLength(base.length - 1);
    expect(out!.focus).toBeGreaterThanOrEqual(0);
    expect(out!.focus).toBeLessThan(out!.rows.length);
  });

  it('delete on a title removes the whole slide; the last slide is protected', () => {
    const base = rows();
    const second = base.findIndex((r) => r.kind === 'title' && r.slideId === 's2');
    const out = edited(outlineToolEdit(base, second, 'delete', key));
    expect(out?.rows.some((r) => r.slideId === 's2')).toBe(false);
    const single = base.filter((r) => r.slideId === base[0].slideId);
    expect(outlineToolEdit(single, 0, 'delete', key).type).toBe('lastSlide');
  });

  it('ignores an out-of-range row', () => {
    expect(outlineToolEdit(rows(), 999, 'delete', key).type).toBe('none');
    expect(outlineToolEdit([], 0, 'addRow', key).type).toBe('none');
  });
});

describe('sameOutlineContent', () => {
  it('ignores keys but not text, level, kind or owner', () => {
    const a = rows();
    const b = a.map((r) => ({ ...r, key: `other:${r.key}` }));
    expect(sameOutlineContent(a, b)).toBe(true);
    expect(sameOutlineContent(a, a.slice(1))).toBe(false);
    expect(sameOutlineContent(a, a.map((r, i) => (i === 1 ? { ...r, text: `${r.text}!` } : r)))).toBe(false);
    expect(sameOutlineContent(a, a.map((r, i) => (i === 1 ? { ...r, level: r.level + 1 } : r)))).toBe(false);
  });
});
