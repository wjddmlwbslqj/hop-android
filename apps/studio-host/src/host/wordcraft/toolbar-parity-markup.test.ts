/**
 * The Hangul toolbar groups that give the HWP/HWPX flavour the same tools as the Word ribbon.
 * Pure markup contract (no DOM): order, accessibility, translations, and that the toolbar's scroll
 * structure (upstream IconToolbarScroller) and header/footer hiding keep working.
 */
import { describe, expect, it } from 'vitest';
import studioHtml from '../../../index.html?raw';
import upstreamEn from '@upstream/i18n/locales/en';
import upstreamKo from '@upstream/i18n/locales/ko';
import hopEn from '../../hop-i18n/locales/en';
import hopKo from '../../hop-i18n/locales/ko';

interface Node {
  tag: string;
  attrs: Record<string, string>;
  children: Node[];
  text: string;
  html: string;
}

const VOID = new Set(['input', 'br', 'img', 'meta', 'link', 'hr']);

/** A tiny well-formed-HTML reader: enough for the studio shell, no dependency on a DOM. */
function parse(html: string): Node {
  const root: Node = { tag: '#root', attrs: {}, children: [], text: '', html: '' };
  const stack = [root];
  const re = /<!--[\s\S]*?-->|<\/([a-zA-Z0-9-]+)\s*>|<([a-zA-Z0-9-]+)((?:\s+[^\s=>/]+(?:\s*=\s*(?:"[^"]*"|'[^']*'))?)*)\s*(\/?)>|([^<]+)/g;
  let match: RegExpExecArray | null;
  while ((match = re.exec(html))) {
    const [, closing, opening, rawAttrs, selfClose, text] = match;
    const top = stack[stack.length - 1];
    if (closing) {
      if (stack.length > 1) stack.pop();
    } else if (opening) {
      const attrs: Record<string, string> = {};
      for (const [, name, , dq, sq] of (rawAttrs ?? '').matchAll(/([^\s=>/]+)(\s*=\s*(?:"([^"]*)"|'([^']*)'))?/g)) {
        attrs[name] = dq ?? sq ?? '';
      }
      const node: Node = { tag: opening.toLowerCase(), attrs, children: [], text: '', html: '' };
      top.children.push(node);
      if (!VOID.has(node.tag) && !selfClose) stack.push(node);
    } else if (text) {
      top.text += text;
      top.children.push({ tag: '#text', attrs: {}, children: [], text, html: '' });
    }
  }
  return root;
}

const dom = parse(studioHtml.replace(/<!--[\s\S]*?-->/g, ''));

function find(node: Node, predicate: (n: Node) => boolean, out: Node[] = []): Node[] {
  if (predicate(node)) out.push(node);
  for (const child of node.children) find(child, predicate, out);
  return out;
}

const classes = (n: Node) => (n.attrs.class ?? '').split(/\s+/).filter(Boolean);
const byId = (id: string) => find(dom, (n) => n.attrs.id === id)[0];
const textOf = (n: Node): string => (n.tag === '#text' ? n.text : n.tag === 'br' ? '\n' : n.children.map(textOf).join(''));
const squash = (s: string) => s.replace(/\s+/g, ' ').trim();

const koCatalog: Record<string, string> = { ...upstreamKo, ...hopKo };
const enCatalog: Record<string, string> = { ...upstreamEn, ...hopEn };

const toolbar = byId('icon-toolbar');
const viewport = byId('icon-toolbar-viewport');
const track = find(viewport, (n) => classes(n).includes('tb-scroll-track'))[0];
const trackItems = track.children.filter((n) => n.tag !== '#text');
const parityGroups = trackItems.filter((n) => classes(n).includes('tb-parity-group'));

const cmdsIn = (n: Node) => find(n, (x) => x.attrs['data-cmd'] !== undefined).map((x) => x.attrs['data-cmd']);

describe('Hangul toolbar scroll structure', () => {
  it('keeps the upstream scroller markup: prev, viewport > track, next', () => {
    const direct = toolbar.children.filter((n) => n.tag !== '#text');
    expect(direct.map((n) => n.attrs.id ?? n.tag)).toEqual(['icon-toolbar-prev', 'icon-toolbar-viewport', 'icon-toolbar-next', 'file-input']);
    expect(classes(viewport)).toContain('tb-scroll-viewport');
    expect(byId('icon-toolbar-prev').attrs['aria-controls']).toBe('icon-toolbar-viewport');
    expect(byId('icon-toolbar-next').attrs['aria-controls']).toBe('icon-toolbar-viewport');
    expect(toolbar.attrs.role).toBe('region');
  });

  it('keeps every toolbar group a direct child of the track (header/footer mode hides them there)', () => {
    const groups = find(toolbar, (n) => classes(n).includes('tb-group') && n.tag === 'div');
    for (const group of groups) expect(trackItems, JSON.stringify(group.attrs)).toContain(group);
  });
});

describe('Hangul toolbar parity groups', () => {
  it('sit after the existing groups and before the header/footer group', () => {
    expect(parityGroups).toHaveLength(2);
    const order = trackItems.filter((n) => classes(n).includes('tb-group'));
    const first = order.indexOf(parityGroups[0]);
    const hf = order.findIndex((n) => classes(n).includes('tb-headerfooter-group'));
    expect(first).toBeGreaterThan(0);
    expect(order.indexOf(parityGroups[1])).toBe(first + 1);
    expect(hf).toBe(first + 2);
    // Every parity group is preceded by a divider like the other groups.
    for (const group of parityGroups) {
      const before = trackItems[trackItems.indexOf(group) - 1];
      expect(classes(before)).toContain('tb-sep');
    }
  });

  it('format group: styles and margins menus, then font size, case and clear formatting', () => {
    expect(cmdsIn(parityGroups[0])).toEqual([
      'format:style-normal', 'format:style-h1', 'format:style-h2', 'format:style-h3',
      'page:margin-normal', 'page:margin-narrow', 'page:margin-wide',
      'format:grow-font', 'format:shrink-font', 'format:change-case', 'format:clear-formatting',
    ]);
  });

  it('document group: tools first, the two reading-mode toggles last', () => {
    expect(cmdsIn(parityGroups[1])).toEqual([
      'tools:tell-me', 'view:headings-panel', 'tools:word-count', 'tools:read-aloud', 'view:dark-pages', 'view:focus-mode',
    ]);
  });

  it('exposes the toggles as switches that start off (the reading-mode controller syncs them)', () => {
    const toggles = find(parityGroups[1], (n) => n.attrs.role === 'switch');
    expect(toggles.map((n) => n.attrs['data-cmd'])).toEqual(['view:dark-pages', 'view:focus-mode']);
    for (const toggle of toggles) expect(toggle.attrs['aria-checked']).toBe('false');
    // And nothing else is a switch.
    expect(find(parityGroups[0], (n) => n.attrs.role === 'switch')).toEqual([]);
  });

  it('labels each group for assistive technology, with a translation key', () => {
    for (const group of parityGroups) {
      expect(group.attrs.role).toBe('group');
      expect(group.attrs['aria-label']).toBeTruthy();
      const key = group.attrs['data-i18n-aria-label'];
      expect(koCatalog[key], key).toBe(group.attrs['aria-label']);
      expect(enCatalog[key], key).toBeTruthy();
    }
  });

  it('menus are real menus: popup button + role=menu + role=menuitem entries wired to commands', () => {
    const splits = find(parityGroups[0], (n) => classes(n).includes('tb-split'));
    expect(splits).toHaveLength(2);
    for (const split of splits) {
      expect(classes(split)).toContain('tb-split-solo');
      const opener = find(split, (n) => classes(n).includes('tb-split-arrow'))[0];
      expect(opener.tag).toBe('button');
      expect(opener.attrs['aria-haspopup']).toBe('menu');
      expect(opener.attrs['aria-expanded']).toBe('false');
      const menu = find(split, (n) => classes(n).includes('tb-split-menu'))[0];
      expect(menu.attrs.role).toBe('menu');
      const items = find(menu, (n) => classes(n).includes('tb-split-item'));
      expect(items.length).toBeGreaterThanOrEqual(3);
      for (const item of items) {
        expect(item.attrs.role).toBe('menuitem');
        expect(item.attrs['data-cmd']).toMatch(/^(format:style|page:margin)-/);
      }
    }
  });

  it('every button has a tooltip, an icon and a two-line-or-shorter translated label that matches the Korean catalog', () => {
    const buttons = find(parityGroups[0], (n) => n.tag === 'button' && classes(n).includes('tb-btn'))
      .concat(find(parityGroups[1], (n) => n.tag === 'button' && classes(n).includes('tb-btn')));
    expect(buttons).toHaveLength(12);
    for (const button of buttons) {
      const id = button.attrs['data-cmd'] ?? button.attrs['aria-haspopup'];
      expect(button.attrs.title, id).toBeTruthy();
      const titleKey = button.attrs['data-i18n-title'];
      expect(squash(koCatalog[titleKey] ?? ''), `${id} title key ${titleKey}`).toBe(squash(button.attrs.title));
      expect(enCatalog[titleKey], titleKey).toBeTruthy();

      expect(find(button, (n) => classes(n).includes('tb-icon-text'))).toHaveLength(1);
      const label = find(button, (n) => classes(n).includes('tb-label'))[0];
      const key = label.attrs['data-i18n-lines'] ?? label.attrs['data-i18n'];
      expect(key, id).toBeTruthy();
      expect(squash(textOf(label)), `${id} markup text`).toBe(squash(koCatalog[key].replace(/\n/g, ' ')));
      if (label.attrs['data-i18n-lines']) {
        expect(textOf(label).split('\n'), `${id} markup lines`).toEqual(koCatalog[key].split('\n'));
      }
      for (const catalog of [koCatalog, enCatalog]) {
        const lines = catalog[key].split('\n');
        expect(lines.length, `${key}`).toBeLessThanOrEqual(2);
        for (const line of lines) expect(line.length, `${key}: ${line}`).toBeLessThanOrEqual(10);
      }
    }
  });

  it('menu entries are translated with the Word ribbon strings (one wording across both flavours)', () => {
    const entries = find(parityGroups[0], (n) => classes(n).includes('tb-split-item'));
    for (const entry of entries) {
      const key = entry.attrs['data-i18n'];
      expect(key).toMatch(/^hop\.wordRibbon\.(style|margin)/);
      expect(squash(textOf(entry))).toBe(koCatalog[key]);
      expect(enCatalog[key]).toBeTruthy();
    }
  });

  it('button commands never collide with menu commands (one place per command inside the groups)', () => {
    const all = [...cmdsIn(parityGroups[0]), ...cmdsIn(parityGroups[1])];
    expect(new Set(all).size).toBe(all.length);
  });
});
