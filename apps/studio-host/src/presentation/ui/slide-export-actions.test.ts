import { describe, expect, it, vi } from 'vitest';
import type { DocxBlock, DocxDocument } from '../../core/docx/docx-model';
import { readZipEntries } from '../../core/docx/zip';
import type { TransferResult } from '../../host/workspace-transfer';
import { DEFAULT_EXPORT_OPTIONS, type SlideExportOptions } from '../model/export-options';
import { createSampleDeck } from '../model/sample-decks';
import type { PresentationDeck } from '../model/slide-model';
import { runSlideExport, type ExportActionDeps, type ExportProgress } from './slide-export-actions';

const STRINGS: Record<string, string> = {
  'hop.slideExport.handoutSuffix': 'handout',
  'hop.slideExport.slidesSuffix': 'slides',
  'hop.slideExport.notesLabel': 'Notes',
  'hop.slideExport.slideLabel': 'Slide {n}',
};
const tr = (key: string, params?: Record<string, string | number>): string => {
  const base = STRINGS[key] ?? key;
  return params ? base.replace(/\{(\w+)\}/g, (_, name: string) => String(params[name])) : base;
};
const PNG = new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10, 1, 2, 3]);
const fakeRender = async () => ({ bytes: PNG, pixelWidth: 960, pixelHeight: 540 });

interface Harness {
  deps: ExportActionDeps;
  delivered: Array<{ bytes: Uint8Array; name: string; mime: string }>;
  opened: Array<{ document: DocxDocument; fileName: string }>;
  deck: PresentationDeck;
}

function harness(patch: Partial<ExportActionDeps> = {}, openResult: TransferResult = { ok: true }, deck = createSampleDeck('pitch', 'en')): Harness {
  const delivered: Harness['delivered'] = [];
  const opened: Harness['opened'] = [];
  const deps: ExportActionDeps = {
    getDeck: () => deck,
    deliver: (bytes, name, mime) => delivered.push({ bytes, name, mime }),
    openDocx: async (document, fileName) => {
      opened.push({ document, fileName });
      return openResult;
    },
    platform: () => 'other',
    tr,
    render: fakeRender,
    yieldToUi: () => Promise.resolve(),
    ...patch,
  };
  return { deps, delivered, opened, deck };
}

function options(patch: Partial<SlideExportOptions> & { format: SlideExportOptions['format'] }): SlideExportOptions {
  return { ...DEFAULT_EXPORT_OPTIONS, ...patch, markdown: { ...DEFAULT_EXPORT_OPTIONS.markdown, ...patch.markdown }, handout: { ...DEFAULT_EXPORT_OPTIONS.handout, ...patch.handout } };
}

const run = (o: SlideExportOptions, extra: { isCancelled?: () => boolean; onProgress?: (p: ExportProgress) => void } = {}) =>
  ({ options: o, onProgress: extra.onProgress ?? (() => undefined), isCancelled: extra.isCancelled ?? (() => false) });

const decode = (bytes: Uint8Array) => new TextDecoder().decode(bytes);
const imageRuns = (doc: DocxDocument): number =>
  doc.blocks.filter((b: DocxBlock) => b.kind === 'paragraph' && b.runs.some((r) => r.image)).length;

describe('markdown export', () => {
  it('delivers one .md named after the deck, with notes only when asked', async () => {
    const h = harness();
    const outcome = await runSlideExport(h.deps, run(options({ format: 'markdown', markdown: { includeNotes: true, withImages: false } })));
    expect(outcome).toEqual({ kind: 'saved', fileName: 'Business_Pitch.md', skipped: 0 });
    expect(h.delivered).toHaveLength(1);
    expect(h.delivered[0].name).toBe('Business_Pitch.md');
    expect(h.delivered[0].mime).toMatch(/^text\/markdown/);
    const withNotes = decode(h.delivered[0].bytes);
    expect(withNotes).toContain('Notes');
    expect(withNotes).toContain('Introduce the core product vision');

    const h2 = harness();
    await runSlideExport(h2.deps, run(options({ format: 'markdown', markdown: { includeNotes: false, withImages: false } })));
    expect(decode(h2.delivered[0].bytes)).not.toContain('Introduce the core product vision');
  });

  it('with images builds a ZIP: the .md first, then images/slide-NNN.png, linked from the text', async () => {
    const h = harness();
    const outcome = await runSlideExport(h.deps, run(options({ format: 'markdown', markdown: { includeNotes: true, withImages: true } })));
    const total = h.deck.slides.length;
    expect(outcome).toEqual({ kind: 'saved', fileName: 'Business_Pitch.zip', skipped: 0 });
    expect(h.delivered[0]).toMatchObject({ name: 'Business_Pitch.zip', mime: 'application/zip' });
    const entries = await readZipEntries(h.delivered[0].bytes);
    const names = [...entries.keys()];
    expect(names[0]).toBe('Business_Pitch.md');
    expect(names.slice(1)).toEqual(Array.from({ length: total }, (_, i) => `images/slide-${String(i + 1).padStart(3, '0')}.png`));
    const markdown = decode(entries.get('Business_Pitch.md') as Uint8Array);
    expect(markdown).toContain('](images/slide-001.png)');
    expect(entries.get('images/slide-001.png')).toEqual(PNG);
  });

  it('leaves out the image of a slide that could not be rendered and says how many', async () => {
    let call = 0;
    const h = harness({
      render: async () => {
        call += 1;
        if (call === 2) throw new Error('boom');
        return { bytes: PNG, pixelWidth: 10, pixelHeight: 10 };
      },
    });
    const outcome = await runSlideExport(h.deps, run(options({ format: 'markdown', markdown: { includeNotes: false, withImages: true } })));
    expect(outcome).toMatchObject({ kind: 'saved', skipped: 1 });
    const entries = await readZipEntries(h.delivered[0].bytes);
    expect(entries.has('images/slide-002.png')).toBe(false);
    expect(decode(entries.get('Business_Pitch.md') as Uint8Array)).not.toContain('images/slide-002.png');
  });
});

describe('PNG ZIP export', () => {
  it('stores slide-001.png ... in a ZIP named after the deck', async () => {
    const h = harness();
    const outcome = await runSlideExport(h.deps, run(options({ format: 'png-zip' })));
    expect(outcome).toMatchObject({ kind: 'saved', fileName: 'Business_Pitch-slides.zip' });
    const entries = await readZipEntries(h.delivered[0].bytes);
    expect([...entries.keys()]).toEqual(h.deck.slides.map((_, i) => `slide-${String(i + 1).padStart(3, '0')}.png`));
    expect(h.delivered[0].mime).toBe('application/zip');
  });

  it('fails clearly when no slide could be rendered', async () => {
    const h = harness({ render: async () => { throw new Error('no canvas'); } });
    const outcome = await runSlideExport(h.deps, run(options({ format: 'png-zip' })));
    expect(outcome).toEqual({ kind: 'error', message: 'hop.slideExport.errRender' });
    expect(h.delivered).toHaveLength(0);
  });
});

describe('handout export', () => {
  it('opens a Word document with one picture per slide through the hand-over', async () => {
    const h = harness();
    const outcome = await runSlideExport(h.deps, run(options({ format: 'handout', handout: { slidesPerPage: 2, includeNotes: true, includeContent: true } })));
    expect(outcome).toEqual({ kind: 'opened', fileName: 'Business_Pitch-handout.docx', skipped: 0 });
    expect(h.opened).toHaveLength(1);
    expect(h.opened[0].fileName).toBe('Business_Pitch-handout.docx');
    expect(imageRuns(h.opened[0].document)).toBe(h.deck.slides.length);
    expect(h.delivered).toHaveLength(0);
  });

  it('reports a missing document workspace, a refusal and a failing receiver differently', async () => {
    const message = async (result: TransferResult) => {
      const h = harness({}, result);
      const outcome = await runSlideExport(h.deps, run(options({ format: 'handout' })));
      return outcome.kind === 'error' ? outcome.message : outcome.kind;
    };
    await expect(message({ ok: false, reason: 'no-receiver' })).resolves.toBe('hop.slideExport.errNoDocument');
    await expect(message({ ok: false, reason: 'rejected' })).resolves.toBe('hop.slideExport.errOpenRefused');
    await expect(message({ ok: false, reason: 'receiver-error' })).resolves.toBe('hop.slideExport.errFailed');
  });
});

describe('safety', () => {
  it('cancels between slides without delivering anything', async () => {
    let rendered = 0;
    const h = harness({ render: async () => { rendered += 1; return { bytes: PNG, pixelWidth: 1, pixelHeight: 1 }; } });
    const outcome = await runSlideExport(h.deps, run(options({ format: 'png-zip' }), { isCancelled: () => rendered >= 1 }));
    expect(outcome).toEqual({ kind: 'cancelled' });
    expect(h.delivered).toHaveLength(0);
  });

  it('exports a snapshot: edits while the images render do not leak into the file', async () => {
    const deck = createSampleDeck('pitch', 'en');
    const h = harness({
      render: async () => {
        deck.title = 'Changed_Midway.pptx';
        deck.slides[0].notes = 'edited notes';
        return { bytes: PNG, pixelWidth: 1, pixelHeight: 1 };
      },
    }, { ok: true }, deck);
    const outcome = await runSlideExport(h.deps, run(options({ format: 'markdown', markdown: { includeNotes: true, withImages: true } })));
    expect(outcome).toMatchObject({ fileName: 'Business_Pitch.zip' });
    const entries = await readZipEntries(h.delivered[0].bytes);
    const markdown = decode(entries.get('Business_Pitch.md') as Uint8Array);
    expect(markdown).not.toContain('edited notes');
    expect(markdown).toContain('Introduce the core product vision');
  });

  it('never lets a hostile title reach the file name as a path', async () => {
    const deck = createSampleDeck('pitch', 'en');
    deck.title = '..\\..//evil<>:"|?*.pptx';
    const h = harness({}, { ok: true }, deck);
    await runSlideExport(h.deps, run(options({ format: 'markdown' })));
    const name = h.delivered[0].name;
    expect(name).toMatch(/\.md$/);
    expect(name).not.toMatch(/[\\/:*?"<>|]/);
    expect(name.startsWith('.')).toBe(false);
  });

  it('turns an unexpected exception into an error outcome (and keeps the text out of it)', async () => {
    const h = harness({ getDeck: () => { throw new Error('secret slide text'); } });
    const outcome = await runSlideExport(h.deps, run(options({ format: 'markdown' })));
    expect(outcome).toEqual({ kind: 'error', message: 'hop.slideExport.errFailed' });
  });

  it('reports render progress for every slide, then the build phase', async () => {
    const progress: ExportProgress[] = [];
    const h = harness();
    await runSlideExport(h.deps, run(options({ format: 'png-zip' }), { onProgress: (p) => progress.push(p) }));
    const total = h.deck.slides.length;
    expect(progress[0]).toEqual({ phase: 'render', done: 0, total });
    expect(progress.filter((p) => p.phase === 'render').pop()).toEqual({ phase: 'render', done: total, total });
    expect(progress[progress.length - 1]).toEqual({ phase: 'build' });
  });

  it('uses the lower raster budget on Android', async () => {
    const scales: number[] = [];
    const render = vi.fn(async (_d: PresentationDeck, _s: unknown, scale: number) => {
      scales.push(scale);
      return { bytes: PNG, pixelWidth: 1, pixelHeight: 1 };
    });
    const deck = createSampleDeck('lecture', 'en');
    const h = harness({ render, platform: () => 'android' }, { ok: true }, deck);
    await runSlideExport(h.deps, run(options({ format: 'png-zip' })));
    expect(new Set(scales).size).toBe(1);
    expect(scales[0]).toBeGreaterThan(0);
    expect(scales[0]).toBeLessThanOrEqual(2);
  });
});
