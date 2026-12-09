/**
 * Real rhwp engine: Hangul (HWPX) and Word (DOCX) documents with headings -> outline source -> deck.
 * Documents are built through the app's own importer, then saved with the app's own writers and reloaded,
 * so the paragraph / heading / list information comes from files, not from the in-memory builder.
 */
import { HwpDocument } from '@wasm/rhwp.js';
import { beforeAll, describe, expect, it } from 'vitest';
import type { DocumentInfo } from '@/upstream/core';
import { exportWasmToDocx, hydrateDocxDocumentIntoWasm, loadDocxIntoWasm, type DocxWasmTarget } from '../../core/docx';
import { readZipEntries, writeZipEntries } from '../../core/docx/zip';
import { parseMarkdownToDocxDoc } from '../../core/formats/markdown';
import type { TextElement } from '../../presentation/model/slide-model';
import { createBlankDocument, createBridgeLike, loadRhwp } from '../../test-support/real-rhwp';
import { collectDocOutlineSourceSync, type DocOutlineWasmLike } from '../bridges/doc-outline-source';
import { createWorkspaceTransferHub, type DeckOpenTransfer } from '../workspace-transfer';
import { convertDocumentToSlides, type DocToDeckWasm } from './doc-to-deck-command';
import { createDeckFromDocument, planDeckDraft, type DocToDeckInput } from './doc-to-deck-model';

type Doc = ReturnType<typeof createBlankDocument>;

const labels = { intro: '개요', chunkTitle: (n: number) => `내용 ${n}`, untitled: '제목 없음' };

function targetOf(doc: Doc, fileName: string): DocxWasmTarget {
  return {
    fileName,
    doc: doc as unknown as DocxWasmTarget['doc'],
    createNewDocument() {
      doc.createBlankDocument();
      return JSON.parse(doc.getDocumentInfo()) as DocumentInfo;
    },
    getDocumentInfo() {
      return JSON.parse(doc.getDocumentInfo()) as DocumentInfo;
    },
  };
}

function markdownDoc(md: string): Doc {
  const doc = createBlankDocument();
  hydrateDocxDocumentIntoWasm(targetOf(doc, 'src.docx'), parseMarkdownToDocxDoc(md), 'src.docx');
  return doc;
}

/** Plain (not bold, body-sized) paragraphs: the way an ordinary word-processor document looks to the collector. */
function plainDoc(lines: string[]): Doc {
  const doc = createBlankDocument();
  lines.forEach((line, i) => {
    if (i > 0) doc.splitParagraph(0, i - 1, doc.getParagraphLength(0, i - 1));
    if (line) doc.insertText(0, i, 0, line);
  });
  return doc;
}

/** The engine as the app's WasmBridge exposes it to HOP code (`bridge.doc` is the raw document). */
function bridgeOf(doc: Doc, fileName: string): DocToDeckWasm {
  return {
    fileName,
    pageCount: doc.pageCount(),
    doc: doc as unknown as DocOutlineWasmLike,
    getParagraphCount: (s) => doc.getParagraphCount(s),
    getParagraphLength: (s, p) => doc.getParagraphLength(s, p),
    getTextRange: (s, p, a, b) => doc.getTextRange(s, p, a, b),
  };
}

function reloadHwpx(doc: Doc): Doc {
  return new HwpDocument(doc.exportHwpx());
}

async function reloadDocx(doc: Doc): Promise<Doc> {
  const bridge = { ...createBridgeLike(doc), doc: doc as unknown as Parameters<typeof exportWasmToDocx>[0] };
  const bytes = await exportWasmToDocx(bridge as unknown as Parameters<typeof exportWasmToDocx>[0]);
  const out = createBlankDocument();
  await loadDocxIntoWasm(targetOf(out, 'reloaded.docx') as Parameters<typeof loadDocxIntoWasm>[0], bytes, 'reloaded.docx');
  return out;
}

const REPORT = [
  '# 2026 사업 계획',
  '',
  '머리말 문단입니다.',
  '',
  '## 시장 현황',
  '',
  '시장 규모는 3.5조 원입니다. 성장률은 8%입니다.',
  '',
  '### 세부 항목',
  '',
  '하위 설명입니다.',
  '',
  '## 추진 전략',
  '',
  '점유율을 확대합니다.',
  '',
  '## 일정',
  '',
  '분기별로 점검합니다.',
].join('\n');

const bodyOf = (slide: { elements: unknown[] }): string[] =>
  (slide.elements as TextElement[]).filter((e) => e.kind === 'text').flatMap((e) => e.paragraphs.map((q) => q.runs.map((r) => r.text).join('')));

function inputFor(doc: Doc, fileName: string): DocToDeckInput {
  return { source: collectDocOutlineSourceSync(bridgeOf(doc, fileName)), fileName, lang: 'ko', labels };
}

describe.each([
  ['HWPX', (doc: Doc) => Promise.resolve(reloadHwpx(doc)), 'plan.hwpx'],
  ['DOCX', reloadDocx, 'plan.docx'],
] as const)('%s file -> slides (real engine)', (_name, reload, fileName) => {
  beforeAll(async () => {
    await loadRhwp();
  });

  it('finds the headings and body paragraphs of a reloaded file', async () => {
    const doc = await reload(markdownDoc(REPORT));
    const { entries } = collectDocOutlineSourceSync(bridgeOf(doc, fileName));
    const flat = entries.map((e) => `${e.kind === 'heading' ? `H${e.level}` : 'P'}:${e.text}`);
    expect(flat).toEqual([
      'H1:2026 사업 계획', 'P:머리말 문단입니다.', 'H2:시장 현황', 'P:시장 규모는 3.5조 원입니다. 성장률은 8%입니다.',
      'H3:세부 항목', 'P:하위 설명입니다.', 'H2:추진 전략', 'P:점유율을 확대합니다.', 'H2:일정', 'P:분기별로 점검합니다.',
    ]);
  });

  it('builds the expected deck: title, content slides, nested sub-heading and speaker notes', async () => {
    const doc = await reload(markdownDoc(REPORT));
    const input = inputFor(doc, fileName);
    const result = createDeckFromDocument(input, { notesFromBody: true });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.deck.slides.map((s) => s.title)).toEqual(['2026 사업 계획', '개요', '시장 현황', '추진 전략', '일정']);
    expect(result.name).toBe('2026 사업 계획.pptx');
    expect(bodyOf(result.deck.slides[2])).toEqual(['시장 현황', '시장 규모는 3.5조 원입니다.', '성장률은 8%입니다.', '세부 항목', '하위 설명입니다.']);
    expect(result.deck.slides[2].notes).toContain('시장 규모는 3.5조 원입니다. 성장률은 8%입니다.');
    expect(result.preview.counts).toEqual({ h1: 1, h2: 3, h3: 1, paragraphs: 5 });
  });

  it('hands the deck over through the transfer hub (fake receiver) in one call', async () => {
    const doc = await reload(markdownDoc(REPORT));
    const hub = createWorkspaceTransferHub();
    const received: DeckOpenTransfer[] = [];
    hub.registerReceiver('deck.open', (payload) => { received.push(payload); });
    const done = await convertDocumentToSlides({ wasm: bridgeOf(doc, fileName), hub, lang: 'ko' }, { themeId: 'executive' });
    expect(done.handOver).toEqual({ ok: true, slideCount: 5 });
    expect(received).toHaveLength(1);
    expect(received[0].deck.themeId).toBe('executive');
    expect(received[0].name).toBe('2026 사업 계획.pptx');
    // without a receiver the same call explains why instead of throwing
    const lonely = await convertDocumentToSlides({ wasm: bridgeOf(doc, fileName), hub: createWorkspaceTransferHub(), lang: 'ko' });
    expect(lonely.handOver).toEqual({ ok: false, reason: 'no-receiver' });
    expect(lonely.message).not.toContain('hop.docToDeck');
  });

  it('keeps list flags and nesting from the file', async () => {
    const doc = plainDoc(['앞 문단입니다.', '뒤 문단입니다.', '일반 문단입니다.']);
    const bulletId = (doc as unknown as { ensureDefaultBullet(g: string): number }).ensureDefaultBullet('●');
    doc.applyParaFormat(0, 0, JSON.stringify({ headType: 'Bullet', numberingId: bulletId, paraLevel: 0 }));
    doc.applyParaFormat(0, 1, JSON.stringify({ headType: 'Bullet', numberingId: bulletId, paraLevel: 1 }));
    const reloaded = await reload(doc);
    const paragraphs = collectDocOutlineSourceSync(bridgeOf(reloaded, fileName)).entries.filter((e) => e.kind === 'paragraph');
    expect(paragraphs.map((e) => e.kind === 'paragraph' && e.text)).toEqual(['앞 문단입니다.', '뒤 문단입니다.', '일반 문단입니다.']);
    expect(paragraphs.slice(0, 2).map((e) => e.kind === 'paragraph' && e.listed)).toEqual([true, true]);
    // the DOCX writer spreads a list to its neighbours, so only the Hangul file keeps the plain paragraph plain
    if (fileName.endsWith('.hwpx')) expect(paragraphs[2].kind === 'paragraph' && paragraphs[2].listed).toBe(false);
  });

  it('a document without headings becomes groups of paragraphs', async () => {
    const md = Array.from({ length: 8 }, (_v, i) => `이것은 ${i + 1}번째 문단입니다. 두 번째 문장입니다.`).join('\n\n');
    const doc = await reload(markdownDoc(md));
    const plan = planDeckDraft(inputFor(doc, fileName));
    expect(plan.preview.structure).toBe('paragraphs');
    expect(plan.preview.notices.map((n) => n.code)).toEqual(['no-headings']);
    expect(plan.preview.slides[0]).toMatchObject({ kind: 'title', title: 'plan' });
    expect(plan.preview.slides.slice(1).map((s) => s.title)).toEqual(['내용 1', '내용 2', '내용 3']);
  });

  it('only level-3 headings with duplicate titles and empty paragraphs between them', async () => {
    const doc = await reload(plainDoc(['', '', '내용 앞의 빈 문단입니다.', '', '', '둘째 내용입니다. 😀', '']));
    const body = collectDocOutlineSourceSync(bridgeOf(doc, fileName));
    expect(body.entries.every((e) => e.kind === 'paragraph' && e.text.length > 0)).toBe(true);
    const md = ['### 첫째', '', '첫째 내용입니다.', '', '### 첫째', '', '둘째 내용입니다.'].join('\n');
    const source = collectDocOutlineSourceSync(bridgeOf(await reload(markdownDoc(md)), fileName));
    const plan = planDeckDraft({ source, fileName, lang: 'ko', labels }, { coverSlide: false });
    expect(plan.preview.notices.map((n) => n.code)).toContain('level3-promoted');
    expect(plan.preview.slides.map((s) => s.title).filter((x) => x === '첫째')).toHaveLength(2);
    const result = createDeckFromDocument({ source, fileName, lang: 'ko', labels });
    expect(result.ok && result.deck.slides.some((s) => bodyOf(s).join('').includes('둘째 내용입니다.'))).toBe(true);
  });

  it('Korean numbered headings are found, and can be switched off', async () => {
    const md = ['# 규정', '', '제2장 총칙', '', '내용이 이어집니다.', '', '1.2 적용 범위', '', '대상은 전 직원입니다.'].join('\n');
    const source = collectDocOutlineSourceSync(bridgeOf(await reload(markdownDoc(md)), fileName));
    const headingTexts = source.entries.filter((e) => e.kind === 'heading').map((e) => e.kind === 'heading' && e.text);
    expect(headingTexts).toEqual(expect.arrayContaining(['규정', '제2장 총칙', '1.2 적용 범위']));
    const withAuto = planDeckDraft({ source, fileName, lang: 'ko', labels }, { coverSlide: false });
    expect(withAuto.preview.slides.map((s) => s.title)).toContain('1.2 적용 범위');
    const withoutAuto = planDeckDraft({ source, fileName, lang: 'ko', labels }, { coverSlide: false, includeAutoHeadings: false });
    expect(withoutAuto.preview.slides.map((s) => s.title)).not.toContain('1.2 적용 범위');
  });

  it('an empty document says so', async () => {
    const doc = await reload(createBlankDocument());
    const result = createDeckFromDocument(inputFor(doc, fileName));
    expect(result).toMatchObject({ ok: false, reason: 'empty' });
  });
});

describe('emoji and symbols (real engine)', () => {
  beforeAll(async () => {
    await loadRhwp();
  });

  it('keeps emoji in headings and body text of a Hangul file', () => {
    const doc = reloadHwpx(markdownDoc('# 🚀 출시 계획\n\n## 목표 😀\n\n새 기능을 공개합니다. 🎉'));
    const result = createDeckFromDocument(inputFor(doc, 'launch.hwpx'));
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.deck.slides.map((s) => s.title)).toContain('목표 😀');
    expect(result.deck.slides.some((s) => bodyOf(s).join('').includes('🎉'))).toBe(true);
    expect(result.name).toBe('🚀 출시 계획.pptx');
  });
});

/**
 * A real Hangul file with `sections` x (1 heading + 9 body paragraphs). The markdown importer is quadratic in the
 * paragraph count (3000 paragraphs take minutes), so the body of a small exported file is multiplied instead and
 * the engine parses it like any other file.
 */
async function largeHwpx(sections: number): Promise<Doc> {
  const entries = await readZipEntries(markdownDoc('# 대용량 보고서\n\n본문입니다.').exportHwpx());
  const xml = new TextDecoder().decode(entries.get('Contents/section0.xml'));
  const head = xml.slice(0, xml.indexOf('</hp:p>') + '</hp:p>'.length);
  const para = (id: number, style: number, charPr: number, text: string): string =>
    `<hp:p id="${id}" paraPrIDRef="${style}" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="${charPr}"><hp:t>${text}</hp:t></hp:run></hp:p>`;
  let body = '';
  let id = 1;
  for (let i = 0; i < sections; i += 1) {
    body += para(id++, 20, 7, `절 ${i + 1}`);
    for (let k = 0; k < 9; k += 1) body += para(id++, 21, 8, `절 ${i + 1}의 ${k + 1}번째 문단입니다. 두 번째 문장입니다.`);
  }
  const bytes = await writeZipEntries(
    [...entries].map(([name, data]) => ({ name, data: name === 'Contents/section0.xml' ? new TextEncoder().encode(`${head}${body}</hs:sec>`) : data })),
  );
  return new HwpDocument(bytes);
}

describe('large document (real engine)', () => {
  beforeAll(async () => {
    await loadRhwp();
  });

  it('reads and converts 3000 paragraphs inside a time budget and respects the paragraph cap', async () => {
    const doc = await largeHwpx(300);
    expect(doc.getParagraphCount(0)).toBeGreaterThanOrEqual(3000);
    const bridge = bridgeOf(doc, 'huge.hwpx');

    const started = performance.now();
    const source = collectDocOutlineSourceSync(bridge);
    const collected = performance.now() - started;
    expect(source.entries.filter((e) => e.kind === 'heading')).toHaveLength(301);
    expect(source.entries.filter((e) => e.kind === 'paragraph')).toHaveLength(2700);
    expect(source.capped.paragraphs).toBe(false);
    expect(collected).toBeLessThan(4000);

    const result = createDeckFromDocument({ source, fileName: 'huge.hwpx', lang: 'ko', labels });
    expect(result.ok && result.deck.slides.length).toBe(200);
    expect(result.preview.notices.map((n) => n.code)).toContain('truncated-slides');

    const capped = collectDocOutlineSourceSync(bridge, { maxParagraphs: 500, chunkSize: 100 });
    expect(capped.capped.paragraphs).toBe(true);
    expect(capped.paragraphsScanned).toBe(500);
    expect(capped.paragraphsTotal).toBe(doc.getParagraphCount(0));
    expect(planDeckDraft({ source: capped, fileName: 'huge.hwpx', lang: 'ko', labels }).preview.notices.map((n) => n.code)).toContain('capped-paragraphs');
  }, 30000);
});
