import { parseJson, runInEngineBatch, type PageEngine } from './page-engine';

/** Half-open paragraph range `[start, end)` inside one section. */
export interface ParagraphRange {
  start: number;
  end: number;
}

/** How a block copy was performed; the clipboard path is a fallback only. */
export type BlockCopyStrategy = 'template-repeat' | 'internal-clipboard';

export interface BlockCopyResult {
  inserted: ParagraphRange;
  strategy: BlockCopyStrategy;
}

/**
 * Detaches the section head: paragraph 0 keeps the section-definition controls
 * (secd/cold/head/foot…) as an empty carrier and its text moves to paragraph 1, which
 * receives an explicit page break. Block operations can then treat the first page like
 * any other page without ever copying or moving the section controls.
 */
export function detachSectionHead(engine: PageEngine, section: number): void {
  engine.insertPageBreak(section, 0, 0);
}

/**
 * Re-attaches the first content paragraph to the carrier paragraph 0. The merge keeps
 * the carrier's paragraph shape, so the merged paragraph gets the moved paragraph's
 * shape back.
 */
export function reattachSectionHead(engine: PageEngine, section: number): void {
  if (engine.getParagraphCount(section) < 2) return;
  const merged = parseJson<{ removedParaMeta?: { para_shape_id?: number } }>(
    engine.mergeParagraph(section, 1),
  );
  const shapeId = merged.removedParaMeta?.para_shape_id;
  if (typeof shapeId === 'number' && paraShapeIdOf(engine, section, 0) !== shapeId) {
    engine.setParaShapeId(section, 0, shapeId);
  }
}

function paraShapeIdOf(engine: PageEngine, section: number, para: number): number | null {
  const props = parseJson<{ paraShapeId?: number }>(engine.getParaPropertiesAt(section, para));
  return typeof props.paraShapeId === 'number' ? props.paraShapeId : null;
}

/** Inserts an empty paragraph at `at` that starts a new page; existing paragraphs are untouched. */
export function insertBlankPageParagraph(engine: PageEngine, section: number, at: number): void {
  engine.insertParagraph(section, at);
  // Splitting the fresh paragraph puts the page break on a new paragraph at `at + 1`;
  // the unbroken half at `at` is the leftover and is removed again.
  engine.insertPageBreak(section, at, 0);
  engine.deleteParagraph(section, at);
}

/** Deletes whole paragraphs `[start, end)`. `start` must be > 0 so the section keeps paragraph 0. */
export function deleteParagraphBlock(engine: PageEngine, section: number, range: ParagraphRange): void {
  if (range.start <= 0) throw new Error('paragraph 0 holds the section definition');
  runInEngineBatch(engine, () => {
    for (let para = range.end - 1; para >= range.start; para -= 1) {
      engine.deleteParagraph(section, para);
    }
  });
}

/**
 * Copies whole paragraphs `range` so the copy starts at `insertBefore`.
 *
 * The template repeat operation copies paragraphs without touching the user's
 * internal clipboard and keeps each paragraph's page break, shapes and objects. Its
 * strict validation rejects some real-world content (range tags, change tracking,
 * unknown control payloads), so those blocks fall back to copySelection/pasteInternal.
 * That path overwrites the internal clipboard; it is cleared afterwards so a later
 * paste never inserts the page unexpectedly.
 */
export function copyParagraphBlock(
  engine: PageEngine,
  section: number,
  range: ParagraphRange,
  insertBefore: number,
): BlockCopyResult {
  const repeat = repeatRequest(section, range, insertBefore);
  if (acceptsRepeat(engine, repeat)) {
    return { inserted: repeatParagraphBlock(engine, repeat), strategy: 'template-repeat' };
  }
  return { inserted: pasteParagraphBlock(engine, section, range, insertBefore), strategy: 'internal-clipboard' };
}

interface RepeatRequest {
  operation: {
    action: 'repeat_and_fill_paragraph_block';
    request: {
      block: { sectionIndex: number; sourceStart: number; sourceEnd: number; insertBefore: number; count: 1 };
      bindings: [];
      records: [Record<string, never>];
    };
  };
}

function repeatRequest(section: number, range: ParagraphRange, insertBefore: number): RepeatRequest {
  return {
    operation: {
      action: 'repeat_and_fill_paragraph_block',
      request: {
        block: { sectionIndex: section, sourceStart: range.start, sourceEnd: range.end, insertBefore, count: 1 },
        bindings: [],
        records: [{}],
      },
    },
  };
}

/** Validates the block without mutating the document (the engine's dry-run mode). */
function acceptsRepeat(engine: PageEngine, request: RepeatRequest): boolean {
  try {
    engine.applyTemplateOperation(JSON.stringify({ ...request, dryRun: true }));
    return true;
  } catch {
    return false;
  }
}

function repeatParagraphBlock(engine: PageEngine, request: RepeatRequest): ParagraphRange {
  const response = parseJson<{
    operationResult?: { result?: { inserted?: ParagraphRange } };
  }>(engine.applyTemplateOperation(JSON.stringify(request)));
  const inserted = response.operationResult?.result?.inserted;
  if (!inserted || typeof inserted.start !== 'number' || typeof inserted.end !== 'number') {
    throw new Error('template repeat returned no inserted range');
  }
  return { start: inserted.start, end: inserted.end };
}

function pasteParagraphBlock(
  engine: PageEngine,
  section: number,
  range: ParagraphRange,
  insertBefore: number,
): ParagraphRange {
  const firstShapeId = paraShapeIdOf(engine, section, range.start);
  const lastPara = range.end - 1;
  engine.copySelection(section, range.start, 0, lastPara, engine.getParagraphLength(section, lastPara));
  try {
    insertBlankPageParagraph(engine, section, insertBefore);
    const pasted = parseJson<{ ok?: boolean; paraIdx?: number }>(
      engine.pasteInternal(section, insertBefore, 0),
    );
    if (!pasted.ok || typeof pasted.paraIdx !== 'number') throw new Error('page paste failed');
    // The first pasted paragraph merges into the empty landing paragraph and takes its shape.
    if (firstShapeId !== null) engine.setParaShapeId(section, insertBefore, firstShapeId);
    return { start: insertBefore, end: pasted.paraIdx + 1 };
  } finally {
    engine.clearClipboard();
  }
}
