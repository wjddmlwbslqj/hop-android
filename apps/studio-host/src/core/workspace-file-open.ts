/**
 * Opening a spreadsheet / presentation file over a workspace (jr-01, jr-04).
 * Every entry point (file picker, drag & drop, launch file, open-bytes events) goes through
 * `openWorkspaceFile`, so a dirty workbook/deck is never replaced without asking, and a failed
 * open always yields a localized message (the raw exception is only logged).
 */
export type OpenFailureKind = 'corrupt' | 'empty' | 'wrongType' | 'generic';

export interface WorkspaceOpenTarget {
  isDirty(): boolean;
  openFileBytes(bytes: Uint8Array, fileName: string): Promise<void>;
}

export interface WorkspaceOpenDeps {
  /** the same discard dialog the workspace's own Open path uses; true = discard and continue */
  confirmDiscard: () => Promise<boolean>;
  /** user-facing failure notice (already localized) */
  notifyFailure: (message: string) => void;
  translate: (key: string, params: Record<string, string>) => string;
  logError?: (error: unknown) => void;
}

export type WorkspaceOpenResult = 'opened' | 'cancelled' | 'failed';

const CORRUPT = /zip|central directory|end of data|unexpected end|truncat|corrupt|inflate|crc/i;
const WRONG_TYPE = /missing\s+\S+\.xml|presentation\.xml|workbook\.xml|not an? (?:xlsx|pptx|ppt)\b|unsupported|signature/i;

export function classifyOpenFailure(error: unknown, byteLength?: number): OpenFailureKind {
  if (byteLength === 0) return 'empty';
  const text = error instanceof Error ? `${error.name} ${error.message}` : String(error);
  if (CORRUPT.test(text)) return 'corrupt';
  if (WRONG_TYPE.test(text)) return 'wrongType';
  return 'generic';
}

const FAILURE_KEYS: Record<OpenFailureKind, string> = {
  corrupt: 'hop.shellJourneys.openFailed.corrupt',
  empty: 'hop.shellJourneys.openFailed.empty',
  wrongType: 'hop.shellJourneys.openFailed.wrongType',
  generic: 'hop.shellJourneys.openFailed.generic',
};

export function openFailureMessageKey(kind: OpenFailureKind): string {
  return FAILURE_KEYS[kind];
}

export async function openWorkspaceFile(
  target: WorkspaceOpenTarget,
  bytes: Uint8Array,
  fileName: string,
  deps: WorkspaceOpenDeps,
): Promise<WorkspaceOpenResult> {
  if (target.isDirty() && !(await deps.confirmDiscard())) return 'cancelled';
  try {
    await target.openFileBytes(bytes, fileName);
    return 'opened';
  } catch (error) {
    (deps.logError ?? ((e) => console.error('[open] workspace file open failed:', e)))(error);
    const kind = classifyOpenFailure(error, bytes.byteLength);
    deps.notifyFailure(deps.translate(openFailureMessageKey(kind), { name: fileName }));
    return 'failed';
  }
}
