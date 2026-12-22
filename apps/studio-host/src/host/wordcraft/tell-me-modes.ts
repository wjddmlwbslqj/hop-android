/**
 * Tell Me (Ctrl+K) for the sheet and slide workspaces: pure model, no DOM and no host imports.
 *
 * The document palette lists the whole command registry. A workspace palette lists
 *  - the actions of its own provider (built from `SHEET_COMMAND_IDS` / `SLIDE_COMMAND_IDS`), and
 *  - the few registry commands that are valid in every workspace (`MODE_AGNOSTIC_COMMAND_IDS`).
 * Every other registry command is document-only and never shown there, even when a document is open behind the
 * workspace (the registry context only knows "a document exists", not which workspace is on screen).
 *
 * Executing a provider action goes through the existing event bus events (`hop-sheet-command`, `hop-slide-command`),
 * which `main.ts` forwards to the hosts; this module never imports a host.
 */
import type { AppMode } from '../bridges/app-mode';
import { keywordsForCommand, type TellMeEntry } from './tell-me-model';

export type WorkspaceMode = Exclude<AppMode, 'document'>;

export function isWorkspaceMode(mode: AppMode): mode is WorkspaceMode {
  return mode !== 'document';
}

/** Readable category shown instead of a raw command id (`hop.tellMeModes.cat.*`). */
export const ACTION_CATEGORY_KEYS = {
  edit: 'hop.tellMeModes.cat.edit',
  data: 'hop.tellMeModes.cat.data',
  chart: 'hop.tellMeModes.cat.chart',
  view: 'hop.tellMeModes.cat.view',
  send: 'hop.tellMeModes.cat.send',
  file: 'hop.tellMeModes.cat.file',
  print: 'hop.tellMeModes.cat.print',
  slide: 'hop.tellMeModes.cat.slide',
  object: 'hop.tellMeModes.cat.object',
  insert: 'hop.tellMeModes.cat.insert',
  text: 'hop.tellMeModes.cat.text',
  show: 'hop.tellMeModes.cat.show',
  tools: 'hop.tellMeModes.cat.tools',
  workspace: 'hop.tellMeModes.cat.workspace',
  theme: 'hop.tellMeModes.cat.theme',
} as const;
export type ActionCategory = keyof typeof ACTION_CATEGORY_KEYS;

/**
 * Preconditions an action can declare. The provider's probe answers them from the live host when the palette opens;
 * an unmet need shows the action disabled with the reason instead of hiding it or failing silently.
 */
export const ACTION_NEED_REASON_KEYS = {
  object: 'hop.tellMeModes.needObject',
  'text-object': 'hop.tellMeModes.needTextObject',
  data: 'hop.tellMeModes.needData',
  chart: 'hop.tellMeModes.needChart',
  'chart-data': 'hop.tellMeModes.needChartData',
  'next-slide': 'hop.tellMeModes.needNextSlide',
  'prev-slide': 'hop.tellMeModes.needPrevSlide',
  'many-slides': 'hop.tellMeModes.needManySlides',
  reading: 'hop.tellMeModes.needReading',
} as const;
export type ActionNeed = keyof typeof ACTION_NEED_REASON_KEYS;

export interface ModeActionDef {
  /** `sheet:*` / `slide:*`: the id the host event carries */
  id: string;
  labelKey: string;
  /** Korean + English words the ranking also matches ("정렬 sort") */
  keywords: string;
  category: ActionCategory;
  shortcut?: string;
  needs?: ActionNeed;
  /** Names people type that are not in the label ("present" for the slide show): they rank like a label start. */
  aliases?: readonly string[];
}

export type ActionProbe = (need: ActionNeed) => boolean;

export interface ModeActionProvider {
  readonly mode: WorkspaceMode;
  /** Static action table; cheap, no host state. */
  listActions(): readonly ModeActionDef[];
  /** Snapshot of the host state, taken once per palette opening and memoized per need. */
  createProbe(): ActionProbe;
  /** Dispatches through the event bus; false when no host is mounted. */
  run(id: string): boolean;
}

/** One row of the palette, whichever source it comes from. */
export interface PaletteEntry extends TellMeEntry {
  enabled: boolean;
  /** why a disabled row cannot run (already translated) */
  reason?: string;
  /** right-hand text: the shortcut, else a readable category (the document list keeps the raw id) */
  meta: string;
  source: 'registry' | 'provider';
}

export type Translate = (key: string) => string;

// ---------------------------------------------------------------------------------------------------------------
// Registry commands in a workspace

/**
 * Registry commands whose implementation does not depend on the document and that make sense in the sheet and slide
 * workspaces. Everything else (`format:*`, `table:*`, `edit:*`, `insert:*`, `page:*`, `view:slideshow` ...) is document
 * only. `registry mirror` test: every id here must exist in the production registry.
 */
export const MODE_AGNOSTIC_COMMAND_IDS: ReadonlySet<string> = new Set([
  'view:spreadsheet',
  'view:presentation',
  'file:new-doc',
  'file:new-docx',
  'file:new-spreadsheet',
  'file:new-presentation',
  'file:open',
  'file:open-recent',
  'file:open-drive',
  'file:save-to-drive',
  'file:new-window',
  'file:about',
  'view:theme-system',
  'view:theme-light',
  'view:theme-dark',
]);

/**
 * Registry commands that become valid in a workspace once their implementation acts on THAT workspace instead of the
 * hidden document (word count / read aloud / dark and focus modes wiring). Empty on purpose until that wiring lands:
 * listing them earlier would run them on the document behind the workspace. Add the ids here when it does.
 */
export const MODE_AWARE_COMMAND_IDS: Readonly<Record<WorkspaceMode, ReadonlySet<string>>> = {
  spreadsheet: new Set<string>(),
  presentation: new Set<string>(),
};

/** "New" of the workspace you are in would silently replace the open workbook / deck. */
const MODE_EXCLUDED_COMMAND_IDS: Readonly<Record<WorkspaceMode, ReadonlySet<string>>> = {
  spreadsheet: new Set(['file:new-spreadsheet']),
  presentation: new Set(['file:new-presentation']),
};

interface RegistryOverride {
  labelKey: string;
  keywords: string;
  category: ActionCategory;
}

const THEME_OVERRIDES: Record<string, RegistryOverride> = {
  'view:theme-system': { labelKey: 'hop.tellMeModes.themeSystem', category: 'theme', keywords: 'theme system auto follow os 테마 시스템 자동 운영체제' },
  'view:theme-light': { labelKey: 'hop.tellMeModes.themeLight', category: 'theme', keywords: 'theme light day bright white 테마 밝게 밝은 라이트 낮' },
  'view:theme-dark': { labelKey: 'hop.tellMeModes.themeDark', category: 'theme', keywords: 'theme dark night black 테마 어둡게 어두운 다크 야간 밤' },
};

const BACK_TO_DOCUMENTS: RegistryOverride = {
  labelKey: 'hop.tellMeModes.backToDocuments',
  category: 'workspace',
  keywords: 'documents back return exit home hangul word docx hwp 문서 돌아가기 한글 워드 나가기',
};

/** The workspace switchers read differently from inside a workspace: the current one is the way back to the documents. */
const MODE_REGISTRY_OVERRIDES: Readonly<Record<WorkspaceMode, Readonly<Record<string, RegistryOverride>>>> = {
  spreadsheet: {
    ...THEME_OVERRIDES,
    'view:spreadsheet': BACK_TO_DOCUMENTS,
    'view:presentation': {
      labelKey: 'hop.tellMeModes.switchSlides',
      category: 'workspace',
      keywords: 'slides presentation powerpoint ppt pptx deck 슬라이드 프레젠테이션 파워포인트 발표',
    },
  },
  presentation: {
    ...THEME_OVERRIDES,
    'view:presentation': BACK_TO_DOCUMENTS,
    'view:spreadsheet': {
      labelKey: 'hop.tellMeModes.switchSheet',
      category: 'workspace',
      keywords: 'sheets spreadsheet excel xlsx csv 시트 스프레드시트 엑셀 표 계산',
    },
  },
};

const REGISTRY_CATEGORY_BY_PREFIX: Readonly<Record<string, ActionCategory>> = { file: 'file', view: 'view', tools: 'tools' };

export function isOfferedInMode(mode: AppMode, commandId: string): boolean {
  if (!isWorkspaceMode(mode)) return true;
  if (MODE_EXCLUDED_COMMAND_IDS[mode].has(commandId)) return false;
  return MODE_AGNOSTIC_COMMAND_IDS.has(commandId) || MODE_AWARE_COMMAND_IDS[mode].has(commandId);
}

export interface RegistryEntryInput {
  id: string;
  label: string;
  shortcut?: string;
  enabled: boolean;
}

/** One registry command as a palette row for `mode`; null when the mode does not offer it. Document rows are unchanged. */
export function adaptRegistryEntry(mode: AppMode, raw: RegistryEntryInput, translate: Translate): PaletteEntry | null {
  const { id, shortcut, enabled } = raw;
  if (!isWorkspaceMode(mode)) {
    return {
      id,
      label: raw.label,
      category: id.split(':')[0] ?? 'general',
      keywords: keywordsForCommand(id, raw.label, shortcut),
      shortcut,
      enabled,
      meta: shortcut ? shortcut : id,
      source: 'registry',
    };
  }
  if (!isOfferedInMode(mode, id)) return null;
  const override = MODE_REGISTRY_OVERRIDES[mode][id];
  const label = override ? translate(override.labelKey) : raw.label;
  const category: ActionCategory = override?.category ?? REGISTRY_CATEGORY_BY_PREFIX[id.split(':')[0] ?? ''] ?? 'tools';
  const keywords = override
    ? [id.replace(/[:_-]/g, ' '), label, shortcut ?? '', override.keywords].filter(Boolean).join(' ')
    : keywordsForCommand(id, label, shortcut);
  return { id, label, category, keywords, shortcut, enabled, meta: shortcut ? shortcut : translate(ACTION_CATEGORY_KEYS[category]), source: 'registry' };
}

/** One provider action as a palette row; an unmet `needs` makes it disabled with a translated reason. */
export function providerEntry(def: ModeActionDef, probe: ActionProbe, translate: Translate): PaletteEntry {
  const label = translate(def.labelKey);
  const met = !def.needs || probe(def.needs);
  const shortcut = def.shortcut;
  return {
    id: def.id,
    label,
    category: def.category,
    keywords: [def.id.replace(/[:_-]/g, ' '), translate(ACTION_CATEGORY_KEYS[def.category]), label, shortcut ?? '', def.keywords]
      .filter(Boolean)
      .join(' '),
    shortcut,
    aliases: def.aliases,
    enabled: met,
    reason: met || !def.needs ? undefined : translate(ACTION_NEED_REASON_KEYS[def.needs]),
    meta: shortcut ? shortcut : translate(ACTION_CATEGORY_KEYS[def.category]),
    source: 'provider',
  };
}

/**
 * The rows `mode` may show. Document: the registry rows as given. Workspace: provider rows plus the registry rows the
 * mode offers; a provider row wins over a registry row with the same id (`sheet:find` exists in both).
 */
export function entriesForMode(
  mode: AppMode,
  registryEntries: readonly PaletteEntry[],
  providerEntries: readonly PaletteEntry[],
): PaletteEntry[] {
  if (!isWorkspaceMode(mode)) return [...registryEntries];
  const owned = new Set(providerEntries.map((entry) => entry.id));
  const registry = registryEntries.filter((entry) => isOfferedInMode(mode, entry.id) && !owned.has(entry.id));
  return [...byCategoryPriority(providerEntries), ...registry];
}

/**
 * Which kind of action wins a tie in the ranking ("chart" lists the chart you insert before the ones you send away).
 * Inside a category the order of the host's id list stands.
 */
export const CATEGORY_PRIORITY: readonly ActionCategory[] = [
  'edit', 'data', 'chart', 'insert', 'slide', 'object', 'text', 'show', 'view', 'file', 'print', 'send', 'tools', 'theme', 'workspace',
];

function byCategoryPriority(entries: readonly PaletteEntry[]): PaletteEntry[] {
  const weight = (entry: PaletteEntry): number => {
    const index = CATEGORY_PRIORITY.indexOf(entry.category as ActionCategory);
    return index < 0 ? CATEGORY_PRIORITY.length : index;
  };
  // stable sort: ties keep the order of the id list
  return [...entries].sort((a, b) => weight(a) - weight(b));
}

// Suggestions, i18n key sets and focus targets per mode live in `tell-me-mode-texts.ts` (re-exported for one import path).
export {
  TELL_ME_SUGGESTED_IDS_BY_MODE,
  WORKSPACE_FOCUS_SELECTORS,
  paletteTextKeys,
  type PaletteTextKeys,
} from './tell-me-mode-texts';
