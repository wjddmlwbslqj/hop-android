import type { CommandDef } from '@/upstream/commands';
import { slideCommandDef } from './slide-tool-commands';

/**
 * Registry commands of the slide statistics, read aloud and export features. Same transport as the other `slide:*`
 * commands (event bus -> `runSlideCommand`), so the command layer never imports the slide host; each id resolves to a
 * host command in `slide-command-ids.ts`. Only offered while the slide workspace is the active app.
 */
export const slideStatsCommand = slideCommandDef('slide:stats');
export const slideReadAloudCommand = slideCommandDef('slide:read-aloud');
export const slideStopReadAloudCommand = slideCommandDef('slide:stop-read-aloud');
export const slideExportMarkdownCommand = slideCommandDef('slide:export-markdown');
export const slideExportHandoutCommand = slideCommandDef('slide:export-handout');
export const slideExportPngZipCommand = slideCommandDef('slide:export-png-zip');

/** Contributed to the existing `view` command group (a ninth group would break the group-count guard). */
export const slideInsightCommands: readonly CommandDef[] = [
  slideStatsCommand,
  slideReadAloudCommand,
  slideStopReadAloudCommand,
  slideExportMarkdownCommand,
  slideExportHandoutCommand,
  slideExportPngZipCommand,
];
