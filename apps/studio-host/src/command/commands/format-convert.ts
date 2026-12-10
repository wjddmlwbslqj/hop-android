import type { CommandDef, CommandServices } from '@/upstream/commands';
import { exportWasmToDocx, type DocxExportWasm } from '../../core/docx';
import { docxToDoc } from '../../core/doc';
import {
  counterpartFormat,
  formatOfFileName,
  renameToFormat,
  type ConversionResult,
  type ConvertibleFormat,
} from '../../core/format-conversion';
import { openOrShareFileOnAndroid } from '../../core/android-bridge';
import { detectDesktopPlatform } from '../../core/platform';
import { showConversionNotices } from '../../ui/conversion-notices';
import { fileCommands } from './file';
import { t } from '../../hop-i18n';

export const CONVERT_FORMAT_COMMAND_ID = 'file:convert-format';

const DOCUMENT_FORMATS: ReadonlySet<ConvertibleFormat> = new Set(['hwp', 'hwpx', 'doc', 'docx']);
const SAVE_AS_COMMAND: Partial<Record<ConvertibleFormat, string>> = {
  hwp: 'file:save-as-hwp',
  hwpx: 'file:save-as-hwpx',
};
const MIME: Partial<Record<ConvertibleFormat, string>> = {
  doc: 'application/msword',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
};

/** The document format the convert command would produce for this file, or null if it cannot convert it. */
export function convertTargetFor(fileName: string): ConvertibleFormat | null {
  const source = formatOfFileName(fileName);
  return source && DOCUMENT_FORMATS.has(source) ? counterpartFormat(source) : null;
}

/** Menu label naming the counterpart format of the current file. */
export function convertFormatLabel(fileName: string): string {
  const target = convertTargetFor(fileName);
  return target
    ? t('hop.formatConvert.commandTo', { format: target.toUpperCase() })
    : t('hop.formatConvert.command');
}

/** Rewrites every menu/ribbon label of the convert command for the current file. */
export function syncConvertFormatLabels(root: ParentNode, fileName: string): void {
  const label = convertFormatLabel(fileName);
  for (const item of root.querySelectorAll<HTMLElement>(`[data-cmd="${CONVERT_FORMAT_COMMAND_ID}"]`)) {
    const text = item.querySelector<HTMLElement>('.md-label') ?? item;
    text.textContent = label;
  }
}

function currentFileName(services: CommandServices): string {
  return (services.wasm as { fileName?: string } | null)?.fileName?.trim() || '';
}

async function convertWordDocument(services: CommandServices, fileName: string, target: 'doc' | 'docx'): Promise<ConversionResult> {
  const docxBytes = await exportWasmToDocx(services.wasm as unknown as DocxExportWasm);
  if (target === 'doc') return docxToDoc(docxBytes, renameToFormat(fileName, 'docx'));
  return { bytes: docxBytes, fileName: renameToFormat(fileName, 'docx'), notices: [] };
}

function deliver(result: ConversionResult, mime: string): void {
  if (detectDesktopPlatform() === 'android' && openOrShareFileOnAndroid(result.bytes, result.fileName, mime, 'share')) return;
  const copy = new Uint8Array(result.bytes.byteLength);
  copy.set(result.bytes);
  const url = URL.createObjectURL(new Blob([copy], { type: mime }));
  const link = document.createElement('a');
  link.href = url;
  link.download = result.fileName;
  link.click();
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
}

async function runConversion(services: CommandServices, fileName: string, target: ConvertibleFormat): Promise<void> {
  const saveAsId = SAVE_AS_COMMAND[target];
  if (saveAsId) {
    const saveAs = fileCommands.find((command) => command.id === saveAsId);
    if (!saveAs) throw new Error(`Missing save command: ${saveAsId}`);
    await saveAs.execute(services);
    return;
  }
  const result = await convertWordDocument(services, fileName, target as 'doc' | 'docx');
  deliver(result, MIME[target] ?? 'application/octet-stream');
  services.eventBus.emit('desktop-status', t('hop.formatConvert.saved', { format: target.toUpperCase() }));
  showConversionNotices(result.notices);
}

export const convertFormatCommand: CommandDef = {
  id: CONVERT_FORMAT_COMMAND_ID,
  label: t('hop.formatConvert.command'),
  canExecute: (ctx) => ctx.hasDocument,
  async execute(services) {
    const fileName = currentFileName(services);
    const target = convertTargetFor(fileName);
    if (!target) {
      alert(t('hop.formatConvert.unsupported'));
      return;
    }
    try {
      await runConversion(services, fileName, target);
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      const action = convertFormatLabel(fileName);
      services.eventBus.emit('desktop-status', t('hop.status.actionFailed', { action, message }));
      alert(t('hop.status.actionFailedAlert', { action, message }));
    }
  },
};
