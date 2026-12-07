import { HwpDocument } from '@wasm/rhwp.js';
import { readZip, type ZipEntries } from '../zip';

let cachedTemplate: ZipEntries | null = null;

/**
 * The engine's own blank document exported as HWPX. Using it as the base
 * keeps header.xml defaults, version/settings entries and namespace sets
 * identical to what the engine writes and reads back. The WASM module must
 * already be initialized (the studio does this at startup).
 */
export function blankHwpxTemplate(): ZipEntries {
  if (cachedTemplate) return cachedTemplate;
  const document = HwpDocument.createEmpty();
  try {
    document.createBlankDocument();
    cachedTemplate = readZip(document.exportHwpx());
  } finally {
    document.free();
  }
  return cachedTemplate;
}
