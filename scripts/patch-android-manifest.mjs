#!/usr/bin/env node
import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const repoRoot = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const manifestPath = join(
  repoRoot,
  'apps/desktop/src-tauri/gen/android/app/src/main/AndroidManifest.xml',
);

if (!existsSync(manifestPath)) {
  console.error(`[android] AndroidManifest.xml not found at ${manifestPath}`);
  process.exit(1);
}

let xml = readFileSync(manifestPath, 'utf8');

if (!xml.includes('application/x-hwp')) {
  const intentFilter = `
            <intent-filter>
                <action android:name="android.intent.action.VIEW" />
                <category android:name="android.intent.category.DEFAULT" />
                <category android:name="android.intent.category.BROWSABLE" />
                <data android:scheme="content" />
                <data android:scheme="file" />
                <data android:mimeType="application/x-hwp" />
                <data android:mimeType="application/haansofthwp" />
                <data android:mimeType="application/vnd.hancom.hwp" />
                <data android:mimeType="application/vnd.hancom.hwpx" />
                <data android:mimeType="application/octet-stream" />
            </intent-filter>
`;
  const closingActivity = '</activity>';
  const idx = xml.indexOf(closingActivity);
  if (idx !== -1) {
    xml = xml.slice(0, idx) + intentFilter + '        ' + xml.slice(idx);
    writeFileSync(manifestPath, xml, 'utf8');
    console.log('[android] Patched AndroidManifest.xml with HWP/HWPX intent filters.');
  }
} else {
  console.log('[android] AndroidManifest.xml already contains HWP/HWPX intent filters.');
}
