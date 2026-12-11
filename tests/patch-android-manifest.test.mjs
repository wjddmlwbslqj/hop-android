import assert from 'node:assert/strict';
import { mkdtemp, mkdir, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { patchAndroidProject } from '../scripts/patch-android-manifest.mjs';

test('patchAndroidProject injects VIEW/SEND filters, FileProvider paths, and MainActivity bridge idempotently', async () => {
  const root = await mkdtemp(join(tmpdir(), 'hop-android-patch-'));
  try {
    const mainDir = join(root, 'app/src/main');
    const javaPkgDir = join(mainDir, 'java/net/golbin/hop');
    const xmlDir = join(mainDir, 'res/xml');
    await mkdir(javaPkgDir, { recursive: true });
    await mkdir(xmlDir, { recursive: true });

    await writeFile(
      join(mainDir, 'AndroidManifest.xml'),
      `<manifest xmlns:android="http://schemas.android.com/apk/res/android">
    <application>
        <activity android:name=".MainActivity" android:exported="true">
            <intent-filter>
                <action android:name="android.intent.action.MAIN" />
                <category android:name="android.intent.category.LAUNCHER" />
            </intent-filter>
        </activity>
    </application>
</manifest>
`,
    );

    await writeFile(
      join(xmlDir, 'file_paths.xml'),
      `<?xml version="1.0" encoding="utf-8"?>
<paths xmlns:android="http://schemas.android.com/apk/res/android">
  <external-path name="my_images" path="." />
</paths>
`,
    );

    await writeFile(
      join(javaPkgDir, 'MainActivity.kt'),
      `package net.golbin.hop

import android.os.Bundle
import androidx.activity.enableEdgeToEdge

class MainActivity : TauriActivity() {
  override fun onCreate(savedInstanceState: Bundle?) {
    enableEdgeToEdge()
    super.onCreate(savedInstanceState)
  }
}
`,
    );

    const first = patchAndroidProject(mainDir);
    assert.deepEqual(first, {
      manifestChanged: true,
      filePathsChanged: true,
      activityChanged: true,
    });

    const manifest = await readFile(join(mainDir, 'AndroidManifest.xml'), 'utf8');
    assert.match(manifest, /android\.intent\.action\.VIEW/);
    assert.match(manifest, /android\.intent\.action\.SEND/);
    assert.match(manifest, /application\/x-hwp/);
    assert.match(manifest, /application\/vnd\.hancom\.hwpx/);
    assert.match(manifest, /application\/msword/);
    assert.match(manifest, /application\/vnd\.ms-excel/);
    assert.match(
      manifest,
      /application\/vnd\.openxmlformats-officedocument\.wordprocessingml\.document/,
    );

    const filePaths = await readFile(join(xmlDir, 'file_paths.xml'), 'utf8');
    assert.match(filePaths, /name="hop_files"/);
    assert.match(filePaths, /name="hop_cache"/);

    const activity = await readFile(join(javaPkgDir, 'MainActivity.kt'), 'utf8');
    assert.match(activity, /^package net\.golbin\.hop/m);
    assert.match(activity, /__HOP_ANDROID__/);
    assert.match(activity, /onNewIntent/);
    assert.match(activity, /ACTION_OPEN_DOCUMENT/);
    assert.match(activity, /openDocumentPicker/);
    assert.match(activity, /cacheRecentDocumentAsync/);
    assert.match(activity, /cacheContentUriSync/);
    assert.match(activity, /openExternalUrl/);
    assert.match(activity, /shareBase64File/);
    assert.match(activity, /private val sharedFilesKept = 7/);
    assert.match(activity, /pruneSharedFiles\(shareDir\)\n\s*val targetFile = File\(shareDir, safeName\)/);
    assert.match(activity, /sortedByDescending \{ it\.lastModified\(\) \}\s*\?\.drop\(sharedFilesKept\)/);
    assert.match(activity, /printWebView/);
    assert.match(activity, /writeClipboard/);
    assert.match(activity, /readClipboardJson/);
    assert.match(activity, /endsWith\("\.docx"\)/);
    assert.match(activity, /\$\{hex\}\.\$\{ext\}/);
    assert.match(activity, /fun showTextActions\(rectJson: String\?, hasSelection: Boolean\): Boolean/);
    assert.match(activity, /fun hideTextActions\(\): Boolean/);
    assert.match(activity, /import android\.view\.ActionMode/);
    assert.match(activity, /import android\.graphics\.Rect/);
    assert.match(activity, /object : ActionMode\.Callback2\(\)/);
    assert.match(activity, /startActionMode\(callback, ActionMode\.TYPE_FLOATING\)/);
    assert.match(activity, /override fun onGetContentRect\(mode: ActionMode, view: View, outRect: Rect\)/);
    assert.match(activity, /android\.R\.string\.paste/);
    assert.match(activity, /android\.R\.string\.selectAll/);
    assert.match(activity, /hop-android-text-action/);
    assert.match(activity, /detail: \$detailJson/);

    const second = patchAndroidProject(mainDir);
    assert.deepEqual(second, {
      manifestChanged: false,
      filePathsChanged: false,
      activityChanged: false,
    });
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test('patchAndroidProject re-patches a MainActivity generated before the text action bar', async () => {
  const root = await mkdtemp(join(tmpdir(), 'hop-android-repatch-'));
  try {
    const mainDir = join(root, 'app/src/main');
    const javaPkgDir = join(mainDir, 'java/net/golbin/hop');
    await mkdir(javaPkgDir, { recursive: true });
    await mkdir(join(mainDir, 'res/xml'), { recursive: true });
    await writeFile(
      join(mainDir, 'AndroidManifest.xml'),
      `<manifest><application><activity android:name=".MainActivity">
<intent-filter><action android:name="android.intent.action.VIEW" /><data android:mimeType="application/x-hwp" /><data android:mimeType="application/vnd.openxmlformats-officedocument.wordprocessingml.document" /><data android:mimeType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" /><data android:mimeType="application/vnd.openxmlformats-officedocument.presentationml.presentation" /><data android:mimeType="application/msword" /><data android:mimeType="application/vnd.ms-excel" /><data android:mimeType="text/csv" /><data android:mimeType="text/tab-separated-values" /></intent-filter>
<intent-filter><action android:name="android.intent.action.SEND" /></intent-filter>
</activity></application></manifest>
`,
    );
    await writeFile(
      join(mainDir, 'res/xml/file_paths.xml'),
      '<paths><files-path name="hop_files" path="." /><cache-path name="hop_cache" path="." /></paths>\n',
    );
    await writeFile(
      join(javaPkgDir, 'MainActivity.kt'),
      `package net.golbin.hop

class MainActivity : TauriActivity() {
  // __HOP_ANDROID__ bridge with openDocumentPicker and writeClipboard, no text actions yet.
}
`,
    );

    const result = patchAndroidProject(mainDir);
    assert.deepEqual(result, { manifestChanged: false, filePathsChanged: false, activityChanged: true });
    const activity = await readFile(join(javaPkgDir, 'MainActivity.kt'), 'utf8');
    assert.match(activity, /fun showTextActions/);
    assert.match(activity, /fun openDocumentPicker/);
    assert.match(activity, /endsWith\("\.docx"\)/);
    assert.equal(patchAndroidProject(mainDir).activityChanged, false);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test('patchAndroidProject upgrades a pre-DOCX manifest with DOCX VIEW filter idempotently', async () => {
  const root = await mkdtemp(join(tmpdir(), 'hop-android-docx-upgrade-'));
  try {
    const mainDir = join(root, 'app/src/main');
    const javaPkgDir = join(mainDir, 'java/net/golbin/hop');
    await mkdir(javaPkgDir, { recursive: true });
    await mkdir(join(mainDir, 'res/xml'), { recursive: true });
    await writeFile(
      join(mainDir, 'AndroidManifest.xml'),
      `<manifest><application><activity android:name=".MainActivity">
<intent-filter><action android:name="android.intent.action.VIEW" /><data android:mimeType="application/x-hwp" /></intent-filter>
<intent-filter><action android:name="android.intent.action.SEND" /></intent-filter>
</activity></application></manifest>
`,
    );
    await writeFile(
      join(mainDir, 'res/xml/file_paths.xml'),
      '<paths><files-path name="hop_files" path="." /><cache-path name="hop_cache" path="." /></paths>\n',
    );
    await writeFile(
      join(javaPkgDir, 'MainActivity.kt'),
      `package net.golbin.hop

class MainActivity : TauriActivity() {
  // __HOP_ANDROID__ openDocumentPicker writeClipboard showTextActions speakText endsWith(".docx") endsWith(".doc") endsWith(".pptx") endsWith(".xls") ISO_A4 NO_MARGINS
}
`,
    );

    const first = patchAndroidProject(mainDir);
    assert.deepEqual(first, { manifestChanged: true, filePathsChanged: false, activityChanged: false });
    const manifest = await readFile(join(mainDir, 'AndroidManifest.xml'), 'utf8');
    assert.match(
      manifest,
      /application\/vnd\.openxmlformats-officedocument\.wordprocessingml\.document/,
    );
    const second = patchAndroidProject(mainDir);
    assert.deepEqual(second, { manifestChanged: false, filePathsChanged: false, activityChanged: false });
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test('patchAndroidProject upgrades pre-TTS MainActivity with TextToSpeech bridge idempotently', async () => {
  const root = await mkdtemp(join(tmpdir(), 'hop-android-tts-upgrade-'));
  try {
    const mainDir = join(root, 'app/src/main');
    const javaPkgDir = join(mainDir, 'java/net/golbin/hop');
    await mkdir(javaPkgDir, { recursive: true });
    await mkdir(join(mainDir, 'res/xml'), { recursive: true });
    await writeFile(
      join(mainDir, 'AndroidManifest.xml'),
      `<manifest><application><activity android:name=".MainActivity">
<intent-filter><action android:name="android.intent.action.VIEW" /><data android:mimeType="application/vnd.openxmlformats-officedocument.wordprocessingml.document" /></intent-filter>
<intent-filter><action android:name="android.intent.action.SEND" /></intent-filter>
</activity></application></manifest>
`,
    );
    await writeFile(
      join(mainDir, 'res/xml/file_paths.xml'),
      '<paths><files-path name="hop_files" path="." /><cache-path name="hop_cache" path="." /></paths>\n',
    );
    await writeFile(
      join(javaPkgDir, 'MainActivity.kt'),
      `package net.golbin.hop

class MainActivity : TauriActivity() {
  // __HOP_ANDROID__ openDocumentPicker writeClipboard showTextActions endsWith(".docx")
}
`,
    );

    const first = patchAndroidProject(mainDir);
    assert.equal(first.activityChanged, true);
    const activity = await readFile(join(javaPkgDir, 'MainActivity.kt'), 'utf8');
    assert.match(activity, /fun speakText/);
    assert.match(activity, /fun stopSpeaking/);
    assert.match(activity, /TextToSpeech/);
    assert.equal(patchAndroidProject(mainDir).activityChanged, false);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test('patchAndroidProject upgrades pre-XLSX manifest with XLSX/CSV/TSV VIEW filters idempotently', async () => {
  const root = await mkdtemp(join(tmpdir(), 'hop-android-xlsx-upgrade-'));
  try {
    const mainDir = join(root, 'app/src/main');
    const javaPkgDir = join(mainDir, 'java/net/golbin/hop');
    await mkdir(javaPkgDir, { recursive: true });
    await mkdir(join(mainDir, 'res/xml'), { recursive: true });
    await writeFile(
      join(mainDir, 'AndroidManifest.xml'),
      `<manifest><application><activity android:name=".MainActivity">
<intent-filter><action android:name="android.intent.action.VIEW" /><data android:mimeType="application/x-hwp" /><data android:mimeType="application/vnd.openxmlformats-officedocument.wordprocessingml.document" /></intent-filter>
<intent-filter><action android:name="android.intent.action.SEND" /></intent-filter>
</activity></application></manifest>
`,
    );
    await writeFile(
      join(mainDir, 'res/xml/file_paths.xml'),
      '<paths><files-path name="hop_files" path="." /><cache-path name="hop_cache" path="." /></paths>\n',
    );
    await writeFile(
      join(javaPkgDir, 'MainActivity.kt'),
      `package net.golbin.hop

class MainActivity : TauriActivity() {
  // __HOP_ANDROID__ openDocumentPicker writeClipboard showTextActions speakText endsWith(".docx") endsWith(".doc") endsWith(".pptx") endsWith(".xls") ISO_A4 NO_MARGINS
}
`,
    );

    const first = patchAndroidProject(mainDir);
    assert.equal(first.manifestChanged, true);
    const manifest = await readFile(join(mainDir, 'AndroidManifest.xml'), 'utf8');
    assert.match(manifest, /application\/vnd\.openxmlformats-officedocument\.spreadsheetml\.sheet/);
    assert.match(manifest, /text\/csv/);
    assert.match(manifest, /text\/tab-separated-values/);
    const second = patchAndroidProject(mainDir);
    assert.deepEqual(second, { manifestChanged: false, filePathsChanged: false, activityChanged: false });
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test('patchAndroidProject upgrades pre-PPTX manifest and MainActivity with PPTX/PPT VIEW filters idempotently', async () => {
  const root = await mkdtemp(join(tmpdir(), 'hop-android-pptx-upgrade-'));
  try {
    const mainDir = join(root, 'app/src/main');
    const javaPkgDir = join(mainDir, 'java/net/golbin/hop');
    await mkdir(javaPkgDir, { recursive: true });
    await mkdir(join(mainDir, 'res/xml'), { recursive: true });
    await writeFile(
      join(mainDir, 'AndroidManifest.xml'),
      `<manifest><application><activity android:name=".MainActivity">
<intent-filter><action android:name="android.intent.action.VIEW" /><data android:mimeType="application/x-hwp" /><data android:mimeType="application/vnd.openxmlformats-officedocument.wordprocessingml.document" /><data android:mimeType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" /></intent-filter>
<intent-filter><action android:name="android.intent.action.SEND" /></intent-filter>
</activity></application></manifest>
`,
    );
    await writeFile(
      join(mainDir, 'res/xml/file_paths.xml'),
      '<paths><files-path name="hop_files" path="." /><cache-path name="hop_cache" path="." /></paths>\n',
    );
    await writeFile(
      join(javaPkgDir, 'MainActivity.kt'),
      `package net.golbin.hop

class MainActivity : TauriActivity() {
  // __HOP_ANDROID__ openDocumentPicker writeClipboard showTextActions speakText endsWith(".docx")
}
`,
    );

    const first = patchAndroidProject(mainDir);
    assert.deepEqual(first, { manifestChanged: true, filePathsChanged: false, activityChanged: true });
    const manifest = await readFile(join(mainDir, 'AndroidManifest.xml'), 'utf8');
    assert.match(
      manifest,
      /application\/vnd\.openxmlformats-officedocument\.presentationml\.presentation/,
    );
    assert.match(manifest, /application\/vnd\.ms-powerpoint/);
    const activity = await readFile(join(javaPkgDir, 'MainActivity.kt'), 'utf8');
    assert.match(activity, /endsWith\("\.pptx"\)/);
    assert.match(activity, /endsWith\("\.ppt"\)/);
    assert.match(activity, /endsWith\("\.xlsx"\)/);
    const second = patchAndroidProject(mainDir);
    assert.deepEqual(second, { manifestChanged: false, filePathsChanged: false, activityChanged: false });
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test('patchAndroidProject upgrades a pre-DOC/XLS manifest and MainActivity idempotently', async () => {
  const root = await mkdtemp(join(tmpdir(), 'hop-android-legacy-office-upgrade-'));
  try {
    const mainDir = join(root, 'app/src/main');
    const javaPkgDir = join(mainDir, 'java/net/golbin/hop');
    await mkdir(javaPkgDir, { recursive: true });
    await mkdir(join(mainDir, 'res/xml'), { recursive: true });
    await writeFile(
      join(mainDir, 'AndroidManifest.xml'),
      `<manifest><application><activity android:name=".MainActivity">
<intent-filter><action android:name="android.intent.action.VIEW" /><data android:mimeType="application/x-hwp" /><data android:mimeType="application/vnd.openxmlformats-officedocument.wordprocessingml.document" /><data android:mimeType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" /><data android:mimeType="application/vnd.openxmlformats-officedocument.presentationml.presentation" /></intent-filter>
<intent-filter><action android:name="android.intent.action.SEND" /></intent-filter>
</activity></application></manifest>
`,
    );
    await writeFile(
      join(mainDir, 'res/xml/file_paths.xml'),
      '<paths><files-path name="hop_files" path="." /><cache-path name="hop_cache" path="." /></paths>\n',
    );
    await writeFile(
      join(javaPkgDir, 'MainActivity.kt'),
      `package net.golbin.hop

class MainActivity : TauriActivity() {
  // __HOP_ANDROID__ openDocumentPicker writeClipboard showTextActions speakText endsWith(".docx") endsWith(".pptx") endsWith(".xlsx")
}
`,
    );

    const first = patchAndroidProject(mainDir);
    assert.deepEqual(first, { manifestChanged: true, filePathsChanged: false, activityChanged: true });
    const manifest = await readFile(join(mainDir, 'AndroidManifest.xml'), 'utf8');
    assert.match(manifest, /application\/msword/);
    assert.match(manifest, /application\/vnd\.ms-excel/);
    const activity = await readFile(join(javaPkgDir, 'MainActivity.kt'), 'utf8');
    assert.match(activity, /endsWith\("\.doc"\) -> "doc"/);
    assert.match(activity, /endsWith\("\.xls"\) -> "xls"/);
    const second = patchAndroidProject(mainDir);
    assert.deepEqual(second, { manifestChanged: false, filePathsChanged: false, activityChanged: false });
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test('patchAndroidProject re-patches a MainActivity whose printWebView used empty PrintAttributes', async () => {
  const root = await mkdtemp(join(tmpdir(), 'hop-android-print-attrs-'));
  try {
    const mainDir = join(root, 'app/src/main');
    const javaPkgDir = join(mainDir, 'java/net/golbin/hop');
    await mkdir(javaPkgDir, { recursive: true });
    await mkdir(join(mainDir, 'res/xml'), { recursive: true });
    await writeFile(join(mainDir, 'AndroidManifest.xml'), '<manifest><application><activity android:name=".MainActivity"></activity></application></manifest>\n');
    await writeFile(join(mainDir, 'res/xml/file_paths.xml'), '<paths><files-path name="hop_files" path="." /><cache-path name="hop_cache" path="." /></paths>\n');
    await writeFile(
      join(javaPkgDir, 'MainActivity.kt'),
      `package net.golbin.hop

class MainActivity : TauriActivity() {
  // __HOP_ANDROID__ openDocumentPicker writeClipboard showTextActions speakText endsWith(".docx") endsWith(".doc") endsWith(".pptx") endsWith(".xls")
  // printManager.print(safeJobName, adapter, PrintAttributes.Builder().build())
}
`,
    );

    assert.equal(patchAndroidProject(mainDir).activityChanged, true);
    const activity = await readFile(join(javaPkgDir, 'MainActivity.kt'), 'utf8');
    assert.match(activity, /\.setMediaSize\(PrintAttributes\.MediaSize\.ISO_A4\)/);
    assert.match(activity, /\.setMinMargins\(PrintAttributes\.Margins\.NO_MARGINS\)/);
    assert.doesNotMatch(activity, /PrintAttributes\.Builder\(\)\.build\(\)/);
    assert.equal(patchAndroidProject(mainDir).activityChanged, false);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});
