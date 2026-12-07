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
    assert.equal(
      manifest.match(/application\/vnd\.openxmlformats-officedocument\.wordprocessingml\.document/g)?.length,
      2,
      'VIEW and SEND filters both accept DOCX',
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
    assert.match(activity, /printWebView/);
    assert.match(activity, /writeClipboard/);
    assert.match(activity, /readClipboardJson/);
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
    assert.match(activity, /cleanName\.endsWith\("\.docx"\) -> "docx"/);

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
  // __HOP_ANDROID__ bridge with openDocumentPicker and writeClipboard, no text actions yet.
}
`,
    );

    const result = patchAndroidProject(mainDir);
    assert.deepEqual(result, { manifestChanged: false, filePathsChanged: false, activityChanged: true });
    const activity = await readFile(join(javaPkgDir, 'MainActivity.kt'), 'utf8');
    assert.match(activity, /fun showTextActions/);
    assert.match(activity, /fun openDocumentPicker/);
    assert.equal(patchAndroidProject(mainDir).activityChanged, false);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});

test('patchAndroidProject upgrades HWP-only filters and activities from older builds to accept DOCX', async () => {
  const root = await mkdtemp(join(tmpdir(), 'hop-android-docx-'));
  try {
    const mainDir = join(root, 'app/src/main');
    const javaPkgDir = join(mainDir, 'java/net/golbin/hop');
    await mkdir(javaPkgDir, { recursive: true });
    await mkdir(join(mainDir, 'res/xml'), { recursive: true });
    await writeFile(
      join(mainDir, 'AndroidManifest.xml'),
      `<manifest xmlns:android="http://schemas.android.com/apk/res/android">
    <application>
        <activity android:name=".MainActivity" android:exported="true">
            <intent-filter>
                <action android:name="android.intent.action.VIEW" />
                <data android:mimeType="application/x-hwp" />
            </intent-filter>
            <intent-filter>
                <action android:name="android.intent.action.SEND" />
                <data android:mimeType="application/x-hwp" />
            </intent-filter>
        </activity>
    </application>
</manifest>
`,
    );
    await writeFile(join(mainDir, 'res/xml/file_paths.xml'), '<paths></paths>\n');
    await writeFile(
      join(javaPkgDir, 'MainActivity.kt'),
      `package net.golbin.hop
// __HOP_ANDROID__ openDocumentPicker writeClipboard (generated before DOCX support)
`,
    );

    const first = patchAndroidProject(mainDir);
    assert.equal(first.manifestChanged, true);
    assert.equal(first.activityChanged, true);
    const manifest = await readFile(join(mainDir, 'AndroidManifest.xml'), 'utf8');
    assert.equal(manifest.match(/wordprocessingml\.document/g)?.length, 2);
    assert.equal(manifest.match(/android\.intent\.action\.VIEW/g)?.length, 1);
    const activity = await readFile(join(javaPkgDir, 'MainActivity.kt'), 'utf8');
    assert.match(activity, /"\.docx"/);

    const second = patchAndroidProject(mainDir);
    assert.equal(second.manifestChanged, false);
    assert.equal(second.activityChanged, false);
  } finally {
    await rm(root, { recursive: true, force: true });
  }
});
