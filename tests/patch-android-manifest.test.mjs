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
