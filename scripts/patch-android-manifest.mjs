#!/usr/bin/env node
import { existsSync, mkdirSync, readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

const repoRoot = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const defaultAndroidMainDir = join(
  repoRoot,
  'apps/desktop/src-tauri/gen/android/app/src/main',
);

const DOCX_MIME_TYPE =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const XLSX_MIME_TYPE =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const PPTX_MIME_TYPE =
  'application/vnd.openxmlformats-officedocument.presentationml.presentation';
const PPT_MIME_TYPE =
  'application/vnd.ms-powerpoint';
const DOC_MIME_TYPE = 'application/msword';
const XLS_MIME_TYPE = 'application/vnd.ms-excel';

const HWP_MIME_TYPES = [
  'application/x-hwp',
  'application/haansofthwp',
  'application/vnd.hancom.hwp',
  'application/vnd.hancom.hwpx',
  'application/hwp+zip',
  'application/x-hwpx',
  'application/hwpx',
  'application/haansofthwpx',
  'application/vnd.hancom.hwpml.document',
  DOCX_MIME_TYPE,
  DOC_MIME_TYPE,
  XLSX_MIME_TYPE,
  XLS_MIME_TYPE,
  PPTX_MIME_TYPE,
  PPT_MIME_TYPE,
  'text/csv',
  'text/tab-separated-values',
  'application/octet-stream',
];

const HOP_FILTERS_START = '<!-- HOP_ANDROID_FILTERS_START -->';
const HOP_FILTERS_END = '<!-- HOP_ANDROID_FILTERS_END -->';
const FILTER_INDENT = '            ';
const DATA_INDENT = '                ';

const HANGUL_EXTENSIONS = ['hwpx', 'HWPX', 'hwp', 'HWP'];
const MAX_DOTS_IN_FILE_NAME = 4;

function hangulPathPatterns() {
  const patterns = [];
  for (const extension of HANGUL_EXTENSIONS) {
    for (let dots = 1; dots <= MAX_DOTS_IN_FILE_NAME; dots += 1) {
      patterns.push(`${'.*\\\\.'.repeat(dots - 1)}.*\\\\.${extension}`);
    }
  }
  return patterns;
}

function intentFilter(lines) {
  return [`${FILTER_INDENT}<intent-filter>`, ...lines.map((line) => `${DATA_INDENT}${line}`), `${FILTER_INDENT}</intent-filter>`];
}

const VIEW_HEADER = [
  '<action android:name="android.intent.action.VIEW" />',
  '<category android:name="android.intent.category.DEFAULT" />',
  '<category android:name="android.intent.category.BROWSABLE" />',
];
const CONTENT_AND_FILE_SCHEMES = ['<data android:scheme="content" />', '<data android:scheme="file" />'];
const mimeData = (mime) => `<data android:mimeType="${mime}" />`;

function hangulExtensionViewFilter(mimeType) {
  return intentFilter([
    ...VIEW_HEADER,
    ...CONTENT_AND_FILE_SCHEMES,
    '<data android:host="*" />',
    ...(mimeType ? [mimeData(mimeType)] : []),
    ...hangulPathPatterns().map((pattern) => `<data android:pathPattern="${pattern}" />`),
  ]);
}

const HOP_INTENT_FILTERS_BLOCK = [
  `${FILTER_INDENT}${HOP_FILTERS_START}`,
  ...intentFilter([...VIEW_HEADER, ...CONTENT_AND_FILE_SCHEMES, ...HWP_MIME_TYPES.map(mimeData)]),
  ...intentFilter([
    '<action android:name="android.intent.action.SEND" />',
    '<category android:name="android.intent.category.DEFAULT" />',
    ...HWP_MIME_TYPES.map(mimeData),
  ]),
  ...intentFilter([
    ...VIEW_HEADER,
    '<data android:scheme="net.golbin.hop" android:host="oauth" android:pathPrefix="/callback" />',
  ]),
  ...hangulExtensionViewFilter('*/*'),
  ...hangulExtensionViewFilter(null),
  `${FILTER_INDENT}${HOP_FILTERS_END}`,
].join('\n');

const MAIN_ACTIVITY_MARKER = '__HOP_ANDROID__';

const INTENT_FILTER_PATTERN = /[ \t]*<intent-filter[^>]*>[\s\S]*?<\/intent-filter>[ \t]*\r?\n?/g;
const HOP_HANDLED_MIME_TYPES = new Set(HWP_MIME_TYPES);

function isUnmarkedHopFilter(filter) {
  if (filter.includes('android:scheme="net.golbin.hop"')) return true;
  const handlesFiles = filter.includes('android.intent.action.VIEW') || filter.includes('android.intent.action.SEND');
  const mimeTypes = [...filter.matchAll(/android:mimeType="([^"]+)"/g)].map((match) => match[1]);
  return handlesFiles && mimeTypes.some((mime) => HOP_HANDLED_MIME_TYPES.has(mime));
}

function replaceMarkedBlock(xml) {
  const start = xml.indexOf(HOP_FILTERS_START);
  const end = xml.indexOf(HOP_FILTERS_END, start);
  if (start === -1 || end === -1) return null;
  const lineStart = xml.lastIndexOf('\n', start) + 1;
  return `${xml.slice(0, lineStart)}${HOP_INTENT_FILTERS_BLOCK}${xml.slice(end + HOP_FILTERS_END.length)}`;
}

function insertBlockReplacingUnmarkedFilters(xml, manifestPath) {
  const withoutLegacy = xml.replace(INTENT_FILTER_PATTERN, (filter) => (isUnmarkedHopFilter(filter) ? '' : filter));
  const closingActivity = withoutLegacy.indexOf('</activity>');
  if (closingActivity === -1) {
    throw new Error(`Closing </activity> tag not found in ${manifestPath}`);
  }
  const beforeClosing = withoutLegacy.slice(0, closingActivity).replace(/\s*$/, '');
  return `${beforeClosing}\n${HOP_INTENT_FILTERS_BLOCK}\n        ${withoutLegacy.slice(closingActivity)}`;
}

const REQUIRED_PERMISSIONS = [
  'android.permission.INTERNET',
  'android.permission.ACCESS_NETWORK_STATE',
];

function ensureNetworkPermissions(xml, manifestPath) {
  const missing = REQUIRED_PERMISSIONS.filter(
    (permission) => !xml.includes(`android:name="${permission}"`),
  );
  if (missing.length === 0) return xml;
  const appIdx = xml.indexOf('<application');
  if (appIdx === -1) {
    throw new Error(`Opening <application> tag not found in ${manifestPath}`);
  }
  const lastNewline = xml.lastIndexOf('\n', appIdx);
  const prefixOnLine = xml.slice(lastNewline + 1, appIdx);
  const hasOwnLine = /^[ \t]*$/.test(prefixOnLine);
  const indent = hasOwnLine ? prefixOnLine : '    ';
  const insertAt = hasOwnLine ? lastNewline + 1 : appIdx;
  const lines = `${missing.map((perm) => `${indent}<uses-permission android:name="${perm}" />`).join('\n')}\n`;
  return `${xml.slice(0, insertAt)}${lines}${xml.slice(insertAt)}`;
}

function patchAndroidManifest(manifestPath) {
  if (!existsSync(manifestPath)) {
    throw new Error(`AndroidManifest.xml not found at ${manifestPath}`);
  }
  const xml = readFileSync(manifestPath, 'utf8');
  const withFilters = replaceMarkedBlock(xml) ?? insertBlockReplacingUnmarkedFilters(xml, manifestPath);
  const patched = ensureNetworkPermissions(withFilters, manifestPath);
  if (patched === xml) return false;
  writeFileSync(manifestPath, patched, 'utf8');
  return true;
}

function patchFileProviderPaths(filePathsPath) {
  const requiredEntries = [
    '  <files-path name="hop_files" path="." />',
    '  <cache-path name="hop_cache" path="." />',
  ];

  if (!existsSync(filePathsPath)) {
    mkdirSync(dirname(filePathsPath), { recursive: true });
    const initialXml = [
      '<?xml version="1.0" encoding="utf-8"?>',
      '<paths xmlns:android="http://schemas.android.com/apk/res/android">',
      '  <external-path name="my_images" path="." />',
      '  <cache-path name="my_cache_images" path="." />',
      ...requiredEntries,
      '</paths>',
      '',
    ].join('\n');
    writeFileSync(filePathsPath, initialXml, 'utf8');
    return true;
  }

  let xml = readFileSync(filePathsPath, 'utf8');
  const missing = requiredEntries.filter((entry) => {
    const tagMatch = entry.match(/name="([^"]+)"/);
    return tagMatch ? !xml.includes(`name="${tagMatch[1]}"`) : !xml.includes(entry.trim());
  });
  if (missing.length === 0) return false;

  const closingPaths = '</paths>';
  const idx = xml.indexOf(closingPaths);
  if (idx === -1) {
    throw new Error(`Closing </paths> tag not found in ${filePathsPath}`);
  }
  xml = `${xml.slice(0, idx)}${missing.join('\n')}\n${xml.slice(idx)}`;
  writeFileSync(filePathsPath, xml, 'utf8');
  return true;
}

function findMainActivityPath(javaRoot) {
  if (!existsSync(javaRoot)) return null;
  const stack = [javaRoot];
  while (stack.length > 0) {
    const dir = stack.pop();
    for (const entry of readdirSync(dir, { withFileTypes: true })) {
      const fullPath = join(dir, entry.name);
      if (entry.isDirectory()) {
        stack.push(fullPath);
      } else if (entry.name === 'MainActivity.kt') {
        return fullPath;
      }
    }
  }
  return null;
}

function buildMainActivitySource(packageDeclaration) {
  return `${packageDeclaration}

import android.app.Activity
import android.content.ClipData
import android.content.ClipboardManager
import android.content.Context
import android.content.Intent
import android.graphics.Rect
import android.net.Uri
import android.os.Build
import android.os.Bundle
import android.print.PrintAttributes
import android.print.PrintManager
import android.provider.OpenableColumns
import android.speech.tts.TextToSpeech
import android.speech.tts.UtteranceProgressListener
import android.util.Base64
import android.view.ActionMode
import android.view.Menu
import android.view.MenuItem
import android.view.View
import android.webkit.JavascriptInterface
import android.webkit.WebView
import androidx.activity.enableEdgeToEdge
import androidx.activity.result.contract.ActivityResultContracts
import androidx.core.content.FileProvider
import org.json.JSONArray
import org.json.JSONObject
import java.io.File
import java.io.FileOutputStream
import java.security.MessageDigest
import java.util.Locale
import java.util.concurrent.Executors

private const val TEXT_ACTION_CUT = 1
private const val TEXT_ACTION_COPY = 2
private const val TEXT_ACTION_PASTE = 3
private const val TEXT_ACTION_SELECT_ALL = 4

class MainActivity : TauriActivity() {
  private val pendingLock = Any()
  private val pendingIntents = mutableListOf<Pair<String, String?>>()
  private var pendingOAuthCallbackUrl: String? = null
  private val displayNameCache = mutableMapOf<String, String>()
  private val cacheExecutor = Executors.newSingleThreadExecutor()
  @Volatile
  private var attachedWebView: WebView? = null
  // Touched on the UI thread only.
  private var textActionMode: ActionMode? = null
  private var ttsEngine: TextToSpeech? = null
  @Volatile
  private var ttsReady: Boolean = false
  @Volatile
  private var pendingTtsText: String? = null
  @Volatile
  private var pendingTtsRate: Float = 1.0f

  private val openDocumentLauncher =
    registerForActivityResult(ActivityResultContracts.StartActivityForResult()) { result ->
      val uri = if (result.resultCode == Activity.RESULT_OK) result.data?.data else null
      if (uri != null) {
        takePersistablePermission(uri)
        val uriString = uri.toString()
        val fileName = queryDisplayName(uri)
        synchronized(pendingLock) {
          if (!fileName.isNullOrBlank()) {
            displayNameCache[uriString] = fileName
          }
        }
        dispatchPickerResultToWebView(uriString, fileName, cancelled = false)
      } else {
        dispatchPickerResultToWebView(null, null, cancelled = true)
      }
    }

  override fun onCreate(savedInstanceState: Bundle?) {
    enableEdgeToEdge()
    super.onCreate(savedInstanceState)
    intent?.let { captureIncomingIntent(it, notifyWebView = false) }
  }

  override fun onNewIntent(intent: Intent) {
    super.onNewIntent(intent)
    setIntent(intent)
    captureIncomingIntent(intent, notifyWebView = true)
  }

  override fun onWebViewCreate(webView: WebView) {
    super.onWebViewCreate(webView)
    attachedWebView = webView
    webView.addJavascriptInterface(HopAndroidBridge(), "${MAIN_ACTIVITY_MARKER}")
  }

  override fun onDestroy() {
    runCatching {
      ttsEngine?.stop()
      ttsEngine?.shutdown()
    }
    ttsEngine = null
    ttsReady = false
    cacheExecutor.shutdown()
    super.onDestroy()
  }

  private fun dispatchTtsDoneToWebView() {
    val script = "window.dispatchEvent(new CustomEvent('hop-android-tts-done'));"
    runOnUiThread {
      attachedWebView?.evaluateJavascript(script, null)
    }
  }

  private fun speakNativeTts(text: String, rate: Float): Boolean {
    val clean = text.trim()
    if (clean.isEmpty()) return false
    val clampedRate = rate.coerceIn(0.5f, 2.5f)
    runOnUiThread {
      val existing = ttsEngine
      if (existing != null && ttsReady) {
        existing.setSpeechRate(clampedRate)
        existing.speak(clean, TextToSpeech.QUEUE_FLUSH, null, "hop-tts-\${System.nanoTime()}")
        return@runOnUiThread
      }
      pendingTtsText = clean
      pendingTtsRate = clampedRate
      if (existing == null) {
        var instance: TextToSpeech? = null
        instance = TextToSpeech(this@MainActivity) { status ->
          if (status == TextToSpeech.SUCCESS) {
            val engine = instance ?: return@TextToSpeech
            runCatching { engine.language = Locale.getDefault() }
            engine.setOnUtteranceProgressListener(object : UtteranceProgressListener() {
              override fun onStart(utteranceId: String?) {}
              override fun onDone(utteranceId: String?) {
                dispatchTtsDoneToWebView()
              }
              @Deprecated("Deprecated in Java")
              override fun onError(utteranceId: String?) {
                dispatchTtsDoneToWebView()
              }
            })
            ttsReady = true
            val queued = pendingTtsText
            pendingTtsText = null
            if (!queued.isNullOrEmpty()) {
              engine.setSpeechRate(pendingTtsRate)
              engine.speak(queued, TextToSpeech.QUEUE_FLUSH, null, "hop-tts-\${System.nanoTime()}")
            }
          }
        }
        ttsEngine = instance
      }
    }
    return true
  }

  private fun stopNativeTts(): Boolean {
    pendingTtsText = null
    runOnUiThread {
      runCatching { ttsEngine?.stop() }
    }
    return true
  }

  private fun captureIncomingIntent(intent: Intent, notifyWebView: Boolean) {
    val uri = extractIncomingUri(intent) ?: return
    val uriString = uri.toString()
    if (uriString.isBlank()) return

    if (uri.scheme == "net.golbin.hop" && uri.host == "oauth") {
      if (uri.getQueryParameter("done") == "1") return
      synchronized(pendingLock) {
        if (!notifyWebView || attachedWebView == null) {
          pendingOAuthCallbackUrl = uriString
          return
        }
      }
      dispatchOAuthCallbackToWebView(uriString)
      return
    }

    val fileName = queryDisplayName(uri)
    val openedPath = if (uri.scheme == "file") (uri.path ?: uriString) else uriString

    if (uri.scheme == "content") {
      takePersistablePermission(uri)
      val targetCacheFile = cacheFileForUri(uriString, fileName)
      cacheExecutor.execute {
        copyUriToCacheFile(uri, targetCacheFile)
      }
    }

    synchronized(pendingLock) {
      if (!fileName.isNullOrBlank()) {
        displayNameCache[openedPath] = fileName
      }
      if (!notifyWebView || attachedWebView == null) {
        pendingIntents.add(openedPath to fileName)
        return
      }
    }
    dispatchOpenIntentToWebView(openedPath, fileName)
  }

  private fun takePersistablePermission(uri: Uri) {
    try {
      contentResolver.takePersistableUriPermission(
        uri,
        Intent.FLAG_GRANT_READ_URI_PERMISSION or Intent.FLAG_GRANT_WRITE_URI_PERMISSION,
      )
      return
    } catch (_: SecurityException) {
    } catch (_: UnsupportedOperationException) {
    }
    try {
      contentResolver.takePersistableUriPermission(uri, Intent.FLAG_GRANT_READ_URI_PERMISSION)
    } catch (_: SecurityException) {
    } catch (_: UnsupportedOperationException) {
    }
  }

  private fun recentCacheDir(): File {
    val baseDir = if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.N) {
      dataDir
    } else {
      File(applicationInfo.dataDir)
    }
    return File(baseDir, "recent-cache").apply { mkdirs() }
  }

  private fun cacheFileForUri(uriString: String, fileName: String?): File {
    val digest = MessageDigest.getInstance("SHA-256")
      .digest(uriString.toByteArray(Charsets.UTF_8))
    val hex = digest.joinToString("") { "%02x".format(it) }
    val rawName = fileName?.trim().orEmpty().ifEmpty { Uri.parse(uriString).lastPathSegment.orEmpty() }
    val cleanName = rawName.substringBefore('?').substringBefore('#').lowercase()
    val ext = when {
      cleanName.endsWith(".docx") -> "docx"
      cleanName.endsWith(".doc") -> "doc"
      cleanName.endsWith(".hwpx") -> "hwpx"
      cleanName.endsWith(".pptx") -> "pptx"
      cleanName.endsWith(".ppt") -> "ppt"
      cleanName.endsWith(".xlsx") -> "xlsx"
      cleanName.endsWith(".xls") -> "xls"
      cleanName.endsWith(".csv") -> "csv"
      cleanName.endsWith(".tsv") -> "tsv"
      else -> "hwp"
    }
    return File(recentCacheDir(), "\${hex}.\${ext}")
  }

  private fun copyUriToCacheFile(uri: Uri, targetFile: File): Boolean {
    val tempFile = File(targetFile.parentFile, "\${targetFile.name}.\${System.nanoTime()}.tmp")
    return try {
      val input = contentResolver.openInputStream(uri) ?: return false
      input.use { stream ->
        FileOutputStream(tempFile).use { output ->
          val buffer = ByteArray(64 * 1024)
          while (true) {
            val read = stream.read(buffer)
            if (read <= 0) break
            output.write(buffer, 0, read)
          }
          output.flush()
        }
      }
      if (tempFile.length() == 0L) {
        tempFile.delete()
        return false
      }
      var moved = tempFile.renameTo(targetFile)
      if (!moved && targetFile.exists()) {
        targetFile.delete()
        moved = tempFile.renameTo(targetFile)
      }
      if (!moved) {
        tempFile.delete()
      }
      moved
    } catch (_: Exception) {
      tempFile.delete()
      false
    }
  }

  private fun extractIncomingUri(intent: Intent): Uri? {
    return when (intent.action) {
      Intent.ACTION_VIEW -> intent.data
      Intent.ACTION_SEND -> extractStreamUri(intent)
      else -> null
    }
  }

  @Suppress("DEPRECATION")
  private fun extractStreamUri(intent: Intent): Uri? {
    return if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.TIRAMISU) {
      intent.getParcelableExtra(Intent.EXTRA_STREAM, Uri::class.java)
    } else {
      intent.getParcelableExtra(Intent.EXTRA_STREAM)
    }
  }

  private fun queryDisplayName(uri: Uri): String? {
    if (uri.scheme == "file") {
      return uri.lastPathSegment
    }
    return try {
      contentResolver.query(uri, arrayOf(OpenableColumns.DISPLAY_NAME), null, null, null)?.use { cursor ->
        val index = cursor.getColumnIndex(OpenableColumns.DISPLAY_NAME)
        if (index >= 0 && cursor.moveToFirst()) cursor.getString(index) else null
      }
    } catch (_: Exception) {
      null
    }
  }

  private fun dispatchOpenIntentToWebView(uriString: String, fileName: String?) {
    val detailJson = JSONObject().apply {
      put("uri", uriString)
      if (!fileName.isNullOrBlank()) {
        put("fileName", fileName)
      }
    }.toString()
    val script = "window.dispatchEvent(new CustomEvent('hop-android-open-uri', { detail: $detailJson }));"
    runOnUiThread {
      attachedWebView?.evaluateJavascript(script, null)
    }
  }

  private fun dispatchOAuthCallbackToWebView(url: String) {
    val detailJson = JSONObject().apply {
      put("url", url)
    }.toString()
    val script = "window.dispatchEvent(new CustomEvent('hop-android-oauth-callback', { detail: $detailJson }));"
    runOnUiThread {
      attachedWebView?.evaluateJavascript(script, null)
    }
  }

  private fun dispatchPickerResultToWebView(
    uriString: String?,
    fileName: String?,
    cancelled: Boolean,
  ) {
    val detailJson = JSONObject().apply {
      put("cancelled", cancelled)
      if (!uriString.isNullOrBlank()) {
        put("uri", uriString)
      }
      if (!fileName.isNullOrBlank()) {
        put("fileName", fileName)
      }
    }.toString()
    val script = "window.dispatchEvent(new CustomEvent('hop-android-picker-result', { detail: $detailJson }));"
    runOnUiThread {
      attachedWebView?.evaluateJavascript(script, null)
    }
  }

  private fun parseContentRect(rectJson: String?): Rect? {
    if (rectJson.isNullOrBlank()) return null
    val json = try {
      JSONObject(rectJson)
    } catch (_: Exception) {
      return null
    }
    val values = listOf("left", "top", "right", "bottom").map { json.optDouble(it, Double.NaN) }
    if (values.any { it.isNaN() || it.isInfinite() }) return null
    val density = resources.displayMetrics.density
    val left = (values[0] * density).toInt()
    val top = (values[1] * density).toInt()
    val right = (values[2] * density).toInt().coerceAtLeast(left + 1)
    val bottom = (values[3] * density).toInt().coerceAtLeast(top + 1)
    // ActionMode content rects are in the originating view's coordinates; the framework
    // offsets them by the WebView's on-screen location itself.
    return Rect(left, top, right, bottom)
  }

  private fun dispatchTextActionToWebView(action: String) {
    val detailJson = JSONObject().apply { put("action", action) }.toString()
    val script = "window.dispatchEvent(new CustomEvent('hop-android-text-action', { detail: $detailJson }));"
    runOnUiThread {
      attachedWebView?.evaluateJavascript(script, null)
    }
  }

  private fun hideTextActionMode() {
    val mode = textActionMode
    textActionMode = null
    mode?.finish()
  }

  private fun showTextActionMode(webView: WebView, contentRect: Rect, hasSelection: Boolean) {
    hideTextActionMode()
    val callback = object : ActionMode.Callback2() {
      override fun onCreateActionMode(mode: ActionMode, menu: Menu): Boolean {
        if (hasSelection) {
          menu.add(Menu.NONE, TEXT_ACTION_CUT, 0, android.R.string.cut)
          menu.add(Menu.NONE, TEXT_ACTION_COPY, 1, android.R.string.copy)
        }
        menu.add(Menu.NONE, TEXT_ACTION_PASTE, 2, android.R.string.paste)
        menu.add(Menu.NONE, TEXT_ACTION_SELECT_ALL, 3, android.R.string.selectAll)
        return true
      }

      override fun onPrepareActionMode(mode: ActionMode, menu: Menu): Boolean = false

      override fun onActionItemClicked(mode: ActionMode, item: MenuItem): Boolean {
        val action = when (item.itemId) {
          TEXT_ACTION_CUT -> "cut"
          TEXT_ACTION_COPY -> "copy"
          TEXT_ACTION_PASTE -> "paste"
          TEXT_ACTION_SELECT_ALL -> "select-all"
          else -> return false
        }
        mode.finish()
        dispatchTextActionToWebView(action)
        return true
      }

      override fun onDestroyActionMode(mode: ActionMode) {
        if (textActionMode === mode) {
          textActionMode = null
        }
      }

      override fun onGetContentRect(mode: ActionMode, view: View, outRect: Rect) {
        outRect.set(contentRect)
      }
    }
    textActionMode = webView.startActionMode(callback, ActionMode.TYPE_FLOATING)
  }

  private inner class HopAndroidBridge {
    @JavascriptInterface
    fun showTextActions(rectJson: String?, hasSelection: Boolean): Boolean {
      val webView = attachedWebView ?: return false
      val contentRect = parseContentRect(rectJson) ?: return false
      runOnUiThread {
        try {
          showTextActionMode(webView, contentRect, hasSelection)
        } catch (_: Exception) {
          textActionMode = null
        }
      }
      return true
    }

    @JavascriptInterface
    fun hideTextActions(): Boolean {
      runOnUiThread {
        hideTextActionMode()
      }
      return true
    }

    @JavascriptInterface
    fun takePendingIntentsJson(): String {
      val items = synchronized(pendingLock) {
        if (pendingIntents.isEmpty()) return "[]"
        val copy = pendingIntents.toList()
        pendingIntents.clear()
        copy
      }
      val array = JSONArray()
      for ((uri, fileName) in items) {
        array.put(
          JSONObject().apply {
            put("uri", uri)
            if (!fileName.isNullOrBlank()) {
              put("fileName", fileName)
            }
          },
        )
      }
      return array.toString()
    }

    @JavascriptInterface
    fun getDisplayName(uriString: String): String {
      synchronized(pendingLock) {
        displayNameCache[uriString]?.let { return it }
      }
      val parsed = runCatching { Uri.parse(uriString) }.getOrNull() ?: return ""
      val resolved = queryDisplayName(parsed) ?: ""
      if (resolved.isNotBlank()) {
        synchronized(pendingLock) {
          displayNameCache[uriString] = resolved
        }
      }
      return resolved
    }

    @JavascriptInterface
    fun openDocumentPicker(): Boolean {
      return try {
        val pickerIntent = Intent(Intent.ACTION_OPEN_DOCUMENT).apply {
          addCategory(Intent.CATEGORY_OPENABLE)
          type = "*/*"
          addFlags(
            Intent.FLAG_GRANT_READ_URI_PERMISSION or
              Intent.FLAG_GRANT_WRITE_URI_PERMISSION or
              Intent.FLAG_GRANT_PERSISTABLE_URI_PERMISSION,
          )
        }
        runOnUiThread {
          try {
            openDocumentLauncher.launch(pickerIntent)
          } catch (_: Exception) {
            dispatchPickerResultToWebView(null, null, cancelled = true)
          }
        }
        true
      } catch (_: Exception) {
        false
      }
    }

    @JavascriptInterface
    fun cacheRecentDocumentAsync(uriString: String, fileName: String): String {
      val parsed = runCatching { Uri.parse(uriString) }.getOrNull() ?: return ""
      if (parsed.scheme != "content") return ""
      val target = cacheFileForUri(uriString, fileName)
      cacheExecutor.execute {
        copyUriToCacheFile(parsed, target)
      }
      return target.absolutePath
    }

    @JavascriptInterface
    fun cacheContentUriSync(uriString: String, fileName: String): String {
      val parsed = runCatching { Uri.parse(uriString) }.getOrNull() ?: return ""
      if (parsed.scheme != "content") return ""
      val target = cacheFileForUri(uriString, fileName)
      return if (copyUriToCacheFile(parsed, target)) target.absolutePath else ""
    }

    @JavascriptInterface
    fun openExternalUrl(url: String, chooseApp: Boolean): Boolean {
      val parsed = runCatching { Uri.parse(url) }.getOrNull() ?: return false
      val scheme = parsed.scheme?.lowercase() ?: return false
      if (scheme !in setOf("http", "https", "mailto")) return false
      return try {
        val baseIntent = Intent(Intent.ACTION_VIEW, parsed).apply {
          addCategory(Intent.CATEGORY_BROWSABLE)
        }
        val launchIntent = if (chooseApp) {
          Intent.createChooser(baseIntent, null)
        } else {
          baseIntent
        }
        launchIntent.addFlags(Intent.FLAG_ACTIVITY_NEW_TASK)
        startActivity(launchIntent)
        true
      } catch (_: Exception) {
        false
      }
    }

    private val sharedFilesKept = 7

    private fun pruneSharedFiles(shareDir: File) {
      shareDir.listFiles()
        ?.filter { it.isFile }
        ?.sortedByDescending { it.lastModified() }
        ?.drop(sharedFilesKept)
        ?.forEach { it.delete() }
    }

    @JavascriptInterface
    fun shareBase64File(
      base64Data: String,
      fileName: String,
      mimeType: String,
      mode: String,
    ): Boolean {
      return try {
        val safeName = File(fileName).name.ifBlank { "document" }
        val shareDir = File(cacheDir, "shared").apply { mkdirs() }
        pruneSharedFiles(shareDir)
        val targetFile = File(shareDir, safeName)
        targetFile.writeBytes(Base64.decode(base64Data, Base64.DEFAULT))
        val contentUri = FileProvider.getUriForFile(
          this@MainActivity,
          "$packageName.fileprovider",
          targetFile,
        )
        val safeMime = mimeType.ifBlank { "application/octet-stream" }
        val baseIntent = if (mode == "view") {
          Intent(Intent.ACTION_VIEW).apply {
            setDataAndType(contentUri, safeMime)
          }
        } else {
          Intent(Intent.ACTION_SEND).apply {
            type = safeMime
            putExtra(Intent.EXTRA_STREAM, contentUri)
          }
        }
        baseIntent.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION)
        val chooser = Intent.createChooser(baseIntent, safeName).apply {
          addFlags(Intent.FLAG_ACTIVITY_NEW_TASK)
        }
        startActivity(chooser)
        true
      } catch (_: Exception) {
        false
      }
    }

    @JavascriptInterface
    fun writeClipboard(text: String?, html: String?): Boolean {
      return try {
        val clipboard = getSystemService(Context.CLIPBOARD_SERVICE) as? ClipboardManager ?: return false
        val safeText = text ?: ""
        val safeHtml = html ?: ""
        val clip = if (safeHtml.isNotBlank()) {
          ClipData.newHtmlText("HOP", safeText, safeHtml)
        } else {
          ClipData.newPlainText("HOP", safeText)
        }
        clipboard.setPrimaryClip(clip)
        true
      } catch (_: Exception) {
        false
      }
    }

    @JavascriptInterface
    fun readClipboardJson(): String {
      return try {
        val clipboard = getSystemService(Context.CLIPBOARD_SERVICE) as? ClipboardManager
        val clip = clipboard?.primaryClip
        if (clip == null || clip.itemCount <= 0) {
          JSONObject().apply {
            put("text", "")
            put("html", "")
          }.toString()
        } else {
          val item = clip.getItemAt(0)
          val text = item.coerceToText(this@MainActivity)?.toString() ?: ""
          val html = item.htmlText ?: ""
          JSONObject().apply {
            put("text", text)
            put("html", html)
          }.toString()
        }
      } catch (_: Exception) {
        JSONObject().apply {
          put("text", "")
          put("html", "")
        }.toString()
      }
    }

    @JavascriptInterface
    fun printWebView(jobName: String): Boolean {
      return printWebViewWithOrientation(jobName, false)
    }

    @JavascriptInterface
    fun printWebViewWithOrientation(jobName: String, landscape: Boolean): Boolean {
      val webView = attachedWebView ?: return false
      val safeJobName = jobName.trim().ifEmpty { "HOP" }
      val mediaSize = if (landscape) {
        PrintAttributes.MediaSize.ISO_A4.asLandscape()
      } else {
        PrintAttributes.MediaSize.ISO_A4
      }
      runOnUiThread {
        val printManager = getSystemService(Context.PRINT_SERVICE) as? PrintManager ?: return@runOnUiThread
        val adapter = webView.createPrintDocumentAdapter(safeJobName)
        printManager.print(
          safeJobName,
          adapter,
          PrintAttributes.Builder()
            .setMediaSize(mediaSize)
            .setMinMargins(PrintAttributes.Margins.NO_MARGINS)
            .build()
        )
      }
      return true
    }

    @JavascriptInterface
    fun speakText(text: String, rate: Float): Boolean {
      return speakNativeTts(text, rate)
    }

    @JavascriptInterface
    fun takePendingOAuthCallbackUrl(): String {
      return synchronized(pendingLock) {
        val url = pendingOAuthCallbackUrl ?: ""
        pendingOAuthCallbackUrl = null
        url
      }
    }

    @JavascriptInterface
    fun stopSpeaking(): Boolean {
      return stopNativeTts()
    }
  }
}
`;
}

function patchMainActivity(javaRoot) {
  const activityPath = findMainActivityPath(javaRoot);
  if (!activityPath) return false;
  const existing = readFileSync(activityPath, 'utf8');
  if (
    existing.includes(MAIN_ACTIVITY_MARKER) &&
    existing.includes('openDocumentPicker') &&
    existing.includes('writeClipboard') &&
    existing.includes('showTextActions') &&
    existing.includes('speakText') &&
    existing.includes('takePendingOAuthCallbackUrl') &&
    existing.includes('getQueryParameter("done")') &&
    existing.includes('endsWith(".docx")') &&
    existing.includes('endsWith(".pptx")') &&
    existing.includes('endsWith(".doc")') &&
    existing.includes('endsWith(".xls")') &&
    existing.includes('ISO_A4') &&
    existing.includes('NO_MARGINS') &&
    existing.includes('printWebViewWithOrientation')
  ) {
    return false;
  }

  const packageLine = existing
    .split(/\r?\n/)
    .find((line) => line.trim().startsWith('package '))
    ?.trim();
  if (!packageLine) {
    throw new Error(`Package declaration not found in ${activityPath}`);
  }
  writeFileSync(activityPath, buildMainActivitySource(packageLine), 'utf8');
  return true;
}

export function patchAndroidProject(androidMainDir = defaultAndroidMainDir) {
  const manifestChanged = patchAndroidManifest(join(androidMainDir, 'AndroidManifest.xml'));
  const filePathsChanged = patchFileProviderPaths(join(androidMainDir, 'res/xml/file_paths.xml'));
  const activityChanged = patchMainActivity(join(androidMainDir, 'java'));
  return { manifestChanged, filePathsChanged, activityChanged };
}

const isCliInvocation =
  process.argv[1] && resolve(process.argv[1]) === resolve(fileURLToPath(import.meta.url));

if (isCliInvocation) {
  try {
    const result = patchAndroidProject();
    console.log('[android] Patched Android project:', result);
  } catch (error) {
    console.error(`[android] ${error instanceof Error ? error.message : String(error)}`);
    process.exit(1);
  }
}
