package com.kantorku.office

import android.content.Intent
import android.net.Uri
import android.util.Base64
import android.webkit.JavascriptInterface
import androidx.core.content.FileProvider
import java.io.File

class OfficeBridge(
    private val activity: MainActivity,
    private val store: LocalFileStore
) {

    @JavascriptInterface
    fun listLocalDocs(): String = store.listDocsJson()

    @JavascriptInterface
    fun readLocalDoc(id: String): String = store.readDocJson(id)

    @JavascriptInterface
    fun saveLocalDoc(
        id: String,
        name: String,
        kind: String,
        extension: String,
        base64: String
    ): String = store.saveDoc(id, name, kind, extension, base64)

    @JavascriptInterface
    fun deleteLocalDoc(id: String): Boolean = store.deleteDoc(id)

    @JavascriptInterface
    fun renameLocalDoc(id: String, newName: String): Boolean = store.renameDoc(id, newName)

    @JavascriptInterface
    fun openFilePicker(requestId: String) {
        activity.runOnUiThread {
            activity.launchSystemFilePicker(requestId)
        }
    }

    @JavascriptInterface
    fun saveFileAs(requestId: String, suggestedName: String, mimeType: String, base64: String) {
        activity.runOnUiThread {
            activity.launchSystemSaveAs(requestId, suggestedName, mimeType, base64)
        }
    }

    @JavascriptInterface
    fun overwriteUri(uriString: String, base64: String): Boolean {
        return try {
            val uri = Uri.parse(uriString)
            val bytes = Base64.decode(base64, Base64.DEFAULT)
            activity.contentResolver.openOutputStream(uri, "wt")?.use { out ->
                out.write(bytes)
                out.flush()
            } ?: return false
            true
        } catch (_: Exception) {
            false
        }
    }

    @JavascriptInterface
    fun shareFile(filename: String, mimeType: String, base64: String): Boolean {
        return try {
            val sharedDir = File(activity.cacheDir, "shared").apply { mkdirs() }
            val safeName = filename.replace(Regex("[^A-Za-z0-9._\\- ]"), "_")
            val file = File(sharedDir, safeName)
            file.writeBytes(Base64.decode(base64, Base64.DEFAULT))

            val contentUri = FileProvider.getUriForFile(
                activity,
                "${activity.packageName}.fileprovider",
                file
            )
            activity.runOnUiThread {
                val shareIntent = Intent(Intent.ACTION_SEND).apply {
                    type = mimeType.ifBlank { "*/*" }
                    putExtra(Intent.EXTRA_STREAM, contentUri)
                    putExtra(Intent.EXTRA_SUBJECT, safeName)
                    addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION)
                }
                activity.startActivity(Intent.createChooser(shareIntent, "Bagikan $safeName"))
            }
            true
        } catch (_: Exception) {
            false
        }
    }

    @JavascriptInterface
    fun printCurrentPage(jobName: String) {
        activity.runOnUiThread {
            activity.printWebView(jobName.ifBlank { "KantorKu_Document" })
        }
    }

    @JavascriptInterface
    fun consumePendingIntentFile(): String {
        return activity.consumePendingIntentJson()
    }

    @JavascriptInterface
    fun getAppInfo(): String = AppUpdater.getAppInfoJson(activity)

    @JavascriptInterface
    fun checkUpdate(requestId: String, manifestUrl: String) {
        AppUpdater.checkForUpdate(activity, manifestUrl) { resultJson ->
            activity.deliverJsCallbackFromOutside(requestId, resultJson)
        }
    }

    @JavascriptInterface
    fun downloadAndInstallUpdate(requestId: String, apkUrl: String) {
        AppUpdater.downloadAndInstall(
            activity = activity,
            apkUrl = apkUrl,
            onProgress = { pct -> activity.deliverUpdateProgress(pct) },
            onComplete = { resultJson -> activity.deliverJsCallbackFromOutside(requestId, resultJson) }
        )
    }

    @JavascriptInterface
    fun pickAndInstallLocalApk(requestId: String) {
        activity.runOnUiThread {
            activity.launchLocalApkPicker(requestId)
        }
    }

    @JavascriptInterface
    fun setSystemBarColors(statusHex: String, navHex: String, lightNavIcons: Boolean) {
        activity.runOnUiThread {
            activity.updateSystemBarColors(statusHex, navHex, lightNavIcons)
        }
    }

    @JavascriptInterface
    fun openExternalUrl(url: String) {
        activity.runOnUiThread {
            try {
                val uri = Uri.parse(url.trim())
                val intent = Intent(Intent.ACTION_VIEW, uri).apply {
                    addFlags(Intent.FLAG_ACTIVITY_NEW_TASK)
                }
                activity.startActivity(intent)
            } catch (_: Exception) {
                // ignore malformed url or missing browser
            }
        }
    }

    @JavascriptInterface
    fun exitApp() {
        activity.runOnUiThread {
            activity.finish()
        }
    }
}
