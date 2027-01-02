package com.kantorku.office

import android.app.Activity
import android.content.Context
import android.content.Intent
import android.net.Uri
import android.os.Build
import android.provider.Settings
import androidx.core.content.FileProvider
import androidx.core.content.pm.PackageInfoCompat
import org.json.JSONObject
import java.io.BufferedInputStream
import java.io.File
import java.io.FileOutputStream
import java.net.HttpURLConnection
import java.net.URL
import kotlin.concurrent.thread

object AppUpdater {

    fun getAppInfoJson(context: Context): String {
        val pkg = context.packageName
        val pInfo = if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.TIRAMISU) {
            context.packageManager.getPackageInfo(pkg, android.content.pm.PackageManager.PackageInfoFlags.of(0))
        } else {
            @Suppress("DEPRECATION")
            context.packageManager.getPackageInfo(pkg, 0)
        }
        val versionCode = PackageInfoCompat.getLongVersionCode(pInfo)
        val versionName = pInfo.versionName ?: "1.4.2"
        return JSONObject().apply {
            put("versionName", versionName)
            put("versionCode", versionCode)
            put("packageName", pkg)
            put("androidSdk", Build.VERSION.SDK_INT)
        }.toString()
    }

    private fun parseSemVerScore(versionStr: String): Long {
        val cleaned = versionStr.trim().removePrefix("v").removePrefix("V")
        val parts = cleaned.split(".", "-", " ").mapNotNull { it.toLongOrNull() }
        val major = parts.getOrElse(0) { 0L }
        val minor = parts.getOrElse(1) { 0L }
        val patch = parts.getOrElse(2) { 0L }
        return major * 1_000_000L + minor * 1_000L + patch
    }

    private fun fetchJsonBody(urlStr: String): Pair<Int, String?> {
        val conn = (URL(urlStr).openConnection() as HttpURLConnection).apply {
            requestMethod = "GET"
            connectTimeout = 10_000
            readTimeout = 12_000
            setRequestProperty("Accept", "application/json")
            setRequestProperty("User-Agent", "KantorKuOffice-Android")
        }
        return try {
            val code = conn.responseCode
            val body = if (code in 200..299) {
                conn.inputStream.bufferedReader(Charsets.UTF_8).use { it.readText() }
            } else {
                null
            }
            Pair(code, body)
        } finally {
            conn.disconnect()
        }
    }

    private fun deriveRawFallbackUrl(apiUrl: String): String? {
        val match = Regex("^https?://api\\.github\\.com/repos/([^/]+)/([^/]+)/releases/latest/?$", RegexOption.IGNORE_CASE)
            .find(apiUrl.trim())
            ?: return null
        val owner = match.groupValues[1]
        val repo = match.groupValues[2]
        return "https://raw.githubusercontent.com/$owner/$repo/main/update.json"
    }

    fun checkForUpdate(
        context: Context,
        manifestUrl: String,
        onComplete: (String) -> Unit
    ) {
        thread(name = "AppUpdateCheck") {
            try {
                val cleanUrl = manifestUrl.trim()
                if (!cleanUrl.startsWith("https://") && !cleanUrl.startsWith("http://")) {
                    onComplete(
                        JSONObject().apply {
                            put("ok", false)
                            put("error", "URL update harus diawali https:// atau http://")
                        }.toString()
                    )
                    return@thread
                }

                var (code, body) = fetchJsonBody(cleanUrl)

                // Automatically fall back to raw.githubusercontent.com/.../update.json on GitHub API rate-limit or error
                if (body == null) {
                    val fallbackUrl = deriveRawFallbackUrl(cleanUrl)
                    if (fallbackUrl != null) {
                        val fb = fetchJsonBody(fallbackUrl)
                        if (fb.second != null) {
                            code = fb.first
                            body = fb.second
                        }
                    }
                }

                if (body == null) {
                    onComplete(
                        JSONObject().apply {
                            put("ok", false)
                            put("error", "Server mengembalikan HTTP $code")
                        }.toString()
                    )
                    return@thread
                }

                val json = JSONObject(body)
                val infoObj = JSONObject(getAppInfoJson(context))
                val currentCode = infoObj.optLong("versionCode", 1L)
                val currentName = infoObj.optString("versionName", "1.4.2")

                var remoteVersionName = json.optString("versionName", "")
                var remoteVersionCode = json.optLong("versionCode", 0L)
                var apkUrl = json.optString("apkUrl", "")
                var changelog = json.optString("changelog", "")

                // Also support GitHub Releases API JSON format automatically
                if (remoteVersionName.isBlank() && json.has("tag_name")) {
                    remoteVersionName = json.optString("tag_name", "").removePrefix("v").removePrefix("V")
                    changelog = json.optString("body", "")
                    val assets = json.optJSONArray("assets")
                    if (assets != null) {
                        for (i in 0 until assets.length()) {
                            val asset = assets.optJSONObject(i) ?: continue
                            val name = asset.optString("name", "")
                            if (name.endsWith(".apk", ignoreCase = true)) {
                                apkUrl = asset.optString("browser_download_url", "")
                                break
                            }
                        }
                    }
                }

                val hasUpdate = when {
                    remoteVersionCode > 0L -> remoteVersionCode > currentCode
                    remoteVersionName.isNotBlank() -> parseSemVerScore(remoteVersionName) > parseSemVerScore(currentName)
                    else -> false
                }

                onComplete(
                    JSONObject().apply {
                        put("ok", true)
                        put("hasUpdate", hasUpdate)
                        put("currentVersionName", currentName)
                        put("currentVersionCode", currentCode)
                        put("remoteVersionName", remoteVersionName.ifBlank { currentName })
                        put("remoteVersionCode", remoteVersionCode)
                        put("apkUrl", apkUrl)
                        put("changelog", changelog)
                    }.toString()
                )
            } catch (e: Exception) {
                onComplete(
                    JSONObject().apply {
                        put("ok", false)
                        put("error", e.message ?: "Gagal menghubungi server pembaruan")
                    }.toString()
                )
            }
        }
    }

    fun downloadAndInstall(
        activity: Activity,
        apkUrl: String,
        onProgress: (Int) -> Unit,
        onComplete: (String) -> Unit
    ) {
        thread(name = "AppUpdateDownload") {
            try {
                val conn = (URL(apkUrl.trim()).openConnection() as HttpURLConnection).apply {
                    instanceFollowRedirects = true
                    connectTimeout = 15_000
                    readTimeout = 30_000
                    setRequestProperty("User-Agent", "KantorKuOffice-Android")
                }

                val code = conn.responseCode
                if (code !in 200..299) {
                    onComplete(
                        JSONObject().apply {
                            put("ok", false)
                            put("error", "Unduhan gagal (HTTP $code)")
                        }.toString()
                    )
                    return@thread
                }

                val totalBytes = conn.contentLengthLong
                val updatesDir = File(activity.cacheDir, "updates").apply { mkdirs() }
                val apkFile = File(updatesDir, "kantorku-update.apk")

                BufferedInputStream(conn.inputStream).use { input ->
                    FileOutputStream(apkFile).use { output ->
                        val buffer = ByteArray(16 * 1024)
                        var downloaded = 0L
                        var lastPct = -1
                        while (true) {
                            val read = input.read(buffer)
                            if (read == -1) break
                            output.write(buffer, 0, read)
                            downloaded += read
                            if (totalBytes > 0) {
                                val pct = ((downloaded * 100L) / totalBytes).toInt().coerceIn(0, 100)
                                if (pct != lastPct) {
                                    lastPct = pct
                                    onProgress(pct)
                                }
                            }
                        }
                        output.flush()
                    }
                }
                conn.disconnect()
                onProgress(100)

                val launched = triggerApkInstall(activity, apkFile)
                onComplete(
                    JSONObject().apply {
                        put("ok", launched.first)
                        put("needsPermission", launched.second)
                        put("message", launched.third)
                    }.toString()
                )
            } catch (e: Exception) {
                onComplete(
                    JSONObject().apply {
                        put("ok", false)
                        put("error", e.message ?: "Gagal mengunduh APK pembaruan")
                    }.toString()
                )
            }
        }
    }

    fun installFromLocalUri(activity: Activity, uri: Uri): String {
        return try {
            val updatesDir = File(activity.cacheDir, "updates").apply { mkdirs() }
            val apkFile = File(updatesDir, "local-update.apk")
            activity.contentResolver.openInputStream(uri)?.use { input ->
                FileOutputStream(apkFile).use { output ->
                    input.copyTo(output)
                }
            } ?: return JSONObject().apply {
                put("ok", false)
                put("error", "Tidak dapat membaca file APK")
            }.toString()

            val launched = triggerApkInstall(activity, apkFile)
            JSONObject().apply {
                put("ok", launched.first)
                put("needsPermission", launched.second)
                put("message", launched.third)
            }.toString()
        } catch (e: Exception) {
            JSONObject().apply {
                put("ok", false)
                put("error", e.message ?: "Gagal memasang file APK")
            }.toString()
        }
    }

    private fun triggerApkInstall(activity: Activity, apkFile: File): Triple<Boolean, Boolean, String> {
        if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.O && !activity.packageManager.canRequestPackageInstalls()) {
            activity.runOnUiThread {
                val settingsIntent = Intent(
                    Settings.ACTION_MANAGE_UNKNOWN_APP_SOURCES,
                    Uri.parse("package:${activity.packageName}")
                ).addFlags(Intent.FLAG_ACTIVITY_NEW_TASK)
                activity.startActivity(settingsIntent)
            }
            return Triple(
                false,
                true,
                "Aktifkan izin 'Instal aplikasi tidak dikenal' untuk KantorKu Office, lalu ketuk Instal lagi."
            )
        }

        val apkUri = FileProvider.getUriForFile(
            activity,
            "${activity.packageName}.fileprovider",
            apkFile
        )
        activity.runOnUiThread {
            val installIntent = Intent(Intent.ACTION_VIEW).apply {
                setDataAndType(apkUri, "application/vnd.android.package-archive")
                addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION)
                addFlags(Intent.FLAG_ACTIVITY_NEW_TASK)
            }
            activity.startActivity(installIntent)
        }
        return Triple(true, false, "Installer Android dibuka")
    }
}
