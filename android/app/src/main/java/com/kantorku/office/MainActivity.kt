package com.kantorku.office

import android.annotation.SuppressLint
import android.app.Activity
import android.content.Context
import android.content.Intent
import android.graphics.Color
import android.net.Uri
import android.os.Bundle
import android.print.PrintAttributes
import android.print.PrintManager
import android.provider.OpenableColumns
import android.util.Base64
import android.view.Gravity
import android.view.View
import android.view.ViewGroup
import android.webkit.ValueCallback
import android.webkit.WebChromeClient
import android.webkit.WebResourceRequest
import android.webkit.WebResourceResponse
import android.webkit.WebSettings
import android.webkit.WebView
import android.webkit.WebViewClient
import android.widget.FrameLayout
import androidx.activity.OnBackPressedCallback
import androidx.activity.result.contract.ActivityResultContracts
import androidx.appcompat.app.AppCompatActivity
import androidx.core.view.ViewCompat
import androidx.core.view.WindowCompat
import androidx.core.view.WindowInsetsCompat
import androidx.core.view.WindowInsetsControllerCompat
import androidx.webkit.WebViewAssetLoader
import org.json.JSONObject
import kotlin.math.max

class MainActivity : AppCompatActivity() {

    private lateinit var webView: WebView
    private lateinit var rootContainer: FrameLayout
    private lateinit var statusBarScrim: View
    private lateinit var navBarScrim: View
    private lateinit var fileStore: LocalFileStore

    private var pendingPickRequestId: String? = null
    private var pendingApkRequestId: String? = null
    private var pendingSaveRequestId: String? = null
    private var pendingSaveBase64: String? = null
    private var pendingSaveName: String? = null
    private var webFileChooserCallback: ValueCallback<Array<Uri>>? = null
    private var pendingIntentFileJson: String? = null
    private var pageReady: Boolean = false

    private val openDocumentLauncher =
        registerForActivityResult(ActivityResultContracts.StartActivityForResult()) { result ->
            val reqId = pendingPickRequestId ?: return@registerForActivityResult
            pendingPickRequestId = null

            val uri = if (result.resultCode == Activity.RESULT_OK) result.data?.data else null
            if (uri == null) {
                deliverJsCallback(reqId, "null")
                return@registerForActivityResult
            }

            try {
                val flags = result.data?.flags ?: 0
                val takeFlags =
                    flags and (Intent.FLAG_GRANT_READ_URI_PERMISSION or Intent.FLAG_GRANT_WRITE_URI_PERMISSION)
                if (takeFlags != 0) {
                    try {
                        contentResolver.takePersistableUriPermission(uri, takeFlags)
                    } catch (_: Exception) {
                        // Some providers do not support persistable permissions
                    }
                }
                val payload = readUriToPayloadJson(uri)
                deliverJsCallback(reqId, payload ?: "null")
            } catch (_: Exception) {
                deliverJsCallback(reqId, "null")
            }
        }

    private val createDocumentLauncher =
        registerForActivityResult(ActivityResultContracts.StartActivityForResult()) { result ->
            val reqId = pendingSaveRequestId ?: return@registerForActivityResult
            val b64 = pendingSaveBase64
            val fallbackName = pendingSaveName ?: "Dokumen"
            pendingSaveRequestId = null
            pendingSaveBase64 = null
            pendingSaveName = null

            val uri = if (result.resultCode == Activity.RESULT_OK) result.data?.data else null
            if (uri == null || b64 == null) {
                deliverJsCallback(reqId, "null")
                return@registerForActivityResult
            }

            try {
                val bytes = Base64.decode(b64, Base64.DEFAULT)
                contentResolver.openOutputStream(uri, "wt")?.use { out ->
                    out.write(bytes)
                    out.flush()
                }
                val resolvedName = queryDisplayName(uri) ?: fallbackName
                val json = JSONObject().apply {
                    put("uri", uri.toString())
                    put("name", resolvedName)
                }.toString()
                deliverJsCallback(reqId, json)
            } catch (_: Exception) {
                deliverJsCallback(reqId, "null")
            }
        }

    private val webFileChooserLauncher =
        registerForActivityResult(ActivityResultContracts.StartActivityForResult()) { result ->
            val callback = webFileChooserCallback
            webFileChooserCallback = null
            if (callback == null) return@registerForActivityResult

            val uris = WebChromeClient.FileChooserParams.parseResult(result.resultCode, result.data)
            callback.onReceiveValue(uris)
        }

    private val localApkPickerLauncher =
        registerForActivityResult(ActivityResultContracts.StartActivityForResult()) { result ->
            val reqId = pendingApkRequestId ?: return@registerForActivityResult
            pendingApkRequestId = null
            val uri = if (result.resultCode == Activity.RESULT_OK) result.data?.data else null
            if (uri == null) {
                deliverJsCallback(reqId, "{\"ok\":false,\"cancelled\":true}")
                return@registerForActivityResult
            }
            val res = AppUpdater.installFromLocalUri(this, uri)
            deliverJsCallback(reqId, res)
        }

    @SuppressLint("SetJavaScriptEnabled")
    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)

        // Handle edge-to-edge explicitly across Android 7..16 (including Android 15 Poco/HyperOS)
        WindowCompat.setDecorFitsSystemWindows(window, false)
        val insetsController = WindowInsetsControllerCompat(window, window.decorView)
        insetsController.isAppearanceLightStatusBars = false
        insetsController.isAppearanceLightNavigationBars = true

        fileStore = LocalFileStore(this)
        handleIncomingIntent(intent, deliverImmediately = false)

        val assetLoader = WebViewAssetLoader.Builder()
            .addPathHandler("/assets/", WebViewAssetLoader.AssetsPathHandler(this))
            .build()

        webView = WebView(this).apply {
            layoutParams = FrameLayout.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT,
                ViewGroup.LayoutParams.MATCH_PARENT
            )
            settings.javaScriptEnabled = true
            settings.domStorageEnabled = true
            settings.allowFileAccess = false
            settings.allowContentAccess = true
            settings.useWideViewPort = true
            settings.loadWithOverviewMode = true
            settings.builtInZoomControls = false
            settings.displayZoomControls = false
            settings.mixedContentMode = WebSettings.MIXED_CONTENT_NEVER_ALLOW

            addJavascriptInterface(OfficeBridge(this@MainActivity, fileStore), "AndroidOffice")

            webViewClient = object : WebViewClient() {
                override fun shouldInterceptRequest(
                    view: WebView,
                    request: WebResourceRequest
                ): WebResourceResponse? {
                    return assetLoader.shouldInterceptRequest(request.url)
                }

                override fun shouldOverrideUrlLoading(
                    view: WebView?,
                    request: WebResourceRequest?
                ): Boolean {
                    val uri = request?.url ?: return false
                    if (uri.host != "appassets.androidplatform.net" &&
                        (uri.scheme == "http" || uri.scheme == "https")
                    ) {
                        return try {
                            startActivity(Intent(Intent.ACTION_VIEW, uri))
                            true
                        } catch (_: Exception) {
                            false
                        }
                    }
                    return false
                }

                override fun onPageFinished(view: WebView?, url: String?) {
                    super.onPageFinished(view, url)
                    pageReady = true
                }
            }

            webChromeClient = object : WebChromeClient() {
                override fun onShowFileChooser(
                    webView: WebView?,
                    filePathCallback: ValueCallback<Array<Uri>>?,
                    fileChooserParams: FileChooserParams?
                ): Boolean {
                    webFileChooserCallback?.onReceiveValue(null)
                    webFileChooserCallback = filePathCallback
                    return try {
                        val chooserIntent = fileChooserParams?.createIntent() ?: Intent(Intent.ACTION_GET_CONTENT).apply {
                            type = "*/*"
                            addCategory(Intent.CATEGORY_OPENABLE)
                        }
                        webFileChooserLauncher.launch(chooserIntent)
                        true
                    } catch (_: Exception) {
                        webFileChooserCallback = null
                        false
                    }
                }
            }
        }

        statusBarScrim = View(this).apply {
            setBackgroundColor(Color.parseColor("#0F172A"))
            layoutParams = FrameLayout.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT,
                0,
                Gravity.TOP
            )
        }

        navBarScrim = View(this).apply {
            setBackgroundColor(Color.parseColor("#F8FAFC"))
            layoutParams = FrameLayout.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT,
                0,
                Gravity.BOTTOM
            )
        }

        rootContainer = FrameLayout(this).apply {
            setBackgroundColor(Color.parseColor("#0F172A"))
            addView(webView)
            addView(statusBarScrim)
            addView(navBarScrim)
        }

        ViewCompat.setOnApplyWindowInsetsListener(rootContainer) { _, windowInsets ->
            val sysBars = windowInsets.getInsets(WindowInsetsCompat.Type.systemBars())
            val cutout = windowInsets.getInsets(WindowInsetsCompat.Type.displayCutout())
            val ime = windowInsets.getInsets(WindowInsetsCompat.Type.ime())

            val topInset = max(sysBars.top, cutout.top)
            val leftInset = max(sysBars.left, cutout.left)
            val rightInset = max(sysBars.right, cutout.right)
            val bottomInset = max(sysBars.bottom, ime.bottom)

            // Position WebView cleanly inside safe system bounds (never behind notch/status bar or keyboard)
            val webParams = webView.layoutParams as FrameLayout.LayoutParams
            webParams.setMargins(leftInset, topInset, rightInset, bottomInset)
            webView.layoutParams = webParams

            // Size colored scrims for status bar and navigation bar
            val topParams = statusBarScrim.layoutParams as FrameLayout.LayoutParams
            topParams.height = topInset
            statusBarScrim.layoutParams = topParams

            val bottomParams = navBarScrim.layoutParams as FrameLayout.LayoutParams
            bottomParams.height = if (ime.bottom > sysBars.bottom) 0 else sysBars.bottom
            navBarScrim.layoutParams = bottomParams

            WindowInsetsCompat.CONSUMED
        }

        setContentView(rootContainer)
        ViewCompat.requestApplyInsets(rootContainer)
        webView.loadUrl("https://appassets.androidplatform.net/assets/www/index.html")

        onBackPressedDispatcher.addCallback(this, object : OnBackPressedCallback(true) {
            override fun handleOnBackPressed() {
                webView.evaluateJavascript(
                    "(function(){ return window.__onAndroidBackPress ? window.__onAndroidBackPress() : false; })()"
                ) { result ->
                    if (result != "true") {
                        isEnabled = false
                        onBackPressedDispatcher.onBackPressed()
                        isEnabled = true
                    }
                }
            }
        })
    }

    fun updateSystemBarColors(statusHex: String, navHex: String, lightNavIcons: Boolean) {
        try {
            val statusColor = Color.parseColor(statusHex)
            val navColor = Color.parseColor(navHex)
            statusBarScrim.setBackgroundColor(statusColor)
            rootContainer.setBackgroundColor(statusColor)
            navBarScrim.setBackgroundColor(navColor)
            val controller = WindowInsetsControllerCompat(window, window.decorView)
            controller.isAppearanceLightStatusBars = false
            controller.isAppearanceLightNavigationBars = lightNavIcons
        } catch (_: Exception) {
            // ignore invalid hex
        }
    }

    override fun onNewIntent(intent: Intent) {
        super.onNewIntent(intent)
        setIntent(intent)
        handleIncomingIntent(intent, deliverImmediately = pageReady)
    }

    private fun handleIncomingIntent(intent: Intent?, deliverImmediately: Boolean) {
        if (intent?.action != Intent.ACTION_VIEW) return
        val uri = intent.data ?: return
        val payload = readUriToPayloadJson(uri) ?: return

        if (deliverImmediately) {
            val quoted = JSONObject.quote(payload)
            webView.post {
                webView.evaluateJavascript(
                    "window.__onAndroidIntentFile && window.__onAndroidIntentFile($quoted);",
                    null
                )
            }
        } else {
            pendingIntentFileJson = payload
        }
    }

    @Synchronized
    fun consumePendingIntentJson(): String {
        val value = pendingIntentFileJson ?: ""
        pendingIntentFileJson = null
        return value
    }

    fun launchSystemFilePicker(requestId: String) {
        pendingPickRequestId = requestId
        val intent = Intent(Intent.ACTION_OPEN_DOCUMENT).apply {
            addCategory(Intent.CATEGORY_OPENABLE)
            type = "*/*"
            putExtra(
                Intent.EXTRA_MIME_TYPES,
                arrayOf(
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    "application/msword",
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    "application/vnd.ms-excel",
                    "text/csv",
                    "text/comma-separated-values",
                    "text/plain",
                    "application/vnd.openxmlformats-officedocument.presentationml.presentation",
                    "application/vnd.ms-powerpoint",
                    "application/octet-stream"
                )
            )
            addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION)
            addFlags(Intent.FLAG_GRANT_WRITE_URI_PERMISSION)
            addFlags(Intent.FLAG_GRANT_PERSISTABLE_URI_PERMISSION)
        }
        openDocumentLauncher.launch(intent)
    }

    fun launchSystemSaveAs(requestId: String, suggestedName: String, mimeType: String, base64: String) {
        pendingSaveRequestId = requestId
        pendingSaveBase64 = base64
        pendingSaveName = suggestedName
        val intent = Intent(Intent.ACTION_CREATE_DOCUMENT).apply {
            addCategory(Intent.CATEGORY_OPENABLE)
            type = mimeType.ifBlank { "application/octet-stream" }
            putExtra(Intent.EXTRA_TITLE, suggestedName)
        }
        createDocumentLauncher.launch(intent)
    }

    fun launchLocalApkPicker(requestId: String) {
        pendingApkRequestId = requestId
        val intent = Intent(Intent.ACTION_OPEN_DOCUMENT).apply {
            addCategory(Intent.CATEGORY_OPENABLE)
            type = "application/vnd.android.package-archive"
            addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION)
        }
        localApkPickerLauncher.launch(intent)
    }

    fun deliverJsCallbackFromOutside(requestId: String, payloadJson: String) {
        deliverJsCallback(requestId, payloadJson)
    }

    fun deliverUpdateProgress(percent: Int) {
        webView.post {
            webView.evaluateJavascript(
                "window.__onAndroidUpdateProgress && window.__onAndroidUpdateProgress($percent);",
                null
            )
        }
    }

    fun printWebView(jobName: String) {
        val printManager = getSystemService(Context.PRINT_SERVICE) as? PrintManager ?: return
        val printAdapter = webView.createPrintDocumentAdapter(jobName)
        printManager.print(jobName, printAdapter, PrintAttributes.Builder().build())
    }

    private fun deliverJsCallback(requestId: String, payloadJson: String) {
        val quotedId = JSONObject.quote(requestId)
        val quotedPayload = JSONObject.quote(payloadJson)
        webView.post {
            webView.evaluateJavascript(
                "window.__onAndroidCallback && window.__onAndroidCallback($quotedId, $quotedPayload);",
                null
            )
        }
    }

    private fun readUriToPayloadJson(uri: Uri): String? {
        return try {
            val bytes = contentResolver.openInputStream(uri)?.use { it.readBytes() } ?: return null
            val name = queryDisplayName(uri) ?: uri.lastPathSegment ?: "Dokumen"
            val mime = contentResolver.getType(uri) ?: ""
            val b64 = Base64.encodeToString(bytes, Base64.NO_WRAP)
            JSONObject().apply {
                put("name", name)
                put("mimeType", mime)
                put("uri", uri.toString())
                put("base64", b64)
            }.toString()
        } catch (_: Exception) {
            null
        }
    }

    private fun queryDisplayName(uri: Uri): String? {
        return try {
            contentResolver.query(uri, arrayOf(OpenableColumns.DISPLAY_NAME), null, null, null)?.use { cursor ->
                if (cursor.moveToFirst()) {
                    val idx = cursor.getColumnIndex(OpenableColumns.DISPLAY_NAME)
                    if (idx >= 0) cursor.getString(idx) else null
                } else null
            }
        } catch (_: Exception) {
            null
        }
    }
}
