package com.curtis.excel

import android.annotation.SuppressLint
import android.app.Activity
import android.content.Context
import android.content.Intent
import android.net.Uri
import android.os.Bundle
import android.print.PrintAttributes
import android.print.PrintManager
import android.provider.OpenableColumns
import android.util.Base64
import android.webkit.JavascriptInterface
import android.webkit.ValueCallback
import android.webkit.WebChromeClient
import android.webkit.WebResourceRequest
import android.webkit.WebResourceResponse
import android.webkit.WebSettings
import android.webkit.WebView
import android.webkit.WebViewClient
import android.widget.Toast
import androidx.activity.OnBackPressedCallback
import androidx.activity.result.contract.ActivityResultContracts
import androidx.appcompat.app.AppCompatActivity
import androidx.webkit.WebViewAssetLoader
import java.io.File

class MainActivity : AppCompatActivity() {

    private lateinit var webView: WebView

    @Volatile
    private var pendingImportBase64: String = ""

    @Volatile
    private var pendingImportFileName: String = ""

    @Volatile
    private var pendingExportBytes: ByteArray? = null

    private var fileChooserCallback: ValueCallback<Array<Uri>>? = null

    private val openDocumentLauncher = registerForActivityResult(
        ActivityResultContracts.OpenDocument()
    ) { uri: Uri? ->
        if (uri == null) return@registerForActivityResult
        try {
            val name = queryDisplayName(uri) ?: "통합문서.xlsx"
            val bytes = contentResolver.openInputStream(uri)?.use { it.readBytes() }
            if (bytes != null) {
                pendingImportFileName = name
                pendingImportBase64 = Base64.encodeToString(bytes, Base64.NO_WRAP)
                webView.evaluateJavascript("window.onNativeFileReady && window.onNativeFileReady();", null)
            }
        } catch (e: Exception) {
            Toast.makeText(this, "파일 열기 실패: ${e.localizedMessage}", Toast.LENGTH_LONG).show()
        }
    }

    private val saveDocumentLauncher = registerForActivityResult(
        ActivityResultContracts.StartActivityForResult()
    ) { result ->
        if (result.resultCode == Activity.RESULT_OK) {
            val uri = result.data?.data
            val bytes = pendingExportBytes
            if (uri != null && bytes != null) {
                try {
                    contentResolver.openOutputStream(uri)?.use { os ->
                        os.write(bytes)
                        os.flush()
                    }
                    val savedName = queryDisplayName(uri) ?: "통합문서.xlsx"
                    val escaped = savedName.replace("\\", "\\\\").replace("'", "\\'")
                    webView.evaluateJavascript(
                        "window.onNativeSaveSuccess && window.onNativeSaveSuccess('$escaped');",
                        null
                    )
                    Toast.makeText(this, "저장 완료: $savedName", Toast.LENGTH_SHORT).show()
                } catch (e: Exception) {
                    Toast.makeText(this, "저장 실패: ${e.localizedMessage}", Toast.LENGTH_LONG).show()
                }
            }
        }
        pendingExportBytes = null
    }

    private val webFileChooserLauncher = registerForActivityResult(
        ActivityResultContracts.StartActivityForResult()
    ) { result ->
        val callback = fileChooserCallback
        fileChooserCallback = null
        if (result.resultCode == Activity.RESULT_OK && result.data?.data != null) {
            callback?.onReceiveValue(arrayOf(result.data!!.data!!))
        } else {
            callback?.onReceiveValue(null)
        }
    }

    @SuppressLint("SetJavaScriptEnabled")
    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)

        webView = WebView(this)
        setContentView(webView)

        val assetLoader = WebViewAssetLoader.Builder()
            .setDomain("appassets.androidplatform.net")
            .addPathHandler("/assets/", WebViewAssetLoader.AssetsPathHandler(this))
            .build()

        webView.settings.apply {
            javaScriptEnabled = true
            domStorageEnabled = true
            databaseEnabled = true
            allowFileAccess = false
            allowContentAccess = true
            useWideViewPort = true
            loadWithOverviewMode = true
            builtInZoomControls = false
            displayZoomControls = false
            textZoom = 100
            cacheMode = WebSettings.LOAD_DEFAULT
            mixedContentMode = WebSettings.MIXED_CONTENT_COMPATIBILITY_MODE
        }

        webView.webViewClient = object : WebViewClient() {
            override fun shouldInterceptRequest(
                view: WebView,
                request: WebResourceRequest
            ): WebResourceResponse? {
                return assetLoader.shouldInterceptRequest(request.url)
            }
        }

        webView.webChromeClient = object : WebChromeClient() {
            override fun onShowFileChooser(
                webView: WebView?,
                filePathCallback: ValueCallback<Array<Uri>>?,
                fileChooserParams: FileChooserParams?
            ): Boolean {
                fileChooserCallback?.onReceiveValue(null)
                fileChooserCallback = filePathCallback
                return try {
                    val intent = fileChooserParams?.createIntent() ?: Intent(Intent.ACTION_GET_CONTENT).apply {
                        addCategory(Intent.CATEGORY_OPENABLE)
                        type = "*/*"
                    }
                    webFileChooserLauncher.launch(intent)
                    true
                } catch (e: Exception) {
                    fileChooserCallback = null
                    false
                }
            }
        }

        webView.addJavascriptInterface(CurtisExcelBridge(), "AndroidBridge")
        webView.loadUrl("https://appassets.androidplatform.net/assets/index.html")

        onBackPressedDispatcher.addCallback(this, object : OnBackPressedCallback(true) {
            override fun handleOnBackPressed() {
                webView.evaluateJavascript(
                    "(window.handleHardwareBack && window.handleHardwareBack()) ? 'HANDLED' : 'EXIT'"
                ) { res ->
                    if (res != null && res.contains("HANDLED")) {
                        // Modal / Page break preview / Backstage closed
                    } else {
                        isEnabled = false
                        onBackPressedDispatcher.onBackPressed()
                    }
                }
            }
        })
    }

    override fun onWindowFocusChanged(hasFocus: Boolean) {
        super.onWindowFocusChanged(hasFocus)
        if (hasFocus && ::webView.isInitialized) {
            webView.evaluateJavascript("window.onAfterPrintDialog && window.onAfterPrintDialog();", null)
        }
    }

    private fun queryDisplayName(uri: Uri): String? {
        return try {
            contentResolver.query(uri, arrayOf(OpenableColumns.DISPLAY_NAME), null, null, null)
                ?.use { cursor ->
                    if (cursor.moveToFirst()) cursor.getString(0) else null
                }
        } catch (_: Exception) {
            null
        }
    }

    inner class CurtisExcelBridge {

        @JavascriptInterface
        fun requestOpenFile() {
            runOnUiThread {
                openDocumentLauncher.launch(
                    arrayOf(
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        "application/vnd.ms-excel",
                        "text/csv",
                        "text/comma-separated-values",
                        "*/*"
                    )
                )
            }
        }

        @JavascriptInterface
        fun consumeImportedBase64(): String {
            val data = pendingImportBase64
            pendingImportBase64 = ""
            return data
        }

        @JavascriptInterface
        fun consumeImportedFileName(): String {
            return pendingImportFileName
        }

        @JavascriptInterface
        fun saveBase64File(fileName: String, mimeType: String, base64Data: String) {
            try {
                pendingExportBytes = Base64.decode(base64Data, Base64.DEFAULT)
                runOnUiThread {
                    val intent = Intent(Intent.ACTION_CREATE_DOCUMENT).apply {
                        addCategory(Intent.CATEGORY_OPENABLE)
                        type = mimeType
                        putExtra(Intent.EXTRA_TITLE, fileName)
                    }
                    saveDocumentLauncher.launch(intent)
                }
            } catch (e: Exception) {
                runOnUiThread {
                    Toast.makeText(this@MainActivity, "파일 생성 오류: ${e.localizedMessage}", Toast.LENGTH_LONG).show()
                }
            }
        }

        @JavascriptInterface
        fun saveAutosaveJson(json: String) {
            try {
                File(filesDir, "curtis_excel_autosave.json").writeText(json, Charsets.UTF_8)
            } catch (_: Exception) {
            }
        }

        @JavascriptInterface
        fun loadAutosaveJson(): String {
            return try {
                val f = File(filesDir, "curtis_excel_autosave.json")
                if (f.exists()) f.readText(Charsets.UTF_8) else ""
            } catch (_: Exception) {
                ""
            }
        }

        @JavascriptInterface
        fun printCurrentDocument(jobName: String, landscape: Boolean) {
            runOnUiThread {
                try {
                    val printManager = getSystemService(Context.PRINT_SERVICE) as PrintManager
                    val adapter = webView.createPrintDocumentAdapter(jobName)
                    val mediaSize = if (landscape) {
                        PrintAttributes.MediaSize.ISO_A4.asLandscape()
                    } else {
                        PrintAttributes.MediaSize.ISO_A4.asPortrait()
                    }
                    val attrs = PrintAttributes.Builder()
                        .setMediaSize(mediaSize)
                        .setMinMargins(PrintAttributes.Margins.NO_MARGINS)
                        .build()
                    printManager.print(jobName, adapter, attrs)
                } catch (e: Exception) {
                    Toast.makeText(this@MainActivity, "인쇄/PDF 호출 실패: ${e.localizedMessage}", Toast.LENGTH_LONG).show()
                }
            }
        }

        @JavascriptInterface
        fun showToast(msg: String) {
            runOnUiThread {
                Toast.makeText(this@MainActivity, msg, Toast.LENGTH_SHORT).show()
            }
        }
    }
}
