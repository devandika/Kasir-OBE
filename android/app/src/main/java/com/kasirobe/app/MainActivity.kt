package com.kasirobe.app

import android.Manifest
import android.annotation.SuppressLint
import android.app.Activity
import android.content.Context
import android.content.Intent
import android.content.pm.ActivityInfo
import android.content.pm.PackageManager
import android.graphics.Color
import android.net.Uri
import android.os.Bundle
import android.provider.MediaStore
import android.view.ViewGroup
import android.webkit.ValueCallback
import android.webkit.WebChromeClient
import android.webkit.WebResourceRequest
import android.webkit.WebResourceResponse
import android.webkit.WebSettings
import android.webkit.WebView
import android.webkit.WebViewClient
import android.widget.FrameLayout
import android.widget.Toast
import androidx.activity.OnBackPressedCallback
import androidx.activity.result.contract.ActivityResultContracts
import androidx.appcompat.app.AppCompatActivity
import androidx.core.content.ContextCompat
import androidx.core.content.FileProvider
import androidx.core.view.ViewCompat
import androidx.core.view.WindowCompat
import androidx.core.view.WindowInsetsCompat
import androidx.core.view.updatePadding
import androidx.webkit.WebViewAssetLoader
import java.io.File
import java.io.FileInputStream
import java.net.HttpURLConnection
import java.net.URL
import java.text.SimpleDateFormat
import java.util.Date
import java.util.Locale
import java.util.concurrent.Executors
import java.util.concurrent.atomic.AtomicBoolean

class MainActivity : AppCompatActivity() {

    companion object {
        private const val OTA_BASE_URL = "https://aplikasi-kasir-geprek.vercel.app"
        private const val OTA_PREFS = "kasir_obe_ota_prefs"
        private const val KEY_OTA_VERSION = "ota_web_version"
        private const val KEY_APK_CODE = "ota_apk_version_code"
        private const val OTA_CHECK_INTERVAL_MS = 5 * 60 * 1000L
        private val OTA_FILES = listOf("index.html", "dashboard.html")
        private val CACHE_NAME_REGEX = Regex("""CACHE_NAME\s*=\s*["']([^"']+)["']""")
    }

    private lateinit var webView: WebView
    private lateinit var otaDir: File
    private val otaExecutor = Executors.newSingleThreadExecutor()
    private val otaRunning = AtomicBoolean(false)
    private var lastOtaCheckAt: Long = 0L
    private var filePathCallback: ValueCallback<Array<Uri>>? = null
    private var pendingCameraUri: Uri? = null
    private var pendingFileChooserParams: WebChromeClient.FileChooserParams? = null
    private var lastBackPressedAt: Long = 0L

    private val fileChooserLauncher = registerForActivityResult(
        ActivityResultContracts.StartActivityForResult()
    ) { result ->
        val callback = filePathCallback
        filePathCallback = null

        if (callback == null) return@registerForActivityResult

        val uris: Array<Uri>? = when {
            result.resultCode != Activity.RESULT_OK -> null
            result.data?.data != null -> arrayOf(result.data!!.data!!)
            result.data?.clipData != null -> {
                val clip = result.data!!.clipData!!
                Array(clip.itemCount) { idx -> clip.getItemAt(idx).uri }
            }
            pendingCameraUri != null -> arrayOf(pendingCameraUri!!)
            else -> null
        }

        pendingCameraUri = null
        callback.onReceiveValue(uris)
    }

    private val cameraPermissionLauncher = registerForActivityResult(
        ActivityResultContracts.RequestPermission()
    ) { granted ->
        val params = pendingFileChooserParams
        pendingFileChooserParams = null
        launchFileChooserIntent(includeCamera = granted, params = params)
    }

    @SuppressLint("SetJavaScriptEnabled")
    override fun onCreate(savedInstanceState: Bundle?) {
        super.onCreate(savedInstanceState)

        WindowCompat.setDecorFitsSystemWindows(window, false)
        val insetsController = WindowCompat.getInsetsController(window, window.decorView)
        insetsController.isAppearanceLightStatusBars = false
        insetsController.isAppearanceLightNavigationBars = false

        val root = FrameLayout(this).apply {
            setBackgroundColor(Color.parseColor("#18181B"))
            layoutParams = ViewGroup.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT,
                ViewGroup.LayoutParams.MATCH_PARENT
            )
        }

        webView = WebView(this).apply {
            setBackgroundColor(Color.parseColor("#18181B"))
            layoutParams = FrameLayout.LayoutParams(
                FrameLayout.LayoutParams.MATCH_PARENT,
                FrameLayout.LayoutParams.MATCH_PARENT
            )
        }
        root.addView(webView)
        setContentView(root)

        ViewCompat.setOnApplyWindowInsetsListener(root) { view, windowInsets ->
            val bars = windowInsets.getInsets(
                WindowInsetsCompat.Type.systemBars() or WindowInsetsCompat.Type.ime()
            )
            view.updatePadding(
                left = bars.left,
                top = bars.top,
                right = bars.right,
                bottom = bars.bottom
            )
            windowInsets
        }

        otaDir = prepareOtaDirectory()
        val fallbackAssetsHandler = WebViewAssetLoader.AssetsPathHandler(this)
        val otaPathHandler = WebViewAssetLoader.PathHandler { path ->
            if (path.startsWith("www/")) {
                val fileName = path.removePrefix("www/")
                if (fileName in OTA_FILES) {
                    val otaFile = File(otaDir, fileName)
                    if (otaFile.exists() && otaFile.length() > 5000L) {
                        try {
                            return@PathHandler WebResourceResponse(
                                "text/html",
                                "UTF-8",
                                FileInputStream(otaFile)
                            )
                        } catch (_: Exception) {
                            // Fallback ke aset bawaan APK jika pembacaan OTA gagal
                        }
                    }
                }
            }
            fallbackAssetsHandler.handle(path)
        }

        val assetLoader = WebViewAssetLoader.Builder()
            .addPathHandler("/assets/", otaPathHandler)
            .build()

        webView.settings.apply {
            javaScriptEnabled = true
            domStorageEnabled = true
            databaseEnabled = true
            allowFileAccess = true
            allowContentAccess = true
            mediaPlaybackRequiresUserGesture = false
            cacheMode = WebSettings.LOAD_DEFAULT
            mixedContentMode = WebSettings.MIXED_CONTENT_COMPATIBILITY_MODE
            userAgentString = "$userAgentString KasirOBE-APK/${BuildConfig.VERSION_NAME}"
        }

        webView.webViewClient = object : WebViewClient() {
            override fun shouldInterceptRequest(
                view: WebView,
                request: WebResourceRequest
            ): WebResourceResponse? {
                return assetLoader.shouldInterceptRequest(request.url)
            }

            override fun shouldOverrideUrlLoading(
                view: WebView,
                request: WebResourceRequest
            ): Boolean {
                val url = request.url
                if (url.host == "appassets.androidplatform.net") {
                    return false
                }
                return try {
                    startActivity(Intent(Intent.ACTION_VIEW, url))
                    true
                } catch (_: Exception) {
                    false
                }
            }

            override fun onPageFinished(view: WebView, url: String?) {
                super.onPageFinished(view, url)
                updateOrientationForUrl(url)
                val safeVer = BuildConfig.VERSION_NAME.replace("\"", "")
                view.evaluateJavascript(
                    "window.__KASIR_APK__ = true; window.__KASIR_APK_VERSION__ = \"$safeVer\"; if (window.checkApkUpdateIfOnline) window.checkApkUpdateIfOnline();",
                    null
                )
            }

            override fun doUpdateVisitedHistory(view: WebView, url: String?, isReload: Boolean) {
                super.doUpdateVisitedHistory(view, url, isReload)
                updateOrientationForUrl(url)
            }
        }

        webView.webChromeClient = object : WebChromeClient() {
            override fun onShowFileChooser(
                webView: WebView,
                filePathCallback: ValueCallback<Array<Uri>>,
                fileChooserParams: FileChooserParams
            ): Boolean {
                this@MainActivity.filePathCallback?.onReceiveValue(null)
                this@MainActivity.filePathCallback = filePathCallback

                val hasCameraPerm = ContextCompat.checkSelfPermission(
                    this@MainActivity,
                    Manifest.permission.CAMERA
                ) == PackageManager.PERMISSION_GRANTED

                val hasCameraHardware = packageManager.hasSystemFeature(
                    PackageManager.FEATURE_CAMERA_ANY
                )

                if (hasCameraHardware && !hasCameraPerm) {
                    pendingFileChooserParams = fileChooserParams
                    cameraPermissionLauncher.launch(Manifest.permission.CAMERA)
                } else {
                    launchFileChooserIntent(
                        includeCamera = hasCameraHardware && hasCameraPerm,
                        params = fileChooserParams
                    )
                }
                return true
            }
        }

        onBackPressedDispatcher.addCallback(this, object : OnBackPressedCallback(true) {
            override fun handleOnBackPressed() {
                if (webView.canGoBack()) {
                    webView.goBack()
                    return
                }
                val now = System.currentTimeMillis()
                if (now - lastBackPressedAt < 2000L) {
                    finish()
                } else {
                    lastBackPressedAt = now
                    Toast.makeText(
                        this@MainActivity,
                        "Tekan sekali lagi untuk keluar",
                        Toast.LENGTH_SHORT
                    ).show()
                }
            }
        })

        if (savedInstanceState != null) {
            webView.restoreState(savedInstanceState)
        } else {
            webView.loadUrl("https://appassets.androidplatform.net/assets/www/index.html")
        }

        checkAndApplyOtaUpdate(force = true)
    }

    override fun onResume() {
        super.onResume()
        checkAndApplyOtaUpdate(force = false)
    }

    private fun prepareOtaDirectory(): File {
        val dir = File(filesDir, "www_ota")
        val prefs = getSharedPreferences(OTA_PREFS, Context.MODE_PRIVATE)
        val savedApkCode = prefs.getInt(KEY_APK_CODE, -1)
        if (savedApkCode != BuildConfig.VERSION_CODE) {
            // Reset OTA cache lama saat user menginstall APK native versi lebih baru
            if (dir.exists()) {
                dir.listFiles()?.forEach { it.delete() }
            }
            prefs.edit()
                .remove(KEY_OTA_VERSION)
                .putInt(KEY_APK_CODE, BuildConfig.VERSION_CODE)
                .apply()
        }
        if (!dir.exists()) dir.mkdirs()
        return dir
    }

    private fun checkAndApplyOtaUpdate(force: Boolean) {
        val now = System.currentTimeMillis()
        if (!force && (now - lastOtaCheckAt) < OTA_CHECK_INTERVAL_MS) return
        if (!otaRunning.compareAndSet(false, true)) return
        lastOtaCheckAt = now

        otaExecutor.execute {
            val tmpFiles = mutableListOf<Pair<File, File>>()
            try {
                val swText = downloadText("$OTA_BASE_URL/sw.js?t=${System.currentTimeMillis()}") ?: return@execute
                val remoteVersion = CACHE_NAME_REGEX.find(swText)?.groupValues?.getOrNull(1)?.trim() ?: return@execute
                if (remoteVersion.isBlank()) return@execute

                val prefs = getSharedPreferences(OTA_PREFS, Context.MODE_PRIVATE)
                val currentVersion = prefs.getString(KEY_OTA_VERSION, "") ?: ""
                if (remoteVersion == currentVersion) return@execute

                // Unduh semua berkas web ke .tmp dan validasi integritas HTML
                for (name in OTA_FILES) {
                    val content = downloadText("$OTA_BASE_URL/$name?v=${Uri.encode(remoteVersion)}&t=${System.currentTimeMillis()}")
                        ?: throw IllegalStateException("Gagal mengunduh $name")

                    val lower = content.lowercase(Locale.US)
                    if (content.length < 5000 || !lower.contains("<!doctype html>") || !lower.contains("</html>")) {
                        throw IllegalStateException("Validasi HTML gagal untuk $name")
                    }

                    val tmpFile = File(otaDir, "$name.tmp")
                    tmpFile.writeText(content, Charsets.UTF_8)
                    tmpFiles.add(tmpFile to File(otaDir, name))
                }

                // Atomic swap setelah seluruh berkas lolos validasi
                for ((tmpFile, targetFile) in tmpFiles) {
                    if (targetFile.exists()) targetFile.delete()
                    if (!tmpFile.renameTo(targetFile)) {
                        tmpFile.copyTo(targetFile, overwrite = true)
                        tmpFile.delete()
                    }
                }

                prefs.edit().putString(KEY_OTA_VERSION, remoteVersion).apply()

                runOnUiThread {
                    if (isFinishing || isDestroyed) return@runOnUiThread
                    webView.evaluateJavascript(
                        "(function(){ try { return typeof hasDrafts === 'function' && hasDrafts(); } catch(e) { return false; } })()"
                    ) { hasDraftRes ->
                        if (isFinishing || isDestroyed) return@evaluateJavascript
                        if (hasDraftRes != "true") {
                            Toast.makeText(
                                this@MainActivity,
                                "Aplikasi diperbarui ke versi terbaru",
                                Toast.LENGTH_SHORT
                            ).show()
                            webView.reload()
                        }
                    }
                }
            } catch (_: Exception) {
                // Gagal jaringan / offline: tetap gunakan aset lokal yang sudah ada tanpa gangguan
                tmpFiles.forEach { (tmpFile, _) ->
                    try { if (tmpFile.exists()) tmpFile.delete() } catch (_: Exception) { }
                }
            } finally {
                otaRunning.set(false)
            }
        }
    }

    private fun downloadText(urlStr: String): String? {
        var conn: HttpURLConnection? = null
        return try {
            conn = (URL(urlStr).openConnection() as HttpURLConnection).apply {
                requestMethod = "GET"
                connectTimeout = 7000
                readTimeout = 10000
                useCaches = false
                instanceFollowRedirects = true
                setRequestProperty("Cache-Control", "no-cache")
            }
            if (conn.responseCode != HttpURLConnection.HTTP_OK) return null
            conn.inputStream.bufferedReader(Charsets.UTF_8).use { it.readText() }
        } catch (_: Exception) {
            null
        } finally {
            conn?.disconnect()
        }
    }

    private fun updateOrientationForUrl(url: String?) {
        val isDashboard = url?.contains("dashboard.html", ignoreCase = true) == true
        requestedOrientation = if (isDashboard) {
            ActivityInfo.SCREEN_ORIENTATION_FULL_USER
        } else {
            ActivityInfo.SCREEN_ORIENTATION_PORTRAIT
        }
    }

    private fun launchFileChooserIntent(
        includeCamera: Boolean,
        params: WebChromeClient.FileChooserParams?
    ) {
        try {
            val contentIntent = Intent(Intent.ACTION_GET_CONTENT).apply {
                addCategory(Intent.CATEGORY_OPENABLE)
                type = params?.acceptTypes?.firstOrNull { it.isNotBlank() } ?: "image/*"
            }

            val extraIntents = mutableListOf<Intent>()
            pendingCameraUri = null

            if (includeCamera) {
                createTempPhotoUri()?.let { uri ->
                    pendingCameraUri = uri
                    val cameraIntent = Intent(MediaStore.ACTION_IMAGE_CAPTURE).apply {
                        putExtra(MediaStore.EXTRA_OUTPUT, uri)
                        addFlags(Intent.FLAG_GRANT_WRITE_URI_PERMISSION)
                        addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION)
                    }
                    extraIntents.add(cameraIntent)
                }
            }

            val chooserIntent = Intent(Intent.ACTION_CHOOSER).apply {
                putExtra(Intent.EXTRA_INTENT, contentIntent)
                putExtra(Intent.EXTRA_TITLE, "Pilih Foto Nota")
                if (extraIntents.isNotEmpty()) {
                    putExtra(Intent.EXTRA_INITIAL_INTENTS, extraIntents.toTypedArray())
                }
            }

            fileChooserLauncher.launch(chooserIntent)
        } catch (_: Exception) {
            filePathCallback?.onReceiveValue(null)
            filePathCallback = null
            pendingCameraUri = null
        }
    }

    private fun createTempPhotoUri(): Uri? {
        return try {
            val dir = File(cacheDir, "photos").apply { mkdirs() }
            val stamp = SimpleDateFormat("yyyyMMdd_HHmmss", Locale.US).format(Date())
            val photoFile = File.createTempFile("NOTA_${stamp}_", ".jpg", dir)
            FileProvider.getUriForFile(
                this,
                "${applicationContext.packageName}.fileprovider",
                photoFile
            )
        } catch (_: Exception) {
            null
        }
    }

    override fun onSaveInstanceState(outState: Bundle) {
        super.onSaveInstanceState(outState)
        webView.saveState(outState)
    }

    override fun onDestroy() {
        otaExecutor.shutdownNow()
        filePathCallback?.onReceiveValue(null)
        filePathCallback = null
        webView.destroy()
        super.onDestroy()
    }
}
