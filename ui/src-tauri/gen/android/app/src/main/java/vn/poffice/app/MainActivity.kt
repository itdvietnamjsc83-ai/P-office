package vn.poffice.app

import android.annotation.SuppressLint
import android.content.Intent
import android.os.Bundle
import android.print.PrintAttributes
import android.print.PrintManager
import android.webkit.JavascriptInterface
import android.webkit.WebView
import android.webkit.WebViewClient
import androidx.activity.enableEdgeToEdge
import org.json.JSONArray

/**
 * Bản Android của P.Office (kế hoạch 3.19, Mục 7.10).
 * Thêm cho giao diện (ui/src/shell/desktop.ts, print.ts) đối tượng window.PoAndroid:
 *  - print(html, title): in / Lưu thành PDF qua hộp in của Android (PrintManager) từ đúng tài liệu in đã sắp trang;
 *  - takeIntentUri(): tệp mở bằng "Mở bằng P.Office" / Chia sẻ từ ứng dụng khác (content://…).
 * Gập/mở máy gập không khởi động lại activity (android:configChanges trong AndroidManifest.xml).
 */
class MainActivity : TauriActivity() {
  private var appWebView: WebView? = null
  private var printView: WebView? = null
  @Volatile private var pendingUri: String? = null

  override fun onCreate(savedInstanceState: Bundle?) {
    enableEdgeToEdge()
    pendingUri = uriOf(intent)
    super.onCreate(savedInstanceState)
  }

  @SuppressLint("JavascriptInterface")
  override fun onWebViewCreate(webView: WebView) {
    appWebView = webView
    webView.addJavascriptInterface(Bridge(), "PoAndroid")
  }

  override fun onNewIntent(intent: Intent) {
    super.onNewIntent(intent)
    val u = uriOf(intent) ?: return
    val arr = JSONArray().put(u).toString()
    appWebView?.post { appWebView?.evaluateJavascript("window.__poOpenPaths&&window.__poOpenPaths($arr)", null) }
  }

  private fun uriOf(i: Intent?): String? {
    if (i == null) return null
    return when (i.action) {
      Intent.ACTION_VIEW, Intent.ACTION_EDIT -> i.data?.toString()
      Intent.ACTION_SEND -> {
        @Suppress("DEPRECATION")
        (i.getParcelableExtra<android.net.Uri>(Intent.EXTRA_STREAM))?.toString()
      }
      else -> null
    }
  }

  inner class Bridge {
    @JavascriptInterface
    fun takeIntentUri(): String? {
      val u = pendingUri
      pendingUri = null
      return u
    }

    @JavascriptInterface
    fun print(html: String, title: String) {
      runOnUiThread {
        val wv = WebView(this@MainActivity)
        printView = wv
        wv.settings.javaScriptEnabled = false
        wv.webViewClient = object : WebViewClient() {
          override fun onPageFinished(view: WebView, url: String) {
            val pm = getSystemService(PRINT_SERVICE) as PrintManager
            val name = if (title.isBlank()) "P.Office" else title
            pm.print(name, view.createPrintDocumentAdapter(name), PrintAttributes.Builder().build())
          }
        }
        wv.loadDataWithBaseURL("https://tauri.localhost/", html, "text/html", "utf-8", null)
      }
    }
  }
}
