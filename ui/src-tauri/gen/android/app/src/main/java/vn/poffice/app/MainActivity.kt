package vn.poffice.app

import android.annotation.SuppressLint
import android.app.ActivityManager
import android.app.ActivityOptions
import android.content.ClipData
import android.content.ClipboardManager
import android.content.Intent
import android.content.res.Configuration
import android.graphics.Point
import android.graphics.Rect
import android.net.Uri
import android.os.Build
import android.util.Base64
import android.view.Display
import android.view.InputDevice
import android.view.MotionEvent
import android.os.Bundle
import android.print.PoPdf
import android.print.PrintAttributes
import android.provider.OpenableColumns
import android.view.ActionMode
import android.print.PrintManager
import android.provider.Settings
import android.webkit.JavascriptInterface
import android.webkit.WebResourceError
import android.webkit.WebResourceRequest
import android.webkit.WebResourceResponse
import android.webkit.WebView
import android.webkit.WebViewClient
import android.widget.Magnifier
import android.view.View
import androidx.activity.enableEdgeToEdge
import androidx.activity.result.contract.ActivityResultContracts
import androidx.core.content.FileProvider
import androidx.core.view.ViewCompat
import androidx.core.view.WindowInsetsCompat
import androidx.core.view.WindowInsetsControllerCompat
import org.json.JSONArray
import org.json.JSONObject
import java.io.File
import java.io.FileInputStream
import java.io.OutputStream
import java.io.Writer
import kotlin.math.abs
import kotlin.math.min

/**
 * Bản Android của P.Office (kế hoạch 3.19, Mục 7.10).
 * Thêm cho giao diện (ui/src/shell/desktop.ts, print.ts) đối tượng window.PoAndroid:
 *  - print(html, title): in / Lưu thành PDF qua hộp in của Android (PrintManager) từ đúng tài liệu in đã sắp trang;
 *  - density(): mật độ màn hình hiện tại, để giao diện vừa màn hình khi cắm/rút DeX;
 *  - readClipboard(): chữ, HTML, ảnh trong bộ nhớ tạm cho nút Dán (WebView không cho trang tự đọc bộ nhớ tạm);
 *  - magnify(x, y, zoom), magnifyEnd(): kính lúp của Android khi kéo con trỏ, kéo hai đầu vùng chọn;
 *  - shareBegin/shareChunk/shareEnd, sharePdf: Tệp › Chia sẻ, mở bảng chọn ứng dụng của Android;
 *  - openWindow, closeWindow, focusWindow, placeWindow, windowPos…: nhiều cửa sổ thật trên Samsung DeX (WindowActivity);
 *  - takeIntentUri(): tệp mở bằng "Mở bằng P.Office" / Chia sẻ từ ứng dụng khác (content://…).
 * Gập/mở máy gập không khởi động lại activity (android:configChanges trong AndroidManifest.xml).
 */
open class MainActivity : TauriActivity() {
  private var appWebView: WebView? = null
  private var printView: WebView? = null
  @Volatile private var pendingUri: String? = null
  @Volatile private var padTouch = false
  private var pickId = ""

  /** Trình chọn tệp của hệ thống (OPEN_DOCUMENT): quyền đọc/ghi giữ được sau khi khởi động lại, nên mở lại được từ Gần đây */
  private val docPicker = registerForActivityResult(ActivityResultContracts.StartActivityForResult()) { r ->
    val u = if (r.resultCode == RESULT_OK) r.data?.data else null
    if (u != null) keep(u)
    picked(u?.toString())
  }

  private fun picked(u: String?) {
    val arg = if (u == null) "null" else JSONObject.quote(u)
    appWebView?.post { appWebView?.evaluateJavascript("window.__poPicked&&window.__poPicked(${JSONObject.quote(pickId)},$arg)", null) }
  }

  /** Xin giữ quyền lâu dài; tệp do ứng dụng khác gửi tạm (Zalo, thư) không cho thì vẫn đọc được trong lần này */
  private fun keep(u: Uri) {
    val r = Intent.FLAG_GRANT_READ_URI_PERMISSION
    for (f in intArrayOf(r or Intent.FLAG_GRANT_WRITE_URI_PERMISSION, r)) {
      try { contentResolver.takePersistableUriPermission(u, f); return } catch (_: Exception) { /* thử quyền hẹp hơn */ }
    }
  }

  companion object {
    /** tiến trình này đã dựng một cửa sổ: lõi ứng dụng chỉ chạy một lần cho mỗi tiến trình */
    private var used = false
    /** các cửa sổ đang mở trong tiến trình này (nhiều hơn một: Samsung DeX, xem WindowActivity) */
    private val live = LinkedHashSet<MainActivity>()
    const val HASH = "vn.poffice.hash"
    const val TITLE = "vn.poffice.title"
  }

  /** Cửa sổ thứ hai trong cùng tiến trình (cửa sổ trước đã đóng nhưng tiến trình còn chạy ngầm) sẽ không có giao diện: màn hình đen,
      chọn tệp không phản hồi (góp ý 26/12/2026 trên DeX). Khởi động lại sạch bằng chính yêu cầu mở vừa nhận. */
  private fun restartClean() {
    val next = Intent(intent).setComponent(componentName).addFlags(Intent.FLAG_ACTIVITY_NEW_TASK or Intent.FLAG_ACTIVITY_CLEAR_TASK)
    startActivity(Intent(this, RestartActivity::class.java).addFlags(Intent.FLAG_ACTIVITY_NEW_TASK)
      .putExtra(RestartActivity.PID, android.os.Process.myPid()).putExtra(RestartActivity.NEXT, next))
  }

  override fun onCreate(savedInstanceState: Bundle?) {
    if (used && live.isEmpty()) restartClean()
    used = true
    live.add(this)
    enableEdgeToEdge()
    pendingUri = uriOf(intent)
    keepDeviceId()
    super.onCreate(savedInstanceState)
    // Android 15+ luôn vẽ tràn viền: chừa chỗ thanh thông báo, thanh điều hướng, tai thỏ và bàn phím ảo để
    // thanh tài liệu/thanh tiêu đề không nằm dưới thanh thông báo (góp ý 18/12/2026 – không chạm được nút đóng, chuyển tab)
    val root = findViewById<View>(android.R.id.content)
    ViewCompat.setOnApplyWindowInsetsListener(root) { v, insets ->
      val b = insets.getInsets(WindowInsetsCompat.Type.systemBars() or WindowInsetsCompat.Type.displayCutout() or
        WindowInsetsCompat.Type.tappableElement() or WindowInsetsCompat.Type.ime()) // tappableElement: thanh tác vụ của DeX, máy tính bảng
      val ime = insets.getInsets(WindowInsetsCompat.Type.ime()).bottom
      if (zen) v.setPadding(b.left, 0, b.right, ime) else v.setPadding(b.left, b.top, b.right, b.bottom)
      covered(if (zen) b.top else -1, if (zen && ime == 0) b.bottom else 0)
      WindowInsetsCompat.CONSUMED
    }
  }

  /** Chế độ tập trung (yêu cầu 29/12/2026): trang vẽ cả dưới vùng giờ, pin và thanh điều hướng; hai bên vẫn tránh tai thỏ */
  private var zen = false
  private var barsLight: Boolean? = null

  /** Báo giao diện phần trang đang nằm dưới thanh hệ thống (điểm CSS); top < 0: không nằm dưới nữa */
  private fun covered(top: Int, bottom: Int) {
    val d = resources.displayMetrics.density
    val js = if (top < 0) "s.removeProperty('--in-top');s.removeProperty('--in-bottom')"
      else "s.setProperty('--in-top','${top / d}px');s.setProperty('--in-bottom','${bottom / d}px')"
    appWebView?.evaluateJavascript("(function(){var s=document.documentElement.style;$js})()", null)
  }

  private fun immersive(on: Boolean, light: Boolean) {
    val w = appWebView ?: return
    val c = WindowInsetsControllerCompat(window, w)
    if (on) {
      if (barsLight == null) barsLight = c.isAppearanceLightStatusBars
      c.isAppearanceLightStatusBars = light
    } else {
      barsLight?.let { c.isAppearanceLightStatusBars = it }
      barsLight = null
    }
    if (zen != on) {
      zen = on
      ViewCompat.requestApplyInsets(findViewById(android.R.id.content))
    }
  }

  /** Mã thiết bị cho giấy phép (src/license.rs đọc tệp device-id): theo máy và khóa ký của gói nên cài lại P.Office vẫn là thiết bị cũ,
      không tốn thêm lượt kích hoạt; ghi lại mỗi lần mở để bản sao lưu chép sang máy khác không mang theo mã của máy cũ. */
  @SuppressLint("HardwareIds")
  private fun keepDeviceId() {
    try {
      val id = Settings.Secure.getString(contentResolver, Settings.Secure.ANDROID_ID)
      if (id.isNullOrBlank()) return
      File(applicationInfo.dataDir, "device-id").writeText("android-$id".padEnd(40, '0'))
      // tên máy để người cấp mã nhận ra máy nào ở trang quản lý
      val maker = Build.MANUFACTURER.replaceFirstChar { it.uppercase() }
      File(applicationInfo.dataDir, "device-name").writeText(if (Build.MODEL.startsWith(maker, true)) Build.MODEL else "$maker ${Build.MODEL}")
    } catch (_: Exception) { /* không ghi được: license.rs tự tạo mã ngẫu nhiên */ }
  }

  @SuppressLint("JavascriptInterface")
  override fun onWebViewCreate(webView: WebView) {
    appWebView = webView
    // không cho WebView tự phóng to cả giao diện (chụm/chạm đúp); thu phóng NỘI DUNG do giao diện tự làm (Shell.tsx)
    webView.settings.setSupportZoom(false)
    webView.settings.builtInZoomControls = false
    // theo đúng thẻ viewport của trang: giao diện tự đặt tỉ lệ khi cắm màn hình ngoài và khi đổi cỡ giao diện trên DeX (shell/desktop.ts applyViewport)
    webView.settings.useWideViewPort = true
    webView.settings.loadWithOverviewMode = true
    webView.settings.displayZoomControls = false
    // cỡ chữ hệ thống của máy không được làm tài liệu hiện khác bản máy tính (cỡ giao diện chỉnh bằng A−/A+)
    webView.settings.textZoom = 100
    // WebView mặc định không vẽ chữ nhỏ hơn 8 px: thu nhỏ trang tính thì chữ to hơn ô, đổi chỗ xuống dòng, đẩy cao hàng (30/12/2026: thu phóng không được đổi trang)
    webView.settings.minimumFontSize = 1
    webView.settings.minimumLogicalFontSize = 1
    webView.addJavascriptInterface(Bridge(), "PoAndroid")
  }

  /** Tắt thanh lệnh nổi Cắt/Sao chép/Dán của Android khi bôi đen chữ trong WebView: P.Office có menu lệnh riêng
      (chạm giữ), chạm đúp chỉ bôi đen – tránh hai menu chồng lên nhau (góp ý 18/12/2026). Tay cầm kéo vùng chọn vẫn giữ. */
  override fun onWindowStartingActionMode(callback: ActionMode.Callback, type: Int): ActionMode? =
    if (type == ActionMode.TYPE_FLOATING) null else super.onWindowStartingActionMode(callback, type)

  /** Bàn di chuột (kể cả điện thoại làm bàn di chuột trong DeX) gửi sự kiện nguồn chuột nhưng WebView đưa vào trang dưới dạng chạm:
      nhớ nguồn để giao diện biết kéo là chọn chứ không phải cuộn (formfactor.ts installTouchDrag) */
  override fun dispatchTouchEvent(ev: MotionEvent): Boolean {
    if (ev.actionMasked == MotionEvent.ACTION_DOWN) {
      padTouch = ev.isFromSource(InputDevice.SOURCE_MOUSE) || ev.isFromSource(InputDevice.SOURCE_TOUCHPAD)
    }
    return super.dispatchTouchEvent(ev)
  }

  /** Samsung DeX, màn hình ngoài qua Type-C, chế độ máy tính của Android: giao diện dùng bố cục bản Windows/Mac (góp ý 18/12/2026) */
  private fun deskMode(): Boolean {
    val c = resources.configuration
    try {
      val k = c.javaClass
      if (k.getField("SEM_DESKTOP_MODE_ENABLED").getInt(c) == k.getField("semDesktopModeEnabled").getInt(c)) return true
    } catch (_: Exception) { /* không phải máy Samsung */ }
    if ((c.uiMode and Configuration.UI_MODE_TYPE_MASK) == Configuration.UI_MODE_TYPE_DESK) return true
    val d = if (Build.VERSION.SDK_INT >= 30) display else null
    return d != null && d.displayId != Display.DEFAULT_DISPLAY
  }

  override fun onConfigurationChanged(newConfig: Configuration) {
    super.onConfigurationChanged(newConfig)
    appWebView?.post { appWebView?.evaluateJavascript("window.dispatchEvent(new Event('po-desk'))", null) }
  }

  override fun onNewIntent(intent: Intent) {
    super.onNewIntent(intent)
    val u = uriOf(intent) ?: return
    val arr = JSONArray().put(u).toString()
    appWebView?.post { appWebView?.evaluateJavascript("window.__poOpenPaths&&window.__poOpenPaths($arr)", null) }
  }

  /** Đóng app từ danh sách ứng dụng mà tiến trình còn sống: lần mở sau nhận cửa sổ mới trên lõi cũ. Kết thúc hẳn để lần sau khởi động sạch. */
  override fun onDestroy() {
    super.onDestroy()
    live.remove(this)
    printFile().delete()
    if (isFinishing && live.isEmpty()) android.os.Process.killProcess(android.os.Process.myPid())
  }

  private fun uriOf(i: Intent?): String? {
    if (i == null) return null
    return when (i.action) {
      Intent.ACTION_VIEW, Intent.ACTION_EDIT -> i.data?.also { keep(it) }?.toString()
      Intent.ACTION_SEND -> {
        @Suppress("DEPRECATION")
        (i.getParcelableExtra<android.net.Uri>(Intent.EXTRA_STREAM))?.toString()
      }
      else -> null
    }
  }

  /** Mở một cửa sổ P.Office nữa cạnh cửa sổ này (Samsung DeX, màn hình ngoài): tác vụ riêng, kéo, xếp, đóng độc lập.
      Lõi (src/lib.rs run_mobile, RunEvent::ActivityRequested) gắn giao diện vào cửa sổ vừa tạo. */
  private fun openWindow(hash: String, title: String, w: Int, h: Int) {
    val i = Intent(this, WindowActivity::class.java).putExtra(HASH, hash).putExtra(TITLE, title)
      .addFlags(Intent.FLAG_ACTIVITY_NEW_TASK or Intent.FLAG_ACTIVITY_NEW_DOCUMENT or Intent.FLAG_ACTIVITY_MULTIPLE_TASK)
    val o = ActivityOptions.makeBasic()
    val area = workArea()
    val d = resources.displayMetrics.density
    val ww = min((w * d).toInt(), area.width() * 9 / 10)
    val hh = min((h * d).toInt(), area.height() * 9 / 10)
    // mỗi cửa sổ mới lệch xuống một nấc để không che kín cửa sổ trước
    val step = (28 * d).toInt() * (live.size % 6)
    val x = min(area.left + (area.width() - ww) / 2 + step, area.right - ww)
    val y = min(area.top + (area.height() - hh) / 2 + step, area.bottom - hh)
    o.launchBounds = Rect(x, y, x + ww, y + hh)
    startActivity(i, o.toBundle())
  }

  /** Vùng đặt được cửa sổ trên màn hình đang dùng (trừ thanh tác vụ), tính theo điểm ảnh */
  private fun workArea(): Rect {
    if (Build.VERSION.SDK_INT >= 30) {
      val m = windowManager.maximumWindowMetrics
      val b = m.windowInsets.getInsetsIgnoringVisibility(android.view.WindowInsets.Type.systemBars())
      return Rect(m.bounds.left + b.left, m.bounds.top + b.top, m.bounds.right - b.right, m.bounds.bottom - b.bottom)
    }
    val p = Point()
    @Suppress("DEPRECATION")
    windowManager.defaultDisplay.getSize(p)
    return Rect(0, 0, p.x, p.y)
  }

  private var placedFrom: Rect? = null
  private fun bounds(): Rect? = if (Build.VERSION.SDK_INT >= 30) windowManager.currentWindowMetrics.bounds else null

  /** Đưa cửa sổ này lên trên; có vùng thì đặt luôn vào vùng đó (xếp cạnh nhau) */
  private fun raise(at: Rect?) {
    val o = ActivityOptions.makeBasic()
    if (at != null) o.launchBounds = at
    try { (getSystemService(ACTIVITY_SERVICE) as ActivityManager).moveTaskToFront(taskId, 0, o.toBundle()) } catch (_: Exception) { /* máy không cho: cửa sổ ở nguyên chỗ */ }
  }

  inner class Bridge {
    /** Địa chỉ trong ứng dụng của cửa sổ này (rỗng: cửa sổ chính) – lõi đặt vào trang trước khi giao diện chạy */
    @JavascriptInterface
    fun windowHash(): String = intent?.getStringExtra(HASH) ?: ""

    @JavascriptInterface
    fun windowCount(): Int = live.size

    /** false: không ở chế độ nhiều cửa sổ hoặc Android không cho mở */
    @JavascriptInterface
    fun openWindow(hash: String, title: String, w: Int, h: Int): Boolean {
      if (!deskMode()) return false
      return try { this@MainActivity.openWindow(hash, title, w, h); true } catch (_: Exception) { false }
    }

    /** Đóng cửa sổ này; cửa sổ cuối cùng thì ở lại (màn hình chính của P.Office) */
    @JavascriptInterface
    fun closeWindow() = runOnUiThread { if (live.size > 1) finishAndRemoveTask() }

    @JavascriptInterface
    fun focusWindow() = runOnUiThread { raise(null) }

    @JavascriptInterface
    fun windowTitle(t: String) = runOnUiThread {
      title = t
      @Suppress("DEPRECATION")
      setTaskDescription(ActivityManager.TaskDescription(t))
    }

    /** Vùng đặt được cửa sổ "x,y,rộng,cao" (điểm ảnh) */
    @JavascriptInterface
    fun tileArea(): String = workArea().let { "${it.left},${it.top},${it.width()},${it.height()}" }

    /** Dời cửa sổ này vào ô đã chia (điểm ảnh), nhớ chỗ cũ để unplaceWindow trả lại. Android có thể không cho dời: giao diện đối chiếu lại bằng windowBounds */
    @JavascriptInterface
    fun placeWindow(x: Int, y: Int, w: Int, h: Int) = runOnUiThread {
      if (placedFrom == null) placedFrom = bounds()
      raise(Rect(x, y, x + w, y + h))
    }

    @JavascriptInterface
    fun unplaceWindow() = runOnUiThread { placedFrom?.let { raise(it) }; placedFrom = null }

    @JavascriptInterface
    fun windowBounds(): String = bounds()?.let { "${it.left},${it.top},${it.width()},${it.height()}" } ?: ""

    /** Góc trên bên trái và bề rộng của trang trên màn hình "x,y,rộng" (điểm ảnh): kéo thẻ tệp sang cửa sổ khác */
    @JavascriptInterface
    fun windowPos(): String {
      val v = appWebView ?: return ""
      val p = IntArray(2)
      v.getLocationOnScreen(p)
      return "${p[0]},${p[1]},${v.width}"
    }

    @JavascriptInterface
    fun isDesktopMode(): Boolean = deskMode()

    @JavascriptInterface
    fun pickFile(id: String) {
      runOnUiThread {
        pickId = id
        try {
          docPicker.launch(Intent(Intent.ACTION_OPEN_DOCUMENT).apply {
            addCategory(Intent.CATEGORY_OPENABLE)
            type = "*/*"
            // nhiều ứng dụng tải tệp về với loại chung (octet-stream): không lọc quá chặt kẻo tệp bị mờ, không chọn được
            putExtra(Intent.EXTRA_MIME_TYPES, arrayOf("application/*", "text/*"))
          })
        } catch (_: Exception) {
          picked("!")
        }
      }
    }

    @JavascriptInterface
    fun keepAccess(uri: String) = keep(Uri.parse(uri))

    /** Tên thật của tệp: địa chỉ content:// của mục Tải xuống, Gần đây, Drive, Zalo… chỉ có mã số. Chuỗi rỗng: không hỏi được. */
    @JavascriptInterface
    fun fileName(uri: String): String = try {
      contentResolver.query(Uri.parse(uri), arrayOf(OpenableColumns.DISPLAY_NAME), null, null, null)?.use { c ->
        if (c.moveToFirst() && !c.isNull(0)) c.getString(0) else ""
      } ?: ""
    } catch (_: Exception) { "" }

    /** Nút khóa bàn phím: hiện bàn phím tại con trỏ đang có, hoặc ẩn đi. Chờ một nhịp để WebView nhận chế độ nhập mới của ô. */
    /** Hãng và kiểu máy (vd. samsung SM-F956B): người cấp mã nhận ra thiết bị ở trang quản lý */
    @JavascriptInterface
    fun deviceName(): String = "${Build.MANUFACTURER} ${Build.MODEL}".take(60)

    @JavascriptInterface
    fun keyboard(show: Boolean) {
      val w = appWebView ?: return
      w.postDelayed({
        val c = WindowInsetsControllerCompat(window, w)
        if (show) { w.requestFocus(); c.show(WindowInsetsCompat.Type.ime()) } else c.hide(WindowInsetsCompat.Type.ime())
      }, 90)
    }

    /** Chế độ tập trung: on = vẽ tràn dưới vùng giờ, pin; light = nền trang sáng nên chữ giờ, pin phải tối */
    @JavascriptInterface
    fun immersive(on: Boolean, light: Boolean) = runOnUiThread { this@MainActivity.immersive(on, light) }

    /** Kính lúp tại điểm (x, y tính theo phần của bề rộng, chiều cao trang) */
    @JavascriptInterface
    fun magnify(x: Double, y: Double, zoom: Double) = runOnUiThread { loupe(x, y, zoom.toFloat()) }

    @JavascriptInterface
    fun magnifyEnd() = runOnUiThread { loupeOff() }

    /** Tệp chia sẻ tới từng phần (base64), ghi vào vùng tạm; tệp gốc của người dùng không bị đụng tới */
    @JavascriptInterface
    fun shareBegin() {
      synchronized(printLock) {
        shareOut?.close()
        shareDir().listFiles()?.forEach { it.delete() }
        shareOut = File(shareDir(), "part").outputStream()
      }
    }

    @JavascriptInterface
    fun shareChunk(b64: String) {
      synchronized(printLock) { shareOut?.write(Base64.decode(b64, Base64.DEFAULT)) }
    }

    @JavascriptInterface
    fun shareEnd(name: String, mime: String) {
      val f = synchronized(printLock) {
        shareOut?.close()
        shareOut = null
        val to = shareFile(name)
        if (File(shareDir(), "part").renameTo(to)) to else null
      }
      runOnUiThread { if (f != null) send(f, mime) else shareFail() }
    }

    /** Sau printBegin/printChunk: dựng PDF từ tài liệu in rồi mở bảng chọn ứng dụng */
    @JavascriptInterface
    fun sharePdf(title: String, wMm: Double, hMm: Double) {
      synchronized(printLock) {
        printOut?.close()
        printOut = null
      }
      runOnUiThread { openPrint(title.ifBlank { "P.Office" }, wMm, hMm, true) }
    }

    @JavascriptInterface
    fun fromPad(): Boolean = padTouch

    /** Mật độ của màn hình đang hiện ứng dụng. Cắm DeX khi đang mở tệp, WebView vẫn giữ mật độ cũ → giao diện tự bù. */
    @JavascriptInterface
    fun density(): Float = resources.configuration.densityDpi / 160f

    /** JSON {html, text, img, mime}; img là base64. Chuỗi rỗng: bộ nhớ tạm trống hoặc không đọc được. */
    @JavascriptInterface
    fun readClipboard(): String {
      try {
        val cm = getSystemService(CLIPBOARD_SERVICE) as ClipboardManager
        val clip = cm.primaryClip ?: return ""
        val html = StringBuilder()
        val text = StringBuilder()
        val out = JSONObject()
        for (i in 0 until clip.itemCount) {
          val it = clip.getItemAt(i)
          it.htmlText?.let { h -> html.append(h) }
          it.text?.let { t -> if (text.isNotEmpty()) text.append('\n'); text.append(t) }
          val u = it.uri
          val mime = if (u != null) contentResolver.getType(u) else null
          if (u != null && mime != null && mime.startsWith("image/") && !out.has("img")) {
            contentResolver.openInputStream(u)?.use { s ->
              out.put("img", Base64.encodeToString(s.readBytes(), Base64.NO_WRAP))
              out.put("mime", mime)
            }
          }
        }
        return out.put("html", html.toString()).put("text", text.toString()).toString()
      } catch (_: Exception) {
        return ""
      }
    }

    @JavascriptInterface
    fun takeIntentUri(): String? {
      val u = pendingUri
      pendingUri = null
      return u
    }

    /** Tài liệu in tới từng phần, ghi ra tệp tạm: tệp dài không phải giữ nguyên một chuỗi lớn trong bộ nhớ */
    @JavascriptInterface
    fun printBegin() {
      synchronized(printLock) {
        printOut?.close()
        printOut = printFile().bufferedWriter()
      }
    }

    @JavascriptInterface
    fun printChunk(part: String) {
      synchronized(printLock) { printOut?.write(part) }
    }

    @JavascriptInterface
    fun printEnd(title: String, wMm: Double, hMm: Double) {
      synchronized(printLock) {
        printOut?.close()
        printOut = null
      }
      runOnUiThread { openPrint(title.ifBlank { "P.Office" }, wMm, hMm) }
    }

    @JavascriptInterface
    fun print(html: String, title: String) {
      printBegin()
      printChunk(html)
      printEnd(title, 210.0, 297.0)
    }
  }

  private var glass: Magnifier? = null
  private var glassZoom = 0f

  private fun loupe(x: Double, y: Double, zoom: Float) {
    if (Build.VERSION.SDK_INT < 28) return
    val w = appWebView ?: return
    try {
      if (glass == null || abs(glassZoom - zoom) > 0.05f) {
        glass?.dismiss()
        val d = resources.displayMetrics.density
        glass = if (Build.VERSION.SDK_INT >= 29) {
          Magnifier.Builder(w).setInitialZoom(zoom).setSize((170 * d).toInt(), (60 * d).toInt()).setCornerRadius(30 * d).build()
        } else {
          @Suppress("DEPRECATION")
          Magnifier(w)
        }
        glassZoom = zoom
      }
      glass?.show((x * w.width).toFloat(), (y * w.height).toFloat())
    } catch (_: Exception) { /* máy không hỗ trợ: kéo vẫn chạy bình thường */ }
  }

  private fun loupeOff() {
    if (Build.VERSION.SDK_INT >= 28) glass?.dismiss()
    glass = null
  }

  private var shareOut: OutputStream? = null
  private fun shareDir() = File(cacheDir, "share").apply { mkdirs() }
  private fun shareFile(name: String) = File(shareDir(), name.replace(Regex("[\\\\/:*?\"<>|\\p{Cntrl}]"), "_").trim().trimStart('.').takeLast(120).ifBlank { "P.Office" })

  private fun send(f: File, mime: String) {
    try {
      val u = FileProvider.getUriForFile(this, "$packageName.fileprovider", f)
      val i = Intent(Intent.ACTION_SEND).setType(mime).putExtra(Intent.EXTRA_STREAM, u).putExtra(Intent.EXTRA_TITLE, f.name)
        .putExtra(Intent.EXTRA_SUBJECT, f.name).addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION)
      i.clipData = ClipData.newRawUri(f.name, u)
      startActivity(Intent.createChooser(i, f.name))
    } catch (_: Exception) { shareFail() }
  }

  private fun shareFail() {
    appWebView?.evaluateJavascript("window.__poShareFail&&window.__poShareFail()", null)
  }

  private val printLock = Any()
  private var printOut: Writer? = null
  private fun printFile() = File(cacheDir, if (id == 0) "po-print.html" else "po-print-$id.html")

  private fun printFail() {
    appWebView?.evaluateJavascript("window.__poPrintFail&&window.__poPrintFail()", null)
  }

  /** Khổ giấy chọn sẵn trong hộp in: đúng khổ của tài liệu, không để Android tự lấy Letter theo vùng */
  private fun mediaSize(wMm: Double, hMm: Double): PrintAttributes.MediaSize {
    val known = listOf(
      PrintAttributes.MediaSize.ISO_A4, PrintAttributes.MediaSize.ISO_A3, PrintAttributes.MediaSize.ISO_A5,
      PrintAttributes.MediaSize.NA_LETTER, PrintAttributes.MediaSize.NA_LEGAL,
    )
    val w = (wMm / 25.4 * 1000).toInt()
    val h = (hMm / 25.4 * 1000).toInt()
    for (k in known) for (m in listOf(k.asPortrait(), k.asLandscape())) {
      if (abs(m.widthMils - w) < 60 && abs(m.heightMils - h) < 60) return m
    }
    return PrintAttributes.MediaSize("po-${w}x$h", "P.Office", maxOf(w, 1), maxOf(h, 1))
  }

  private fun openPrint(name: String, wMm: Double, hMm: Double, share: Boolean = false) {
    printView?.destroy()
    val wv = WebView(this)
    printView = wv
    // chỉ để hỏi phông và ảnh đã nạp xong chưa; mã nằm trong tài liệu bị chặn bằng CSP bên dưới
    @SuppressLint("SetJavaScriptEnabled")
    wv.settings.javaScriptEnabled = true
    wv.settings.textZoom = 100
    val url = "https://tauri.localhost/__po-print.html"
    var started = false
    wv.webViewClient = object : WebViewClient() {
      override fun shouldInterceptRequest(view: WebView, request: WebResourceRequest): WebResourceResponse? {
        if (request.url.toString() != url) return null
        val head = mapOf("Content-Security-Policy" to "script-src 'none'", "Cache-Control" to "no-store")
        return try {
          WebResourceResponse("text/html", "utf-8", 200, "OK", head, FileInputStream(printFile()))
        } catch (_: Exception) { null }
      }

      override fun onReceivedError(view: WebView, request: WebResourceRequest, error: WebResourceError) {
        if (request.isForMainFrame && !started) { started = true; printFail() }
      }

      override fun onPageFinished(view: WebView, u: String) {
        // có thể được gọi hơn một lần: chỉ mở một hộp in
        if (started) return
        started = true
        view.evaluateJavascript(
          "document.fonts.forEach(function(f){f.load().catch(function(){})});" +
            "document.querySelectorAll('img[loading=lazy]').forEach(function(i){i.loading='eager'})", null)
        whenReady(view, 0) { if (share) pdfOut(view, name, wMm, hMm) else startPrint(view, name, wMm, hMm) }
      }
    }
    wv.loadUrl(url)
  }

  /** Chờ phông và ảnh nạp xong rồi mới in (tối đa 20 giây), nếu không chữ có thể ra trắng */
  private fun whenReady(v: WebView, n: Int, done: () -> Unit) {
    if (v !== printView) return
    v.evaluateJavascript("document.fonts.status==='loaded'&&Array.from(document.images).every(function(i){return i.complete})") { r ->
      if (r == "true" || n >= 100) done()
      else v.postDelayed({ whenReady(v, n + 1, done) }, 200)
    }
  }

  /** Bản PDF để chia sẻ; máy không cho dựng thẳng thì mở hộp in để người dùng chọn Lưu thành PDF */
  private fun pdfOut(v: WebView, name: String, wMm: Double, hMm: Double) {
    var ended = false
    val fallback = { if (!ended) { ended = true; startPrint(v, name, wMm, hMm) } }
    try {
      shareDir().listFiles()?.forEach { it.delete() }
      val f = shareFile(name.replace(Regex("\\.(docx?|docm|xlsx?|xlsm|pptx?|pptm|csv|txt|pdf)$", RegexOption.IGNORE_CASE), "") + ".pdf")
      val attrs = PrintAttributes.Builder().setMediaSize(mediaSize(wMm, hMm)).setMinMargins(PrintAttributes.Margins.NO_MARGINS)
        .setResolution(PrintAttributes.Resolution("pdf", "pdf", 600, 600)).setColorMode(PrintAttributes.COLOR_MODE_COLOR).build()
      PoPdf.write(v.createPrintDocumentAdapter(name), attrs, f) { e ->
        runOnUiThread { if (e == null && f.length() > 0) { if (!ended) { ended = true; send(f, "application/pdf") } } else fallback() }
      }
    } catch (_: Throwable) { fallback() }
  }

  private fun startPrint(v: WebView, name: String, wMm: Double, hMm: Double) {
    try {
      val attrs = PrintAttributes.Builder().setMediaSize(mediaSize(wMm, hMm)).setMinMargins(PrintAttributes.Margins.NO_MARGINS).build()
      (getSystemService(PRINT_SERVICE) as PrintManager).print(name, v.createPrintDocumentAdapter(name), attrs)
    } catch (_: Exception) { printFail() }
  }
}
