package vn.poffice.app

import android.app.Activity
import android.content.Intent
import android.os.Bundle

/** Chạy ở tiến trình riêng (:restart): kết thúc tiến trình cũ của P.Office rồi mở lại MainActivity trong tiến trình mới (xem MainActivity.restartClean). */
class RestartActivity : Activity() {
  companion object {
    const val PID = "pid"
    const val NEXT = "next"
  }

  override fun onCreate(savedInstanceState: Bundle?) {
    super.onCreate(savedInstanceState)
    val pid = intent.getIntExtra(PID, 0)
    if (pid > 0) android.os.Process.killProcess(pid)
    @Suppress("DEPRECATION")
    val next: Intent? = intent.getParcelableExtra(NEXT)
    if (next != null) startActivity(next)
    finish()
    Runtime.getRuntime().exit(0)
  }
}
