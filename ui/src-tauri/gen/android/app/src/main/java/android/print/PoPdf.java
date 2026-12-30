package android.print;

import android.os.Bundle;
import android.os.CancellationSignal;
import android.os.ParcelFileDescriptor;
import java.io.File;

/** Dựng PDF thẳng ra tệp từ tài liệu in, không qua hộp in (Tệp › Chia sẻ › Bản PDF). Nằm trong gói android.print vì hai lớp nhận kết quả
    của Android chỉ mở cho gói này; máy nào không cho thì MainActivity bắt lỗi và mở hộp in như Xuất PDF. */
public final class PoPdf {
  public interface Done { void run(Throwable error); }

  private PoPdf() {}

  public static void write(PrintDocumentAdapter a, PrintAttributes attrs, File out, Done done) {
    a.onStart();
    a.onLayout(null, attrs, new CancellationSignal(), new PrintDocumentAdapter.LayoutResultCallback() {
      private boolean once;
      @Override public void onLayoutFinished(PrintDocumentInfo info, boolean changed) {
        if (once) return;
        once = true;
        try {
          final ParcelFileDescriptor fd = ParcelFileDescriptor.open(out,
            ParcelFileDescriptor.MODE_READ_WRITE | ParcelFileDescriptor.MODE_CREATE | ParcelFileDescriptor.MODE_TRUNCATE);
          a.onWrite(new PageRange[] { PageRange.ALL_PAGES }, fd, new CancellationSignal(), new PrintDocumentAdapter.WriteResultCallback() {
            private void end(Throwable e) {
              try { fd.close(); } catch (Exception x) { /* đã đóng */ }
              try { a.onFinish(); } catch (Exception x) { /* bỏ qua */ }
              done.run(e);
            }
            @Override public void onWriteFinished(PageRange[] pages) { end(null); }
            @Override public void onWriteFailed(CharSequence error) { end(new Exception(String.valueOf(error))); }
            @Override public void onWriteCancelled() { end(new Exception("cancelled")); }
          });
        } catch (Throwable e) { done.run(e); }
      }
      @Override public void onLayoutFailed(CharSequence error) { done.run(new Exception(String.valueOf(error))); }
      @Override public void onLayoutCancelled() { done.run(new Exception("cancelled")); }
    }, new Bundle());
  }
}
