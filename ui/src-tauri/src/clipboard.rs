//! Nút Dán của thanh lệnh trên macOS: WKWebView không cho trang tự đọc bộ nhớ tạm (navigator.clipboard.read bị từ chối
//! hoặc bật thêm nút "Dán" nhỏ phải bấm lần nữa) → vỏ đọc NSPasteboard. Windows, Linux: bật quyền của WebView
//! (enable_clipboard_access trong make_window), giao diện đọc bằng navigator.clipboard. Giao diện: shell/clipboard.ts.

#[derive(Default, serde::Serialize)]
pub struct ClipText {
    pub html: String,
    pub text: String,
    /// có ảnh PNG (lấy bằng lệnh clipboard_png)
    pub png: bool,
}

/// NSPasteboard chỉ gọi trên luồng chính.
#[cfg(target_os = "macos")]
pub fn read() -> ClipText {
    use objc2_app_kit::{NSPasteboard, NSPasteboardTypeHTML, NSPasteboardTypePNG, NSPasteboardTypeString};
    let pb = NSPasteboard::generalPasteboard();
    // SAFETY: các hằng kiểu dữ liệu do AppKit khai báo, luôn có giá trị
    let (html, text, png) = unsafe { (NSPasteboardTypeHTML, NSPasteboardTypeString, NSPasteboardTypePNG) };
    ClipText {
        html: pb.stringForType(html).map(|s| s.to_string()).unwrap_or_default(),
        text: pb.stringForType(text).map(|s| s.to_string()).unwrap_or_default(),
        png: pb.dataForType(png).is_some(),
    }
}

#[cfg(target_os = "macos")]
pub fn png() -> Vec<u8> {
    use objc2_app_kit::{NSPasteboard, NSPasteboardTypePNG};
    // SAFETY: hằng kiểu dữ liệu do AppKit khai báo, luôn có giá trị
    let ty = unsafe { NSPasteboardTypePNG };
    NSPasteboard::generalPasteboard().dataForType(ty).map(|d| d.to_vec()).unwrap_or_default()
}
