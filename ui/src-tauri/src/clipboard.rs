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

/// Vùng ô chép từ Excel kèm công thức (XML Spreadsheet 2003); macOS: tìm trong mọi kiểu dữ liệu Excel đưa ra.
#[cfg(target_os = "macos")]
pub fn sheet() -> String {
    use objc2_app_kit::NSPasteboard;
    let pb = NSPasteboard::generalPasteboard();
    let Some(types) = pb.types() else { return String::new() };
    for t in types.iter() {
        let name = t.to_string().to_lowercase();
        if !(name.contains("xml") || name.contains("spreadsheet") || name.starts_with("dyn.") || name.starts_with("corepasteboard")) {
            continue;
        }
        let Some(d) = pb.dataForType(&t) else { continue };
        let b = d.to_vec();
        let head = String::from_utf8_lossy(&b[..b.len().min(1024)]).into_owned();
        if head.contains("urn:schemas-microsoft-com:office:spreadsheet") {
            return String::from_utf8_lossy(&b).into_owned();
        }
    }
    String::new()
}

#[cfg(windows)]
pub fn sheet() -> String {
    use std::ffi::c_void;
    #[link(name = "user32")]
    unsafe extern "system" {
        fn OpenClipboard(h: *mut c_void) -> i32;
        fn CloseClipboard() -> i32;
        fn GetClipboardData(f: u32) -> *mut c_void;
        fn RegisterClipboardFormatW(n: *const u16) -> u32;
    }
    #[link(name = "kernel32")]
    unsafe extern "system" {
        fn GlobalLock(h: *mut c_void) -> *mut c_void;
        fn GlobalUnlock(h: *mut c_void) -> i32;
        fn GlobalSize(h: *mut c_void) -> usize;
    }
    let name: Vec<u16> = "XML Spreadsheet".encode_utf16().chain(std::iter::once(0)).collect();
    let mut out = String::new();
    // SAFETY: gọi đúng thứ tự mở, khóa, chép, mở khóa, đóng; vùng nhớ chỉ đọc trong lúc đang khóa và không quá GlobalSize
    unsafe {
        let f = RegisterClipboardFormatW(name.as_ptr());
        if f == 0 || OpenClipboard(std::ptr::null_mut()) == 0 {
            return out;
        }
        let h = GetClipboardData(f);
        if !h.is_null() {
            let p = GlobalLock(h) as *const u8;
            if !p.is_null() {
                let b = std::slice::from_raw_parts(p, GlobalSize(h));
                let n = b.iter().position(|c| *c == 0).unwrap_or(b.len());
                out = String::from_utf8_lossy(&b[..n]).into_owned();
                GlobalUnlock(h);
            }
        }
        CloseClipboard();
    }
    out
}
