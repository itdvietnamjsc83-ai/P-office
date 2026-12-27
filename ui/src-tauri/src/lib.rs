//! Vỏ ứng dụng máy tính của P.Office (Tauri 2).
//!
//! Giao diện (ui/dist) giữ nguyên như bản web đã kiểm thử; vỏ chỉ thêm những gì trình duyệt không có:
//! cửa sổ hệ điều hành thật, menu ứng dụng, mở tệp từ Finder/Explorer (liên kết đuôi tệp),
//! đọc/ghi tệp theo đường dẫn, cửa sổ in, chụp màn hình.
//! Giao diện gọi vỏ qua `window.__TAURI__.core.invoke` (xem ui/src/shell/desktop.ts);
//! vỏ gọi giao diện bằng `eval` các hàm `window.__poMenu` và `window.__poOpenPaths`.

#[cfg(desktop)]
mod clipboard;
#[cfg(desktop)]
mod fonts;
mod license;
#[cfg(desktop)]
mod native_print;

#[cfg(desktop)]
use std::collections::HashMap;
#[cfg(desktop)]
use std::path::PathBuf;
use std::sync::atomic::{AtomicBool, Ordering};
#[cfg(desktop)]
use std::sync::atomic::AtomicU32;
use std::sync::Mutex;

#[cfg(desktop)]
use tauri::menu::{Menu, MenuItemBuilder, PredefinedMenuItem, Submenu, SubmenuBuilder};
#[cfg(desktop)]
use tauri::{AppHandle, Manager, Runtime, WebviewWindow};
use tauri::{WebviewUrl, WebviewWindowBuilder};

/// Tệp nhận từ hệ điều hành (bấm đúp, kéo vào biểu tượng): khớp danh sách của nút Mở trong giao diện.
#[cfg(desktop)]
const DOC_EXT: [&str; 11] = [
    "docx", "docm", "doc", "xlsx", "xlsm", "xls", "pptx", "pptm", "ppt", "csv", "txt",
];
#[cfg(desktop)]
const HELP_URL: &str = "https://github.com/itdvietnamjsc83-ai/P-office/blob/main/docs/HUONG_DAN_SU_DUNG.md";
#[cfg(desktop)]
const KEYS_URL: &str = "https://github.com/itdvietnamjsc83-ai/P-office/blob/main/docs/HUONG_DAN_SU_DUNG.md#7-b%E1%BA%A3ng-ph%C3%ADm-t%E1%BA%AFt";

/// Tệp hệ điều hành yêu cầu mở trước khi giao diện sẵn sàng.
#[derive(Default)]
struct Pending {
    files: Mutex<Vec<String>>,
    ready: AtomicBool,
}

#[cfg(desktop)]
/// Tài liệu in chờ cửa sổ in lấy về.
#[derive(Default)]
struct PrintJobs(Mutex<HashMap<String, String>>);

#[cfg(desktop)]
/// Lệnh in trực tiếp / xuất PDF đang chạy: tùy chọn + kênh báo kết quả về lệnh `print_native`.
type NativeSlot = (native_print::NativeJob, Option<tokio::sync::oneshot::Sender<Result<String, String>>>);
#[cfg(desktop)]
#[derive(Default)]
struct NativeJobs(Mutex<HashMap<String, NativeSlot>>);

#[cfg(desktop)]
static SEQ: AtomicU32 = AtomicU32::new(1);

#[cfg(desktop)]
fn is_doc(p: &str) -> bool {
    let l = p.to_lowercase();
    DOC_EXT.iter().any(|e| l.ends_with(&format!(".{e}")))
}

#[cfg(desktop)]
/// Tạo một cửa sổ P.Office; `hash` là địa chỉ trong ứng dụng như bản web (`writer:Ten_tep.docx`, `center`…).
fn make_window<R: Runtime>(app: &AppHandle<R>, label: &str, hash: &str, title: &str, w: f64, h: f64) -> tauri::Result<WebviewWindow<R>> {
    let hash_js = serde_json::to_string(hash).unwrap_or_else(|_| "\"\"".into());
    // Đặt #địa_chỉ trước khi giao diện chạy (chỉ khung chính, chỉ khi chưa có) – giữ nguyên cách mở tệp theo #app:Ten của bản web
    let init = format!(
        "(function(){{try{{if(window.top!==window)return;var h={hash_js};if(h&&location.hash.length<2)history.replaceState(null,'',location.pathname+location.search+'#'+h);}}catch(e){{}}}})();"
    );
    let b = WebviewWindowBuilder::new(app, label, WebviewUrl::App("index.html".into()))
        .title(title)
        .inner_size(w, h)
        .min_inner_size(720.0, 480.0)
        .center()
        // S34: tắt thu phóng cả cửa sổ của vỏ (đoạn mã Ctrl/Cmd + con lăn, +/- của Tauri; WebView2 IsZoomControlEnabled) –
        // Ctrl + con lăn và menu Xem › Phóng to/Thu nhỏ chỉ thu phóng tài liệu như Office (Shell.tsx, sự kiện 'po-zoom')
        .zoom_hotkeys_enabled(false)
        // nút Dán đọc được bộ nhớ tạm, không hỏi quyền (Windows, Linux; macOS dùng lệnh clipboard_text)
        .enable_clipboard_access()
        .initialization_script(&init);
    // Windows: bật bộ nhận kéo thả của vỏ sẽ tắt kéo thả HTML5 trong trang (sắp xếp tab, trang chiếu) → để trang tự xử lý
    #[cfg(target_os = "windows")]
    let b = b.disable_drag_drop_handler();
    b.build()
}

#[cfg(desktop)]
fn focused_window<R: Runtime>(app: &AppHandle<R>) -> Option<WebviewWindow<R>> {
    let wins = app.webview_windows();
    wins.values()
        .find(|w| !w.label().starts_with("print-") && w.is_focused().unwrap_or(false))
        .cloned()
        .or_else(|| wins.get("main").cloned())
        .or_else(|| wins.values().find(|w| !w.label().starts_with("print-")).cloned())
}

#[cfg(desktop)]
fn call_ui<R: Runtime>(w: &WebviewWindow<R>, func: &str, arg: &serde_json::Value) {
    let js = format!("window.{func}&&window.{func}({arg})");
    let _ = w.eval(js.as_str());
}

#[cfg(desktop)]
/// Giao tệp cho giao diện: đã sẵn sàng → cửa sổ đang có tiêu điểm; chưa → đưa vào hàng chờ.
#[cfg_attr(not(target_os = "macos"), allow(dead_code))]
fn deliver_files<R: Runtime>(app: &AppHandle<R>, files: Vec<String>) {
    if files.is_empty() {
        return;
    }
    let st = app.state::<Pending>();
    if st.ready.load(Ordering::SeqCst) {
        if let Some(w) = focused_window(app) {
            let _ = w.set_focus();
            call_ui(&w, "__poOpenPaths", &serde_json::json!(files));
            return;
        }
    }
    st.files.lock().unwrap().extend(files);
}

/* ---------------- lệnh gọi từ giao diện ---------------- */

#[tauri::command]
fn take_pending_files(st: tauri::State<'_, Pending>) -> Vec<String> {
    st.ready.store(true, Ordering::SeqCst);
    std::mem::take(&mut *st.files.lock().unwrap())
}

#[tauri::command]
fn read_file(path: String) -> Result<tauri::ipc::Response, String> {
    std::fs::read(&path).map(tauri::ipc::Response::new).map_err(|e| format!("{path}: {e}"))
}

/// Ghi tệp trên di động: qua plugin fs vì đích thường là content:// (Android) hoặc tệp ngoài hộp cát (iOS), không ghi tệp tạm cạnh đích được.
/// Phải là async: plugin chờ luồng chính của Android trả về bộ mô tả tệp.
#[cfg(mobile)]
#[tauri::command]
async fn write_file(app: tauri::AppHandle, request: tauri::ipc::Request<'_>) -> Result<(), String> {
    use std::io::Write;
    use tauri_plugin_fs::{FilePath, FsExt, OpenOptions};
    if !license::can_write(&app) {
        return Err(license::DENIED.into());
    }
    let tauri::ipc::InvokeBody::Raw(data) = request.body() else {
        return Err("Thiếu dữ liệu tệp".into());
    };
    let enc = request.headers().get("x-path").and_then(|v| v.to_str().ok()).ok_or("Thiếu đường dẫn tệp")?;
    let Ok(path) = percent_decode(enc).parse::<FilePath>();
    let mut opt = OpenOptions::new();
    opt.write(true).create(true).truncate(true);
    let mut f = app.fs().open(path, opt).map_err(|e| io_msg(&e))?;
    f.write_all(data).and_then(|()| f.flush()).map_err(|e| io_msg(&e))
}

/// Ghi tệp: thân lời gọi là dữ liệu nhị phân, đường dẫn nằm ở tiêu đề `x-path` (mã hóa phần trăm vì có tiếng Việt).
#[cfg(desktop)]
#[tauri::command]
fn write_file(app: AppHandle, request: tauri::ipc::Request<'_>) -> Result<(), String> {
    if !license::can_write(&app) {
        return Err(license::DENIED.into());
    }
    let tauri::ipc::InvokeBody::Raw(data) = request.body() else {
        return Err("Thiếu dữ liệu tệp".into());
    };
    let enc = request
        .headers()
        .get("x-path")
        .and_then(|v| v.to_str().ok())
        .ok_or("Thiếu đường dẫn tệp")?;
    let path = percent_decode(enc);
    let p = PathBuf::from(&path);
    // ghi ra tệp tạm cạnh tệp đích rồi đổi tên để không hỏng tệp cũ nếu ghi dở
    let tmp = p.with_extension(format!(
        "{}.poffice-tmp",
        p.extension().and_then(|e| e.to_str()).unwrap_or("")
    ));
    // ổ đầy hoặc mất kết nối giữa chừng: bỏ tệp tạm, tệp cũ còn nguyên
    let done = std::fs::File::create(&tmp).and_then(|mut f| {
        std::io::Write::write_all(&mut f, data)?;
        f.sync_all()
    });
    if let Err(e) = done {
        let _ = std::fs::remove_file(&tmp);
        return Err(format!("{}. Tệp cũ còn nguyên: {path}", io_msg(&e)));
    }
    if std::fs::rename(&tmp, &p).is_err() {
        // một số ổ mạng không cho đổi tên đè: ghi thẳng; bản tạm chỉ bỏ khi ghi xong, để không mất cả hai nếu hỏng giữa chừng
        std::fs::write(&p, data)
            .map_err(|e| format!("{}. Bản vừa lưu nằm ở {}", io_msg(&e), tmp.display()))?;
        let _ = std::fs::remove_file(&tmp);
    }
    Ok(())
}

/// Lỗi ghi tệp hay gặp nói bằng tiếng Việt; lỗi khác giữ câu của hệ điều hành.
fn io_msg(e: &std::io::Error) -> String {
    let code = e.raw_os_error().unwrap_or(0);
    let full = if cfg!(windows) { code == 112 || code == 39 } else { code == 28 || code == 122 || code == 69 };
    let busy = cfg!(windows) && (code == 32 || code == 33);
    if full {
        "Ổ đĩa đã đầy, hãy giải phóng chỗ trống hoặc lưu sang ổ khác".into()
    } else if busy {
        "Tệp đang mở ở chương trình khác, hãy đóng chương trình đó rồi lưu lại".into()
    } else if e.kind() == std::io::ErrorKind::PermissionDenied {
        "Không có quyền ghi vào tệp hoặc thư mục này".into()
    } else if e.kind() == std::io::ErrorKind::NotFound {
        "Không tìm thấy thư mục, có thể ổ đĩa hoặc ổ mạng đã ngắt kết nối".into()
    } else {
        e.to_string()
    }
}

fn percent_decode(s: &str) -> String {
    let hex = |c: u8| (c as char).to_digit(16).map(|d| d as u8);
    let b = s.as_bytes();
    let mut out = Vec::with_capacity(b.len());
    let mut i = 0;
    while i < b.len() {
        if b[i] == b'%' && i + 2 < b.len() {
            if let (Some(h), Some(l)) = (hex(b[i + 1]), hex(b[i + 2])) {
                out.push(h * 16 + l);
                i += 3;
                continue;
            }
        }
        out.push(b[i]);
        i += 1;
    }
    String::from_utf8_lossy(&out).into_owned()
}

#[cfg(desktop)]
// Lệnh tạo cửa sổ phải là async: lệnh thường chạy trên luồng chính, trên Windows tạo WebView ở đó tự chờ chính mình → treo cả phần mềm
#[tauri::command]
async fn open_window(app: AppHandle, hash: String, title: Option<String>, width: Option<f64>, height: Option<f64>) -> Result<(), String> {
    let label = format!("w{}", SEQ.fetch_add(1, Ordering::SeqCst));
    make_window(&app, &label, &hash, title.as_deref().unwrap_or("P.Office"), width.unwrap_or(1280.0), height.unwrap_or(820.0))
        .map(|_| ())
        .map_err(|e| e.to_string())
}

/// Trình chiếu hai màn hình: mở cửa sổ khán giả toàn màn hình trên màn hình KHÁC màn hình đang có cửa sổ gọi.
/// Máy chỉ có một màn hình → trả về false (trình chiếu trong một cửa sổ như cũ).
#[cfg(desktop)]
#[tauri::command]
async fn open_audience(app: AppHandle, window: WebviewWindow, id: String) -> Result<bool, String> {
    let mons = window.available_monitors().map_err(|e| e.to_string())?;
    if mons.len() < 2 {
        return Ok(false);
    }
    let cur = window.current_monitor().ok().flatten();
    let target = mons
        .iter()
        .find(|m| cur.as_ref().map_or(true, |c| c.position() != m.position()))
        .unwrap_or(&mons[1])
        .clone();
    let hash = format!("__show:{id}");
    let hash_js = serde_json::to_string(&hash).unwrap_or_else(|_| "\"\"".into());
    let init = format!("(function(){{try{{if(window.top!==window)return;history.replaceState(null,'',location.pathname+location.search+'#'+{hash_js});}}catch(e){{}}}})();");
    let pos = *target.position();
    let size = *target.size();
    let w = WebviewWindowBuilder::new(&app, format!("show-{id}"), WebviewUrl::App("index.html".into()))
        .title("P.Office – Trình chiếu")
        .decorations(false)
        .visible(false)
        .zoom_hotkeys_enabled(false)
        .initialization_script(&init)
        .build()
        .map_err(|e| e.to_string())?;
    let _ = w.set_position(tauri::PhysicalPosition::new(pos.x, pos.y));
    let _ = w.set_size(tauri::PhysicalSize::new(size.width, size.height));
    let _ = w.set_fullscreen(true);
    let _ = w.show();
    // giữ bàn phím ở cửa sổ người thuyết trình
    let _ = window.set_focus();
    Ok(true)
}

/// Rút/cắm màn hình giữa lúc trình chiếu: còn một màn hình thì đóng cửa sổ khán giả (nếu không nó nhảy về che màn hình người thuyết trình),
/// có màn hình thứ hai mà chưa có cửa sổ khán giả thì mở. Trả về: có đang chiếu cho khán giả không.
#[cfg(desktop)]
#[tauri::command]
async fn sync_audience(app: AppHandle, window: WebviewWindow, id: String) -> Result<bool, String> {
    let n = window.available_monitors().map_err(|e| e.to_string())?.len();
    match app.get_webview_window(&format!("show-{id}")) {
        Some(w) if n < 2 => {
            let _ = w.destroy();
            let _ = window.set_focus();
            Ok(false)
        }
        Some(_) => Ok(true),
        None if n >= 2 => open_audience(app, window, id).await,
        None => Ok(false),
    }
}

#[cfg(desktop)]
#[tauri::command]
fn close_audience(app: AppHandle, id: String) {
    if let Some(w) = app.get_webview_window(&format!("show-{id}")) {
        let _ = w.destroy();
    }
}

#[cfg(desktop)]
/// Mở cửa sổ in: tài liệu in (HTML đầy đủ) gửi sang vỏ, cửa sổ in lấy về theo mã rồi gọi in.
#[tauri::command]
async fn print_html(app: AppHandle, jobs: tauri::State<'_, PrintJobs>, html: String, title: String, auto: bool) -> Result<(), String> {
    let n = SEQ.fetch_add(1, Ordering::SeqCst);
    let id = format!("p{n}");
    jobs.0.lock().unwrap().insert(id.clone(), html);
    let hash = format!("__print:{id}{}", if auto { "" } else { ";view" });
    make_window(&app, &format!("print-{n}"), &hash, &format!("In – {title}"), 920.0, 760.0)
        .map(|_| ())
        .map_err(|e| e.to_string())
}

#[cfg(desktop)]
/// Phông đã cài trên máy (ô chọn phông của Writer, Sheet, Slide).
#[tauri::command]
async fn list_fonts(app: AppHandle) -> Vec<String> {
    #[cfg(target_os = "macos")]
    {
        let (tx, rx) = tokio::sync::oneshot::channel();
        if app.run_on_main_thread(move || { let _ = tx.send(fonts::families_main_thread()); }).is_err() {
            return Vec::new();
        }
        rx.await.unwrap_or_default()
    }
    #[cfg(not(target_os = "macos"))]
    {
        let _ = app;
        tauri::async_runtime::spawn_blocking(fonts::families).await.unwrap_or_default()
    }
}

/// Chữ, HTML trong bộ nhớ tạm (macOS; hệ khác giao diện tự đọc bằng navigator.clipboard).
#[cfg(desktop)]
#[tauri::command]
async fn clipboard_text(app: AppHandle) -> Result<clipboard::ClipText, String> {
    #[cfg(target_os = "macos")]
    {
        let (tx, rx) = tokio::sync::oneshot::channel();
        app.run_on_main_thread(move || { let _ = tx.send(clipboard::read()); }).map_err(|e| e.to_string())?;
        rx.await.map_err(|e| e.to_string())
    }
    #[cfg(not(target_os = "macos"))]
    {
        let _ = app;
        Err("Chỉ dùng trên macOS".into())
    }
}

/// Ảnh PNG trong bộ nhớ tạm (macOS).
#[cfg(desktop)]
#[tauri::command]
async fn clipboard_png(app: AppHandle) -> Result<tauri::ipc::Response, String> {
    #[cfg(target_os = "macos")]
    {
        let (tx, rx) = tokio::sync::oneshot::channel();
        app.run_on_main_thread(move || { let _ = tx.send(clipboard::png()); }).map_err(|e| e.to_string())?;
        rx.await.map(tauri::ipc::Response::new).map_err(|e| e.to_string())
    }
    #[cfg(not(target_os = "macos"))]
    {
        let _ = app;
        Err("Chỉ dùng trên macOS".into())
    }
}

#[cfg(desktop)]
/// Danh sách máy in của máy tính (bảng In › Máy in).
#[tauri::command]
async fn list_printers() -> Vec<native_print::PrinterInfo> {
    tauri::async_runtime::spawn_blocking(native_print::list_printers).await.unwrap_or_default()
}

#[cfg(desktop)]
/// In thẳng tới máy in đã chọn hoặc xuất PDF ra tệp, không mở hộp thoại in.
/// Mở cửa sổ in (hiển thị tài liệu), chờ cửa sổ đó dựng xong rồi trả kết quả: đường dẫn PDF / lời nhắn đã gửi máy in.
/// Lỗi → cửa sổ in ở lại và chuyển sang nút "In…" (hộp thoại in của hệ điều hành).
#[tauri::command]
async fn print_native(
    app: AppHandle,
    jobs: tauri::State<'_, PrintJobs>,
    nat: tauri::State<'_, NativeJobs>,
    html: String,
    job: native_print::NativeJob,
) -> Result<String, String> {
    let n = SEQ.fetch_add(1, Ordering::SeqCst);
    let id = format!("n{n}");
    let label = format!("print-{n}");
    let title = format!("{} – {}", if job.mode == "pdf" { "Xuất PDF" } else { "In" }, job.title);
    jobs.0.lock().unwrap().insert(id.clone(), html);
    let (tx, rx) = tokio::sync::oneshot::channel();
    nat.0.lock().unwrap().insert(id.clone(), (job, Some(tx)));
    let w = make_window(&app, &label, &format!("__print:{id};native"), &title, 820.0, 640.0).map_err(|e| e.to_string())?;
    {
        // đóng cửa sổ in giữa chừng → hủy lệnh
        let app2 = app.clone();
        let id2 = id.clone();
        w.on_window_event(move |ev| {
            if let tauri::WindowEvent::Destroyed = ev {
                app2.state::<NativeJobs>().0.lock().unwrap().remove(&id2);
            }
        });
    }
    let r = match tokio::time::timeout(std::time::Duration::from_secs(300), rx).await {
        Ok(Ok(r)) => r,
        Ok(Err(_)) => Err("Đã đóng cửa sổ in trước khi xong".into()),
        Err(_) => Err("Quá thời gian chờ".into()),
    };
    if let Some(w) = app.get_webview_window(&label) {
        match &r {
            Ok(_) => {
                let _ = w.close();
            }
            Err(e) => {
                let msg = serde_json::to_string(e).unwrap_or_else(|_| "\"\"".into());
                let _ = w.eval(&format!("window.__poNativeFail && window.__poNativeFail({msg})"));
            }
        }
    }
    r
}

#[cfg(desktop)]
/// Cửa sổ in gọi khi tài liệu đã hiển thị xong: dựng PDF / gửi máy in từ chính WebView của nó.
#[tauri::command]
fn native_render(window: WebviewWindow, app: AppHandle, nat: tauri::State<'_, NativeJobs>, id: String) -> Result<(), String> {
    let job = nat.0.lock().unwrap().get(&id).map(|(j, _)| j.clone()).ok_or("Lệnh in không còn")?;
    let finish = {
        let app = app.clone();
        let id = id.clone();
        move |r: Result<String, String>| {
            let slot = app.state::<NativeJobs>().0.lock().unwrap().remove(&id);
            if let Some((_, Some(tx))) = slot {
                let _ = tx.send(r);
            }
        }
    };
    let f2 = finish.clone();
    if let Err(e) = native_print::render(&window, job, &id, Box::new(finish)) {
        f2(Err(e));
    }
    Ok(())
}

#[cfg(desktop)]
#[tauri::command]
fn take_print(jobs: tauri::State<'_, PrintJobs>, id: String) -> Option<String> {
    jobs.0.lock().unwrap().remove(&id)
}

#[cfg(desktop)]
/// Gọi bộ máy in của WebView cho cửa sổ đang gọi (hộp thoại in của hệ điều hành, có lưu thành PDF).
#[tauri::command]
fn print_window(window: WebviewWindow) -> Result<(), String> {
    window.print().map_err(|e| e.to_string())
}

#[cfg(desktop)]
/// Đóng mọi cửa sổ (mỗi cửa sổ tự hỏi nếu còn thay đổi chưa lưu); hết cửa sổ thì ứng dụng thoát.
#[tauri::command]
fn quit_app(app: AppHandle) {
    quit(&app);
}

#[cfg(desktop)]
fn quit<R: Runtime>(app: &AppHandle<R>) {
    for w in app.webview_windows().values() {
        let _ = w.close();
    }
}

#[cfg(desktop)]
/// Chụp màn hình chính, trả về ảnh PNG (dữ liệu nhị phân).
#[tauri::command]
async fn capture_screen() -> Result<tauri::ipc::Response, String> {
    #[cfg(any(target_os = "macos", target_os = "windows"))]
    {
        let mons = xcap::Monitor::all().map_err(|e| e.to_string())?;
        let mon = mons
            .iter()
            .find(|m| m.is_primary().unwrap_or(false))
            .or_else(|| mons.first())
            .ok_or("Không tìm thấy màn hình")?;
        let img = mon.capture_image().map_err(|e| e.to_string())?;
        let mut png: Vec<u8> = Vec::new();
        xcap::image::codecs::png::PngEncoder::new(&mut png)
            .write_image(img.as_raw(), img.width(), img.height(), xcap::image::ExtendedColorType::Rgba8)
            .map_err(|e| e.to_string())?;
        return Ok(tauri::ipc::Response::new(png));
    }
    #[cfg(target_os = "linux")]
    Err("Chụp màn hình chưa hỗ trợ trên Linux (P2).".into())
}

#[cfg(any(target_os = "macos", target_os = "windows"))]
use xcap::image::ImageEncoder as _;

/* ---------------- menu ứng dụng ---------------- */

#[cfg(desktop)]
#[cfg_attr(not(target_os = "macos"), allow(dead_code))]
fn build_menu<R: Runtime>(app: &AppHandle<R>) -> tauri::Result<Menu<R>> {
    let item = |id: &str, text: &str| MenuItemBuilder::with_id(id, text).build(app);
    let sep = || PredefinedMenuItem::separator(app);

    let file = SubmenuBuilder::new(app, "Tệp")
        .item(&item("new-writer", "Văn bản mới (Writer)")?)
        .item(&item("new-sheet", "Bảng tính mới (Sheet)")?)
        .item(&item("new-slide", "Bản trình chiếu mới (Slide)")?)
        .item(&sep()?)
        .item(&item("open", "Mở…")?)
        .item(&item("center", "P.Office Center")?)
        .item(&sep()?)
        .item(&item("save", "Lưu")?)
        .item(&item("save-as", "Lưu thành tệp mới…")?)
        .item(&sep()?)
        .item(&item("print", "In…")?)
        .item(&sep()?)
        .item(&item("close-window", "Đóng cửa sổ")?);
    #[cfg(not(target_os = "macos"))]
    let file = file.item(&sep()?).item(&item("quit", "Thoát")?);
    let file: Submenu<R> = file.build()?;

    let view = SubmenuBuilder::new(app, "Xem")
        .item(&item("zoom-in", "Phóng to tài liệu")?)
        .item(&item("zoom-out", "Thu nhỏ tài liệu")?)
        .item(&item("zoom-reset", "Tài liệu 100%")?)
        .item(&sep()?)
        .item(&item("ui-zoom-in", "Cỡ giao diện lớn hơn")?)
        .item(&item("ui-zoom-out", "Cỡ giao diện nhỏ hơn")?)
        .item(&item("ui-zoom-reset", "Cỡ giao diện mặc định")?)
        .item(&sep()?)
        .item(&item("fullscreen", "Toàn màn hình")?)
        .build()?;

    let window = SubmenuBuilder::new(app, "Cửa sổ")
        .item(&item("new-window", "Cửa sổ mới")?)
        .item(&sep()?)
        .item(&item("minimize", "Thu xuống thanh tác vụ")?)
        .item(&item("maximize", "Phóng cực đại / Khôi phục")?)
        .build()?;

    let help = SubmenuBuilder::new(app, "Trợ giúp")
        .item(&item("help", "Hướng dẫn sử dụng")?)
        .item(&item("keys", "Bảng phím tắt")?);
    #[cfg(not(target_os = "macos"))]
    let help = help.item(&sep()?).item(&item("about", "Thông tin phần mềm")?);
    let help = help.build()?;

    #[cfg(target_os = "macos")]
    {
        // macOS: menu ứng dụng + menu Sửa chuẩn (WKWebView cần các mục này để Cmd+C/V/X/A/Z hoạt động)
        let appm = SubmenuBuilder::new(app, "P.Office")
            .item(&item("about", "Thông tin phần mềm")?)
            .item(&sep()?)
            .item(&PredefinedMenuItem::services(app, Some("Dịch vụ"))?)
            .item(&sep()?)
            .item(&PredefinedMenuItem::hide(app, Some("Ẩn P.Office"))?)
            .item(&PredefinedMenuItem::hide_others(app, Some("Ẩn ứng dụng khác"))?)
            .item(&PredefinedMenuItem::show_all(app, Some("Hiện tất cả"))?)
            .item(&sep()?)
            .item(&MenuItemBuilder::with_id("quit", "Thoát P.Office").accelerator("CmdOrCtrl+Q").build(app)?)
            .build()?;
        let edit = SubmenuBuilder::new(app, "Sửa")
            .item(&PredefinedMenuItem::undo(app, Some("Hoàn tác"))?)
            .item(&PredefinedMenuItem::redo(app, Some("Làm lại"))?)
            .item(&sep()?)
            .item(&PredefinedMenuItem::cut(app, Some("Cắt"))?)
            .item(&PredefinedMenuItem::copy(app, Some("Sao chép"))?)
            .item(&PredefinedMenuItem::paste(app, Some("Dán"))?)
            .item(&PredefinedMenuItem::select_all(app, Some("Chọn tất cả"))?)
            .build()?;
        return Menu::with_items(app, &[&appm, &file, &edit, &view, &window, &help]);
    }
    #[cfg(not(target_os = "macos"))]
    Menu::with_items(app, &[&file, &view, &window, &help])
}

#[cfg(desktop)]
fn on_menu<R: Runtime>(app: &AppHandle<R>, id: &str) {
    match id {
        "quit" => quit(app),
        "new-window" => {
            let label = format!("w{}", SEQ.fetch_add(1, Ordering::SeqCst));
            let _ = make_window(app, &label, "center", "P.Office", 1280.0, 820.0);
        }
        "help" | "keys" => {
            use tauri_plugin_opener::OpenerExt;
            let _ = app.opener().open_url(if id == "help" { HELP_URL } else { KEYS_URL }, None::<&str>);
        }
        "minimize" | "maximize" | "close-window" => {
            if let Some(w) = focused_window(app) {
                let _ = match id {
                    "minimize" => w.minimize(),
                    "close-window" => w.close(),
                    _ => {
                        if w.is_maximized().unwrap_or(false) {
                            w.unmaximize()
                        } else {
                            w.maximize()
                        }
                    }
                };
            }
        }
        _ => {
            if let Some(w) = focused_window(app) {
                call_ui(&w, "__poMenu", &serde_json::json!(id));
            }
        }
    }
}

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    #[cfg(desktop)]
    run_desktop();
    #[cfg(mobile)]
    run_mobile();
}

/// Bản di động (Android, iOS – Mục 7.10 kế hoạch 3.19): một cửa sổ toàn màn hình, không menu ứng dụng,
/// không cửa sổ in riêng; tệp mở/lưu qua trình chọn tệp của hệ điều hành (plugin dialog + fs, đọc được content:// của Android).
/// Gập/mở máy gập chỉ đổi kích thước WebView – giao diện tự chuyển bố cục điện thoại ↔ máy tính bảng, không tải lại.
#[cfg(mobile)]
fn run_mobile() {
    tauri::Builder::default()
        .plugin(tauri_plugin_dialog::init())
        .plugin(tauri_plugin_opener::init())
        .plugin(tauri_plugin_fs::init())
        .manage(Pending::default())
        .invoke_handler(tauri::generate_handler![
            take_pending_files,
            read_file,
            write_file,
            license::license_status,
            license::license_install,
            license::license_clear
        ])
        .setup(|app| {
            let init = "window.__poMobile=true;";
            WebviewWindowBuilder::new(app.handle(), "main", WebviewUrl::App("index.html".into()))
                .initialization_script(init)
                .build()?;
            Ok(())
        })
        .run(tauri::generate_context!())
        .expect("Không khởi động được P.Office");
}

#[cfg(desktop)]
fn run_desktop() {
    // tệp truyền qua dòng lệnh (bấm đúp tệp trên Windows/Linux, "Mở bằng")
    let args: Vec<String> = std::env::args()
        .skip(1)
        .filter(|a| !a.starts_with('-') && is_doc(a))
        .map(|a| std::fs::canonicalize(&a).map(|p| p.to_string_lossy().into_owned()).unwrap_or(a))
        .collect();

    let app = tauri::Builder::default()
        .plugin(tauri_plugin_dialog::init())
        .plugin(tauri_plugin_opener::init())
        .manage(Pending { files: Mutex::new(args), ready: AtomicBool::new(false) })
        .manage(PrintJobs::default())
        .manage(NativeJobs::default())
        .invoke_handler(tauri::generate_handler![
            take_pending_files,
            read_file,
            write_file,
            license::license_status,
            license::license_install,
            license::license_clear,
            open_window,
            open_audience,
            sync_audience,
            close_audience,
            print_html,
            take_print,
            print_window,
            list_printers,
            list_fonts,
            print_native,
            native_render,
            quit_app,
            capture_screen,
            clipboard_text,
            clipboard_png
        ])
        .setup(|app| {
            let h = app.handle();
            // Windows/Linux: không có thanh menu trong cửa sổ (góp ý 20/12/2026 – lệnh trùng đã có ở thẻ Tệp, thanh trạng thái;
            // Cửa sổ mới, Toàn màn hình, Trợ giúp ở thanh tab tệp). macOS giữ menu hệ thống (nằm trên đỉnh màn hình, không chiếm chỗ cửa sổ)
            #[cfg(target_os = "macos")]
            {
                let menu = build_menu(h)?;
                app.set_menu(menu)?;
            }
            app.on_menu_event(|app, ev| on_menu(app, ev.id().as_ref()));
            make_window(h, "main", "", "P.Office", 1280.0, 820.0)?;
            Ok(())
        })
        .build(tauri::generate_context!())
        .expect("Không khởi động được P.Office");

    app.run(|_app, _ev| {
        // macOS: bấm đúp tệp trong Finder / kéo tệp vào biểu tượng Dock
        #[cfg(target_os = "macos")]
        if let tauri::RunEvent::Opened { urls } = &_ev {
            let files: Vec<String> = urls
                .iter()
                .filter_map(|u| u.to_file_path().ok())
                .map(|p| p.to_string_lossy().into_owned())
                .filter(|p| is_doc(p))
                .collect();
            deliver_files(_app, files);
        }
    });
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn decode() {
        assert_eq!(percent_decode("%2Fhome%2Fd%C5%A9ng%2FB%C3%A1o%20c%C3%A1o.docx"), "/home/dũng/Báo cáo.docx");
        assert_eq!(percent_decode("abc%2"), "abc%2");
        assert!(is_doc("/a/B.DOCX") && !is_doc("/a/b.pdf"));
    }
}
