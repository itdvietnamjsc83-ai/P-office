//! In trực tiếp tới máy in đã chọn và xuất PDF không qua hộp thoại in (góp ý chạy thử 1.0.0:
//! "chưa link với máy in của máy tính", "xuất PDF treo / hiện bảng không tắt được").
//!
//! - Danh sách máy in: macOS/Linux đọc CUPS (`lpstat`), Windows đọc máy in đã cài (PowerShell).
//! - Xuất PDF: dựng PDF từ chính WebView của cửa sổ in, đúng khổ giấy, lề 0
//!   (macOS: NSPrintOperation lưu ra tệp; Windows: WebView2 PrintToPdf; Linux: WebKitGTK in ra tệp).
//! - In trực tiếp: macOS/Linux dựng PDF tạm rồi gửi `lp` (có in hai mặt theo cạnh dài/ngắn);
//!   Windows gọi WebView2 Print với tên máy in và chế độ hai mặt, không mở hộp thoại.
//! Lỗi ở bất kỳ bước nào → giao diện quay về hộp thoại in của hệ điều hành.

use serde::{Deserialize, Serialize};
use std::process::Command;

#[derive(Serialize, Clone, Debug)]
pub struct PrinterInfo {
    pub name: String,
    pub label: String,
    #[serde(rename = "isDefault")]
    pub is_default: bool,
    /// cài đặt mặc định của máy in là in đen trắng (Windows: Get-PrintConfiguration Color; CUPS: ColorModel/print-color-mode mặc định)
    #[serde(skip_serializing_if = "Option::is_none")]
    pub mono: Option<bool>,
}

#[derive(Deserialize, Clone, Debug)]
#[serde(rename_all = "camelCase")]
pub struct NativeJob {
    /// "pdf" hoặc "print"
    pub mode: String,
    /// đường dẫn tệp PDF (chế độ pdf)
    pub path: Option<String>,
    /// tên máy in (chế độ print)
    pub printer: Option<String>,
    /// "one" | "long" | "short"
    pub duplex: String,
    pub w_mm: f64,
    pub h_mm: f64,
    pub title: String,
    /// in đen trắng (thang xám) – theo cài đặt máy in hoặc người dùng chọn ở bảng In
    #[serde(default)]
    pub mono: bool,
}

/// Kết quả trả về giao diện: đường dẫn PDF đã lưu, hoặc lời nhắn đã gửi tới máy in.
pub type Done = Box<dyn FnOnce(Result<String, String>) + Send + 'static>;

fn run(cmd: &str, args: &[&str]) -> Option<String> {
    let mut c = Command::new(cmd);
    c.args(args).env("LC_ALL", "C").env("LANG", "C").stdin(std::process::Stdio::null());
    #[cfg(windows)]
    {
        use std::os::windows::process::CommandExt;
        c.creation_flags(0x0800_0000); // CREATE_NO_WINDOW: không nháy cửa sổ dòng lệnh
    }
    let out = c.output().ok()?;
    if !out.status.success() && out.stdout.is_empty() {
        return None;
    }
    Some(String::from_utf8_lossy(&out.stdout).into_owned())
}

/// Danh sách máy in của máy tính (máy in mặc định đứng đầu).
pub fn list_printers() -> Vec<PrinterInfo> {
    let mut v: Vec<PrinterInfo> = Vec::new();
    #[cfg(not(windows))]
    {
        let names = run("lpstat", &["-e"])
            .filter(|s| !s.trim().is_empty())
            .map(|s| s.lines().map(|l| l.trim().to_string()).filter(|l| !l.is_empty()).collect::<Vec<_>>())
            .or_else(|| run("lpstat", &["-a"]).map(|s| s.lines().filter_map(|l| l.split_whitespace().next().map(str::to_string)).collect()))
            .unwrap_or_default();
        let def = run("lpstat", &["-d"])
            .and_then(|s| s.rsplit(':').next().map(|x| x.trim().to_string()))
            .unwrap_or_default();
        for n in names {
            let label = n.replace('_', " ");
            let mono = cups_mono(&n);
            v.push(PrinterInfo { is_default: n == def, label, name: n, mono });
        }
    }
    #[cfg(windows)]
    {
        // Mặc định|Màu|Tên – "Màu" = cài đặt mặc định của trình điều khiển máy in (Printing Preferences › Color/Grayscale)
        let ps = "[Console]::OutputEncoding=[System.Text.Encoding]::UTF8; Get-CimInstance -ClassName Win32_Printer | ForEach-Object { $c=''; try { $c=[string](Get-PrintConfiguration -PrinterName $_.Name -ErrorAction Stop).Color } catch {}; [string]$_.Default + '|' + $c + '|' + $_.Name }";
        if let Some(s) = run("powershell", &["-NoProfile", "-NonInteractive", "-Command", ps]) {
            for l in s.lines() {
                let mut it = l.trim().splitn(3, '|');
                if let (Some(d), Some(c), Some(n)) = (it.next(), it.next(), it.next()) {
                    if !n.is_empty() {
                        let mono = if c.eq_ignore_ascii_case("false") { Some(true) } else if c.eq_ignore_ascii_case("true") { Some(false) } else { None };
                        v.push(PrinterInfo { name: n.to_string(), label: n.to_string(), is_default: d.eq_ignore_ascii_case("true"), mono });
                    }
                }
            }
        }
    }
    v.sort_by_key(|p| !p.is_default);
    v
}

/// CUPS: lựa chọn mặc định (dấu *) của ColorModel / print-color-mode / ColorMode là thang xám → máy in đang đặt in đen trắng
#[cfg(not(windows))]
fn cups_mono(printer: &str) -> Option<bool> {
    let s = run("lpoptions", &["-p", printer, "-l"])?;
    for l in s.lines() {
        let key = l.split(['/', ':']).next().unwrap_or("").trim().to_ascii_lowercase();
        if !["colormodel", "print-color-mode", "colormode", "cmandresolution", "outputmode"].contains(&key.as_str()) {
            continue;
        }
        if let Some(sel) = l.split_whitespace().find(|w| w.starts_with('*')) {
            let v = sel.trim_start_matches('*').to_ascii_lowercase();
            return Some(v.contains("gray") || v.contains("grey") || v.contains("mono") || v.contains("black") || v == "k");
        }
    }
    None
}

/// macOS/Linux: gửi tệp PDF tới máy in qua CUPS. Tài liệu đã gồm đủ số bản (giao diện đã sắp trang).
#[cfg(not(windows))]
pub fn lp_print(pdf: &str, job: &NativeJob) -> Result<String, String> {
    let printer = job.printer.clone().unwrap_or_default();
    let sides = match job.duplex.as_str() {
        "long" => "sides=two-sided-long-edge",
        "short" => "sides=two-sided-short-edge",
        _ => "sides=one-sided",
    };
    let mut args: Vec<&str> = Vec::new();
    if !printer.is_empty() {
        args.extend(["-d", printer.as_str()]);
    }
    args.extend(["-t", job.title.as_str(), "-o", sides]);
    if job.mono {
        args.extend(["-o", "print-color-mode=monochrome", "-o", "ColorModel=Gray"]);
    }
    args.push(pdf);
    let out = Command::new("lp").args(&args).env("LC_ALL", "C").stdin(std::process::Stdio::null()).output().map_err(|e| format!("Không chạy được lệnh in (lp): {e}"))?;
    if out.status.success() {
        Ok(format!("Đã gửi tới máy in {}", if printer.is_empty() { "mặc định".to_string() } else { printer.replace('_', " ") }))
    } else {
        Err(String::from_utf8_lossy(&out.stderr).trim().to_string())
    }
}

/// Tệp PDF tạm cho lệnh in trực tiếp (macOS/Linux)
#[cfg(not(windows))]
pub fn temp_pdf(id: &str) -> String {
    std::env::temp_dir().join(format!("poffice-in-{id}.pdf")).to_string_lossy().into_owned()
}

#[cfg(target_os = "macos")]
const MM_PT: f64 = 72.0 / 25.4;

/* ===================== macOS ===================== */
#[cfg(target_os = "macos")]
mod mac {
    use super::{Done, NativeJob, MM_PT};
    use objc2::rc::Retained;
    use objc2::runtime::{AnyObject, NSObject};
    use objc2::{define_class, msg_send, sel, AllocAnyThread, DefinedClass};
    use objc2_app_kit::{NSPaperOrientation, NSPrintInfo, NSPrintJobSavingURL, NSPrintOperation, NSPrintSaveJob, NSPrintingPaginationMode, NSWindow};
    use objc2_foundation::{NSSize, NSString, NSURL};
    use objc2_web_kit::WKWebView;
    use std::cell::RefCell;
    use std::ffi::c_void;

    pub struct Ivars {
        done: RefCell<Option<Box<dyn FnOnce(bool)>>>,
    }

    define_class!(
        #[unsafe(super(NSObject))]
        #[name = "POfficePrintDelegate"]
        #[ivars = Ivars]
        pub struct PrintDelegate;

        impl PrintDelegate {
            #[unsafe(method(printOperationDidRun:success:contextInfo:))]
            fn did_run(&self, _op: &NSPrintOperation, success: bool, _ctx: *mut c_void) {
                if let Some(f) = self.ivars().done.borrow_mut().take() {
                    f(success);
                }
            }
        }
    );

    impl PrintDelegate {
        fn new(done: Box<dyn FnOnce(bool)>) -> Retained<Self> {
            let this = Self::alloc().set_ivars(Ivars { done: RefCell::new(Some(done)) });
            unsafe { msg_send![super(this), init] }
        }
        fn pending(&self) -> bool {
            self.ivars().done.borrow().is_some()
        }
    }

    thread_local! {
        // giữ đối tượng ủy quyền sống tới khi lệnh in báo xong (NSPrintOperation không giữ nó)
        static LIVE: RefCell<Vec<Retained<PrintDelegate>>> = const { RefCell::new(Vec::new()) };
    }

    /// Dựng PDF từ WKWebView ra `path` (chạy trên luồng chính, trong with_webview).
    pub unsafe fn render_pdf(webview: *mut c_void, ns_window: *mut c_void, job: &NativeJob, path: &str, done: Done) {
        let wk: &WKWebView = &*(webview as *const WKWebView);
        let win: &NSWindow = &*(ns_window as *const NSWindow);
        // printOperationWithPrintInfo: chỉ có từ macOS 11 – máy cũ hơn quay về hộp thoại in (không gọi để tránh lỗi bộ chọn)
        let can: bool = msg_send![wk, respondsToSelector: sel!(printOperationWithPrintInfo:)];
        if !can {
            done(Err("macOS này chưa hỗ trợ in/xuất PDF trực tiếp (cần macOS 11 trở lên)".into()));
            return;
        }
        let info = NSPrintInfo::new();
        let (w, h) = (job.w_mm * MM_PT, job.h_mm * MM_PT);
        info.setOrientation(if w > h { NSPaperOrientation::Landscape } else { NSPaperOrientation::Portrait });
        info.setPaperSize(NSSize::new(w, h));
        info.setTopMargin(0.0);
        info.setBottomMargin(0.0);
        info.setLeftMargin(0.0);
        info.setRightMargin(0.0);
        info.setHorizontallyCentered(false);
        info.setVerticallyCentered(false);
        info.setHorizontalPagination(NSPrintingPaginationMode::Fit);
        info.setVerticalPagination(NSPrintingPaginationMode::Automatic);
        info.setJobDisposition(NSPrintSaveJob);
        let url = NSURL::fileURLWithPath(&NSString::from_str(path));
        let obj: &AnyObject = &url;
        info.dictionary().insert(NSPrintJobSavingURL, obj);

        let op = wk.printOperationWithPrintInfo(&info);
        op.setShowsPrintPanel(false);
        op.setShowsProgressPanel(false);
        // WKWebView: khung của view in mặc định 0×0 → trang trắng; đặt bằng khung webview
        if let Some(v) = op.view() {
            v.setFrame(wk.bounds());
        }
        let p = path.to_string();
        let delegate = PrintDelegate::new(Box::new(move |ok| {
            if ok {
                done(Ok(p))
            } else {
                done(Err("Không tạo được tệp PDF".into()))
            }
        }));
        LIVE.with(|l| {
            let mut l = l.borrow_mut();
            l.retain(|d| d.pending());
            l.push(delegate.clone());
        });
        let d: &AnyObject = &delegate;
        op.runOperationModalForWindow_delegate_didRunSelector_contextInfo(win, Some(d), Some(sel!(printOperationDidRun:success:contextInfo:)), std::ptr::null_mut());
    }
}

/* ===================== Linux ===================== */
#[cfg(target_os = "linux")]
mod gtk_print {
    use super::{Done, NativeJob};
    use std::cell::RefCell;
    use std::rc::Rc;
    use webkit2gtk::PrintOperationExt;

    /// Máy in ảo "In ra tệp" của GTK: tên được dịch theo ngôn ngữ máy (miền dịch gtk30)
    fn file_printer() -> String {
        glib::dgettext(Some("gtk30"), "Print to File").to_string()
    }

    pub fn render_pdf(web: webkit2gtk::WebView, job: &NativeJob, path: &str, done: Done) {
        let settings = gtk::PrintSettings::new();
        settings.set_printer(&file_printer());
        let uri = glib::filename_to_uri(path, None).map(|u| u.to_string()).unwrap_or_else(|_| format!("file://{path}"));
        settings.set("output-uri", Some(&uri));
        settings.set("output-file-format", Some("pdf"));
        settings.set_n_copies(1);
        let setup = gtk::PageSetup::new();
        let paper = gtk::PaperSize::new_custom("poffice", "P.Office", job.w_mm, job.h_mm, gtk::Unit::Mm);
        setup.set_paper_size(&paper);
        setup.set_orientation(gtk::PageOrientation::Portrait);
        setup.set_top_margin(0.0, gtk::Unit::Mm);
        setup.set_bottom_margin(0.0, gtk::Unit::Mm);
        setup.set_left_margin(0.0, gtk::Unit::Mm);
        setup.set_right_margin(0.0, gtk::Unit::Mm);
        let op = webkit2gtk::PrintOperation::new(&web);
        op.set_print_settings(&settings);
        op.set_page_setup(&setup);
        let cb: Rc<RefCell<Option<Done>>> = Rc::new(RefCell::new(Some(done)));
        let failed = Rc::new(RefCell::new(None::<String>));
        {
            let failed = failed.clone();
            op.connect_failed(move |_, e| {
                *failed.borrow_mut() = Some(e.to_string());
            });
        }
        let p = path.to_string();
        op.connect_finished(move |_| {
            if let Some(f) = cb.borrow_mut().take() {
                match failed.borrow().clone() {
                    Some(e) => f(Err(e)),
                    None => f(Ok(p.clone())),
                }
            }
        });
        op.print();
    }
}

/* ===================== Windows ===================== */
#[cfg(windows)]
mod win {
    use super::{Done, NativeJob};
    use webview2_com::Microsoft::Web::WebView2::Win32::*;
    use webview2_com::{PrintCompletedHandler, PrintToPdfCompletedHandler};
    use windows_core::{Interface, HSTRING};

    unsafe fn settings(env: &ICoreWebView2Environment, job: &NativeJob) -> windows_core::Result<ICoreWebView2PrintSettings> {
        let env6: ICoreWebView2Environment6 = env.cast()?;
        let s = env6.CreatePrintSettings()?;
        s.SetOrientation(COREWEBVIEW2_PRINT_ORIENTATION_PORTRAIT)?;
        s.SetPageWidth(job.w_mm / 25.4)?;
        s.SetPageHeight(job.h_mm / 25.4)?;
        s.SetMarginTop(0.0)?;
        s.SetMarginBottom(0.0)?;
        s.SetMarginLeft(0.0)?;
        s.SetMarginRight(0.0)?;
        s.SetScaleFactor(1.0)?;
        s.SetShouldPrintBackgrounds(true)?;
        s.SetShouldPrintHeaderAndFooter(false)?;
        Ok(s)
    }

    pub unsafe fn render(controller: &ICoreWebView2Controller, env: &ICoreWebView2Environment, job: &NativeJob, done: Done) -> Result<(), String> {
        let core = controller.CoreWebView2().map_err(|e| e.to_string())?;
        let s = settings(env, job).map_err(|e| e.to_string())?;
        if job.mode == "pdf" {
            let path = job.path.clone().unwrap_or_default();
            let wv7: ICoreWebView2_7 = core.cast().map_err(|e| format!("WebView2 quá cũ, chưa hỗ trợ xuất PDF: {e}"))?;
            let p = path.clone();
            wv7.PrintToPdf(
                &HSTRING::from(path),
                &s,
                &PrintToPdfCompletedHandler::create(Box::new(move |res, ok| {
                    if res.is_ok() && ok {
                        done(Ok(p));
                    } else {
                        done(Err("Không tạo được tệp PDF".into()));
                    }
                    Ok(())
                })),
            )
            .map_err(|e| e.to_string())
        } else {
            let s2: ICoreWebView2PrintSettings2 = s.cast().map_err(|e| e.to_string())?;
            let printer = job.printer.clone().unwrap_or_default();
            if !printer.is_empty() {
                s2.SetPrinterName(&HSTRING::from(printer.as_str())).map_err(|e| e.to_string())?;
            }
            s2.SetCopies(1).map_err(|e| e.to_string())?;
            if job.mono {
                s2.SetColorMode(COREWEBVIEW2_PRINT_COLOR_MODE_GRAYSCALE).map_err(|e| e.to_string())?;
            }
            s2.SetDuplex(match job.duplex.as_str() {
                "long" => COREWEBVIEW2_PRINT_DUPLEX_TWO_SIDED_LONG_EDGE,
                "short" => COREWEBVIEW2_PRINT_DUPLEX_TWO_SIDED_SHORT_EDGE,
                _ => COREWEBVIEW2_PRINT_DUPLEX_ONE_SIDED,
            })
            .map_err(|e| e.to_string())?;
            let wv16: ICoreWebView2_16 = core.cast().map_err(|e| format!("WebView2 quá cũ, chưa hỗ trợ in trực tiếp: {e}"))?;
            wv16.Print(
                &s,
                &PrintCompletedHandler::create(Box::new(move |res, status| {
                    if res.is_ok() && status == COREWEBVIEW2_PRINT_STATUS_SUCCEEDED {
                        done(Ok(format!("Đã gửi tới máy in {printer}")));
                    } else if status == COREWEBVIEW2_PRINT_STATUS_PRINTER_UNAVAILABLE {
                        done(Err(format!("Máy in {printer} không sẵn sàng")));
                    } else {
                        done(Err("Không gửi được tới máy in".into()));
                    }
                    Ok(())
                })),
            )
            .map_err(|e| e.to_string())
        }
    }
}

/// Dựng PDF / in trực tiếp từ WebView của cửa sổ in. Gọi `done` đúng một lần khi xong hoặc lỗi.
pub fn render<R: tauri::Runtime>(window: &tauri::WebviewWindow<R>, job: NativeJob, id: &str, done: Done) -> Result<(), String> {
    // macOS/Linux in trực tiếp = dựng PDF tạm rồi gửi lp
    #[cfg(not(windows))]
    let (pdf_path, done): (String, Done) = if job.mode == "pdf" {
        (job.path.clone().unwrap_or_default(), done)
    } else {
        let tmp = temp_pdf(id);
        let j = job.clone();
        let t = tmp.clone();
        (
            tmp,
            Box::new(move |r: Result<String, String>| {
                // hàm này chạy trên luồng chính; máy in mạng chậm thì `lp` chờ lâu, không được giữ cả phần mềm lại
                std::thread::spawn(move || {
                    let res = r.and_then(|_| lp_print(&t, &j));
                    let _ = std::fs::remove_file(&t);
                    done(res)
                });
            }),
        )
    };
    #[cfg(windows)]
    let _ = id;
    #[cfg(target_os = "macos")]
    {
        let j = job.clone();
        return window
            .with_webview(move |wv| unsafe { mac::render_pdf(wv.inner(), wv.ns_window(), &j, &pdf_path, done) })
            .map_err(|e| e.to_string());
    }
    #[cfg(target_os = "linux")]
    {
        let j = job.clone();
        return window.with_webview(move |wv| gtk_print::render_pdf(wv.inner(), &j, &pdf_path, done)).map_err(|e| e.to_string());
    }
    #[cfg(windows)]
    {
        let j = job.clone();
        return window
            .with_webview(move |wv| unsafe {
                let ctl = wv.controller();
                let env = wv.environment();
                // lỗi khi gọi (WebView2 cũ…) thì báo ngay qua done để giao diện quay về hộp thoại in
                let slot = std::sync::Arc::new(std::sync::Mutex::new(Some(done)));
                let s2 = slot.clone();
                let once: Done = Box::new(move |r| {
                    if let Some(f) = s2.lock().unwrap().take() {
                        f(r)
                    }
                });
                if let Err(e) = win::render(&ctl, &env, &j, once) {
                    if let Some(f) = slot.lock().unwrap().take() {
                        f(Err(e));
                    }
                }
            })
            .map_err(|e| e.to_string());
    }
    #[allow(unreachable_code)]
    Err("Hệ điều hành chưa hỗ trợ".into())
}
