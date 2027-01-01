//! Danh sách phông đã cài trên máy (góp ý chạy thử 1.0.0: "kế thừa bộ font như trong Word").
//! macOS: NSFontManager (luồng chính); Windows: InstalledFontCollection qua PowerShell;
//! Linux: fontconfig (fc-list). Giao diện cộng thêm phông của tài liệu đang mở (shell/fonts.ts).

#[cfg(not(target_os = "macos"))]
fn run(cmd: &str, args: &[&str]) -> Option<String> {
    let mut c = std::process::Command::new(cmd);
    c.args(args);
    #[cfg(windows)]
    {
        use std::os::windows::process::CommandExt;
        c.creation_flags(0x0800_0000); // CREATE_NO_WINDOW
    }
    let out = c.output().ok()?;
    out.status.success().then(|| String::from_utf8_lossy(&out.stdout).into_owned())
}

/// Tên họ phông (family), không trùng, chưa sắp xếp (giao diện tự xếp theo tiếng Việt).
#[cfg(target_os = "linux")]
pub fn families() -> Vec<String> {
    let mut v: Vec<String> = run("fc-list", &[":", "family"])
        .map(|s| s.lines().filter_map(|l| l.split(',').next()).map(|x| x.trim().replace("\\-", "-")).filter(|x| !x.is_empty()).collect())
        .unwrap_or_default();
    v.sort();
    v.dedup();
    v
}

#[cfg(windows)]
pub fn families() -> Vec<String> {
    let ps = "[Console]::OutputEncoding=[System.Text.Encoding]::UTF8; Add-Type -AssemblyName System.Drawing; (New-Object System.Drawing.Text.InstalledFontCollection).Families | ForEach-Object { $_.Name }";
    let mut v: Vec<String> = run("powershell", &["-NoProfile", "-NonInteractive", "-Command", ps])
        .map(|s| s.lines().map(|l| l.trim().to_string()).filter(|l| !l.is_empty()).collect())
        .unwrap_or_default();
    v.sort();
    v.dedup();
    v
}

/// macOS: NSFontManager chỉ dùng được trên luồng chính.
#[cfg(target_os = "macos")]
pub fn families_main_thread() -> Vec<String> {
    use objc2::MainThreadMarker;
    use objc2_app_kit::NSFontManager;
    let Some(mtm) = MainThreadMarker::new() else { return Vec::new() };
    let fm = NSFontManager::sharedFontManager(mtm);
    let arr = fm.availableFontFamilies();
    let mut v: Vec<String> = arr.iter().map(|s| s.to_string()).filter(|s| !s.starts_with('.')).collect();
    v.sort();
    v.dedup();
    v
}
