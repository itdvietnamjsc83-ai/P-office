//! Giấy phép dùng thử (kế hoạch Mục 7.12): có giấy phép mới ghi được tệp, không có thì chỉ xem.
//!
//! Máy chủ cấp phép (license-server/) ký giấy phép bằng khóa riêng Ed25519; ở đây chỉ có khóa công khai nên
//! không tự tạo được giấy phép. Giao diện gọi máy chủ (ui/src/shell/license.ts), phần này kiểm tra và quyết định.
//! Bản dựng không đặt PO_LICENSE_PUBKEY (máy lập trình, kiểm thử) thì không đòi giấy phép.

use std::path::PathBuf;
use std::sync::{Mutex, OnceLock};
use std::time::{Duration, Instant, SystemTime, UNIX_EPOCH};

use base64::engine::general_purpose::{STANDARD, URL_SAFE_NO_PAD};
use base64::Engine;
use ed25519_dalek::{Signature, VerifyingKey};
use serde::{Deserialize, Serialize};
use sha2::{Digest, Sha256};
use tauri::{AppHandle, Manager, Runtime};

const PUBKEY: Option<&str> = option_env!("PO_LICENSE_PUBKEY");
const URL: Option<&str> = option_env!("PO_LICENSE_URL");
const DAY: i64 = 86_400;
/// Hết hạn khi đang làm dở: vẫn lưu được trong lần chạy này, tối đa 24 giờ.
const GRACE: Duration = Duration::from_secs(86_400);

pub const DENIED: &str = "P.Office đang ở chế độ xem. Nhập mã kích hoạt để sửa và lưu tệp";

#[derive(Clone, Debug, Deserialize)]
struct Payload {
    v: u32,
    #[serde(default)]
    name: String,
    dev: String,
    iat: i64,
    exp: i64,
    /// số giây phải hỏi lại máy chủ
    chk: i64,
    /// số giây được dùng khi không hỏi lại được
    off: i64,
}

#[derive(Clone, Copy, Debug, PartialEq, Serialize)]
#[serde(rename_all = "lowercase")]
enum State {
    Ok,
    /// chưa có giấy phép
    None,
    /// giấy phép sai chữ ký hoặc hỏng
    Invalid,
    /// giấy phép của máy khác
    Device,
    /// quá hạn dùng
    Expired,
    /// quá lâu chưa hỏi lại máy chủ
    Offline,
    /// đồng hồ máy chạy lùi hoặc sai
    Clock,
}

#[derive(Default, Deserialize, Serialize)]
struct Stored {
    #[serde(default)]
    token: String,
    /// lần gần nhất ứng dụng chạy (giây Unix), để nhận ra đồng hồ bị vặn lùi
    #[serde(default)]
    seen: i64,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct Status {
    required: bool,
    can_write: bool,
    state: State,
    name: String,
    expires: i64,
    /// đã tới lúc hỏi lại máy chủ
    stale: bool,
    device: String,
    device_name: String,
    platform: &'static str,
    url: &'static str,
    token: String,
}

/// Lần gần nhất giấy phép còn hiệu lực trong lần chạy này.
static LAST_OK: Mutex<Option<Instant>> = Mutex::new(None);
static DEVICE: OnceLock<String> = OnceLock::new();

pub fn required() -> bool {
    PUBKEY.is_some_and(|k| !k.is_empty())
}

fn now() -> i64 {
    SystemTime::now().duration_since(UNIX_EPOCH).map(|d| d.as_secs() as i64).unwrap_or(0)
}

/// Kiểm tra chữ ký rồi mới đọc nội dung.
fn read_token(key: &str, token: &str) -> Option<Payload> {
    let (head, sig) = token.split_once('.')?;
    let key: [u8; 32] = STANDARD.decode(key).ok()?.try_into().ok()?;
    let sig: [u8; 64] = URL_SAFE_NO_PAD.decode(sig).ok()?.try_into().ok()?;
    VerifyingKey::from_bytes(&key).ok()?.verify_strict(head.as_bytes(), &Signature::from_bytes(&sig)).ok()?;
    let p: Payload = serde_json::from_slice(&URL_SAFE_NO_PAD.decode(head).ok()?).ok()?;
    (p.v == 1).then_some(p)
}

fn check(key: &str, st: &Stored, device: &str, now: i64) -> (State, Option<Payload>) {
    if st.token.is_empty() {
        return (State::None, None);
    }
    let Some(p) = read_token(key, &st.token) else {
        return (State::Invalid, None);
    };
    let s = if p.dev != device {
        State::Device
    } else if now < p.iat - DAY || now < st.seen - DAY {
        State::Clock
    } else if now >= p.exp {
        State::Expired
    } else if now >= p.iat + p.off {
        State::Offline
    } else {
        State::Ok
    };
    (s, Some(p))
}

/* ---------------- nơi cất và mã thiết bị ---------------- */

fn file<R: Runtime>(app: &AppHandle<R>, name: &str) -> Option<PathBuf> {
    let dir = app.path().app_data_dir().ok()?;
    std::fs::create_dir_all(&dir).ok()?;
    Some(dir.join(name))
}

fn load<R: Runtime>(app: &AppHandle<R>) -> Stored {
    file(app, "license.json").and_then(|f| std::fs::read(f).ok()).and_then(|b| serde_json::from_slice(&b).ok()).unwrap_or_default()
}

fn store<R: Runtime>(app: &AppHandle<R>, st: &Stored) -> Result<(), String> {
    let f = file(app, "license.json").ok_or("Không tạo được thư mục dữ liệu của P.Office")?;
    std::fs::write(f, serde_json::to_vec(st).unwrap_or_default()).map_err(|e| format!("Không cất được giấy phép: {e}"))
}

#[cfg(target_os = "linux")]
fn machine_id() -> Option<String> {
    std::fs::read_to_string("/etc/machine-id").ok()
}

#[cfg(target_os = "macos")]
fn machine_id() -> Option<String> {
    let out = std::process::Command::new("/usr/sbin/ioreg").args(["-rd1", "-c", "IOPlatformExpertDevice"]).output().ok()?;
    let s = String::from_utf8_lossy(&out.stdout).into_owned();
    s.lines().find(|l| l.contains("IOPlatformUUID"))?.split('"').nth(3).map(str::to_owned)
}

#[cfg(target_os = "windows")]
fn machine_id() -> Option<String> {
    use std::os::windows::process::CommandExt;
    const CREATE_NO_WINDOW: u32 = 0x0800_0000;
    let out = std::process::Command::new("reg")
        .args(["query", r"HKLM\SOFTWARE\Microsoft\Cryptography", "/v", "MachineGuid", "/reg:64"])
        .creation_flags(CREATE_NO_WINDOW)
        .output()
        .ok()?;
    let s = String::from_utf8_lossy(&out.stdout).into_owned();
    s.lines().find(|l| l.contains("MachineGuid"))?.split_whitespace().last().map(str::to_owned)
}

/// Di động không cho đọc số máy: dùng mã ngẫu nhiên cất trong dữ liệu ứng dụng.
#[cfg(not(any(target_os = "linux", target_os = "macos", target_os = "windows")))]
fn machine_id() -> Option<String> {
    None
}

fn random_id<R: Runtime>(app: &AppHandle<R>) -> String {
    let f = file(app, "device-id");
    if let Some(s) = f.as_ref().and_then(|f| std::fs::read_to_string(f).ok()).filter(|s| s.trim().len() >= 32) {
        return s;
    }
    let mut b = [0u8; 16];
    let _ = getrandom::fill(&mut b);
    let s = hex(&b);
    if let Some(f) = f {
        let _ = std::fs::write(f, &s);
    }
    s
}

fn hex(b: &[u8]) -> String {
    b.iter().map(|x| format!("{x:02x}")).collect()
}

/// Mã thiết bị gửi máy chủ: mã băm, không suy ngược ra số máy.
fn device<R: Runtime>(app: &AppHandle<R>) -> String {
    DEVICE
        .get_or_init(|| {
            let raw = machine_id().map(|s| s.trim().to_owned()).filter(|s| !s.is_empty()).unwrap_or_else(|| random_id(app).trim().to_owned());
            hex(&Sha256::digest(format!("poffice-device:{raw}"))[..16])
        })
        .clone()
}

fn device_name<R: Runtime>(app: &AppHandle<R>) -> String {
    // Android: tên hãng và đời máy do MainActivity ghi (keepDeviceId)
    if cfg!(target_os = "android") {
        return file(app, "device-name").and_then(|f| std::fs::read_to_string(f).ok()).map(|s| s.trim().to_owned()).unwrap_or_default();
    }
    let n = std::env::var("COMPUTERNAME").ok().or_else(|| std::fs::read_to_string("/etc/hostname").ok());
    #[cfg(target_os = "macos")]
    let n = n.or_else(|| {
        let o = std::process::Command::new("/usr/sbin/scutil").args(["--get", "ComputerName"]).output().ok()?;
        String::from_utf8(o.stdout).ok()
    });
    n.map(|s| s.trim().to_owned()).unwrap_or_default()
}

/* ---------------- quyết định ---------------- */

fn current<R: Runtime>(app: &AppHandle<R>) -> (Stored, State, Option<Payload>) {
    let mut st = load(app);
    let t = now();
    let (s, p) = check(PUBKEY.unwrap_or_default(), &st, &device(app), t);
    if s == State::Ok {
        *LAST_OK.lock().unwrap() = Some(Instant::now());
        // ghi mốc thời gian thưa thôi, không ghi mỗi lần lưu tệp
        if t > st.seen + 3600 {
            st.seen = t;
            let _ = store(app, &st);
        }
    }
    (st, s, p)
}

fn in_grace() -> bool {
    LAST_OK.lock().unwrap().is_some_and(|t| t.elapsed() < GRACE)
}

/// Có được ghi tệp không: mọi lệnh ghi tài liệu phải hỏi hàm này trước.
pub fn can_write<R: Runtime>(app: &AppHandle<R>) -> bool {
    !required() || current(app).1 == State::Ok || in_grace()
}

fn status<R: Runtime>(app: &AppHandle<R>) -> Status {
    let need = required();
    let (st, state, p) = if need { current(app) } else { (Stored::default(), State::Ok, None) };
    Status {
        required: need,
        can_write: !need || state == State::Ok || in_grace(),
        state,
        stale: p.as_ref().is_some_and(|p| now() >= p.iat + p.chk),
        expires: p.as_ref().map_or(0, |p| p.exp),
        name: p.map(|p| p.name).unwrap_or_default(),
        device: if need { device(app) } else { String::new() },
        device_name: if need { device_name(app) } else { String::new() },
        platform: std::env::consts::OS,
        url: URL.unwrap_or_default(),
        token: st.token,
    }
}

#[tauri::command]
pub fn license_status<R: Runtime>(app: AppHandle<R>) -> Status {
    status(&app)
}

/// Cất giấy phép vừa nhận từ máy chủ; giấy phép không dùng được ở máy này thì giữ giấy phép cũ.
#[tauri::command]
pub fn license_install<R: Runtime>(app: AppHandle<R>, token: String) -> Result<Status, String> {
    let t = now();
    let st = Stored { token, seen: t };
    match check(PUBKEY.unwrap_or_default(), &st, &device(&app), t).0 {
        State::Ok => store(&app, &st)?,
        State::Clock | State::Offline => return Err("Ngày giờ của máy không đúng. Chỉnh lại ngày giờ rồi kích hoạt lại".into()),
        State::Expired => return Err("Giấy phép đã hết hạn".into()),
        _ => return Err("Giấy phép không hợp lệ".into()),
    }
    Ok(status(&app))
}

/// Máy chủ báo mã đã thu hồi hoặc máy đã bị gỡ: bỏ giấy phép (tệp đang sửa dở vẫn lưu được trong lần chạy này).
#[tauri::command]
pub fn license_clear<R: Runtime>(app: AppHandle<R>) -> Result<Status, String> {
    store(&app, &Stored { token: String::new(), seen: now() })?;
    Ok(status(&app))
}

#[cfg(test)]
mod tests {
    use super::*;
    use ed25519_dalek::{Signer, SigningKey};

    const T: i64 = 1_800_000_000;
    fn key() -> SigningKey {
        SigningKey::from_bytes(&[7; 32])
    }
    fn public() -> String {
        STANDARD.encode(key().verifying_key().to_bytes())
    }
    fn token(dev: &str, iat: i64, exp: i64) -> String {
        let head = URL_SAFE_NO_PAD.encode(format!(r#"{{"v":1,"lic":"x","name":"Ánh","dev":"{dev}","iat":{iat},"exp":{exp},"chk":604800,"off":1209600}}"#));
        let sig = URL_SAFE_NO_PAD.encode(key().sign(head.as_bytes()).to_bytes());
        format!("{head}.{sig}")
    }
    fn state(token: String, seen: i64, now: i64) -> State {
        check(&public(), &Stored { token, seen }, "may-a", now).0
    }

    #[test]
    fn valid_then_offline_then_expired() {
        let t = token("may-a", T, T + 30 * DAY);
        assert_eq!(state(t.clone(), T, T), State::Ok);
        assert_eq!(state(t.clone(), T, T + 14 * DAY - 1), State::Ok);
        assert_eq!(state(t.clone(), T, T + 14 * DAY), State::Offline);
        assert_eq!(state(t, T, T + 30 * DAY), State::Expired);
    }
    #[test]
    fn missing_other_device_and_clock_back() {
        assert_eq!(state(String::new(), 0, T), State::None);
        assert_eq!(state(token("may-b", T, T + DAY), T, T), State::Device);
        assert_eq!(state(token("may-a", T, T + 30 * DAY), T, T - 2 * DAY), State::Clock);
        assert_eq!(state(token("may-a", T, T + 30 * DAY), T + 10 * DAY, T + 5 * DAY), State::Clock);
    }
    #[test]
    fn forged_or_broken_is_invalid() {
        let t = token("may-a", T, T + DAY);
        let (_, sig) = t.split_once('.').unwrap();
        let other = token("may-a", T, T + 999 * DAY);
        let (head, _) = other.split_once('.').unwrap();
        assert_eq!(state(format!("{head}.{sig}"), T, T), State::Invalid);
        for bad in ["x", "a.b", ".", "a.b.c"] {
            assert_eq!(state(bad.into(), T, T), State::Invalid);
        }
        assert_eq!(check("", &Stored { token: t, seen: T }, "may-a", T).0, State::Invalid);
    }
    /// Giấy phép do chính máy chủ (license-server) ký, tạo bằng: node license-server/scripts/sample-token.mjs
    #[test]
    fn reads_token_signed_by_server() {
        let p = read_token(include_str!("../tests/server-pubkey.txt").trim(), include_str!("../tests/server-token.txt").trim()).unwrap();
        assert_eq!(p.name, "Nguyễn Văn Ánh");
        assert_eq!(p.dev, "a".repeat(32));
        assert_eq!((p.chk, p.off), (DAY, 14 * DAY));
    }
}
