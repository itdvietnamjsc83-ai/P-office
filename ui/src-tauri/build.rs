/// Gói phát hành (PO_LICENSE_BUILD=1) đòi giấy phép: khóa công khai và địa chỉ máy chủ lấy từ license.conf
/// (hoặc biến môi trường cùng tên khi thử). Thiếu thì dừng dựng, không để lọt bản sửa được tự do.
/// Bản lập trình, kiểm thử không đặt PO_LICENSE_BUILD thì không đòi giấy phép.
fn license() {
    println!("cargo:rerun-if-changed=license.conf");
    for k in ["PO_LICENSE_BUILD", "PO_LICENSE_PUBKEY", "PO_LICENSE_URL"] {
        println!("cargo:rerun-if-env-changed={k}");
    }
    let env = |k: &str| std::env::var(k).ok().map(|v| v.trim().to_owned()).filter(|v| !v.is_empty());
    if env("PO_LICENSE_BUILD").is_none() {
        // để trống tường minh: biến môi trường còn sót trên máy dựng không tự bật giấy phép
        println!("cargo:rustc-env=PO_LICENSE_PUBKEY=");
        println!("cargo:rustc-env=PO_LICENSE_URL=");
        return;
    }
    let conf = std::fs::read_to_string("license.conf").unwrap_or_default();
    for k in ["PO_LICENSE_PUBKEY", "PO_LICENSE_URL"] {
        let file = conf.lines().find_map(|l| l.strip_prefix(k)?.trim_start().strip_prefix('=')).map(|v| v.trim().to_owned()).filter(|v| !v.is_empty());
        match env(k).or(file) {
            Some(v) => println!("cargo:rustc-env={k}={v}"),
            None => panic!("Thiếu {k} trong ui/src-tauri/license.conf: chưa dựng được bản có cấp phép"),
        }
    }
}

fn main() {
    license();
    tauri_build::build()
}
