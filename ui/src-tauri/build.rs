fn main() {
    // Gói phát hành có cấp phép (PO_LICENSE_REQUIRED=1) mà thiếu khóa hoặc địa chỉ máy chủ thì dừng, không ra bản sửa được tự do
    println!("cargo:rerun-if-env-changed=PO_LICENSE_REQUIRED");
    println!("cargo:rerun-if-env-changed=PO_LICENSE_PUBKEY");
    println!("cargo:rerun-if-env-changed=PO_LICENSE_URL");
    let set = |k: &str| std::env::var(k).is_ok_and(|v| !v.trim().is_empty());
    if set("PO_LICENSE_REQUIRED") && !(set("PO_LICENSE_PUBKEY") && set("PO_LICENSE_URL")) {
        panic!("Thiếu PO_LICENSE_PUBKEY hoặc PO_LICENSE_URL cho bản có cấp phép");
    }
    tauri_build::build()
}
