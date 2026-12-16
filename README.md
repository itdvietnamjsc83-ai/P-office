# P.OFFICE

Bộ phần mềm văn phòng thương hiệu riêng: **P.Office Writer**, **P.Office Sheet**, **P.Office Slide** và P.Office Center.

**Tải bản chạy thử 1.0.0** (macOS .dmg, Windows .msi/.exe, Linux .AppImage/.deb): mục [Releases](../../releases) của kho. Cách cài và dùng: [docs/HUONG_DAN_SU_DUNG.md](docs/HUONG_DAN_SU_DUNG.md).

| Thư mục | Nội dung |
|---|---|
| `ui/` | Mã nguồn ứng dụng (React 18 + TypeScript + Vite 5), bộ đọc/ghi DOCX/XLSX/PPTX, kiểm thử (`ui/tests`) |
| `ui/src-tauri/` | Vỏ ứng dụng máy tính Tauri 2 (Rust): cửa sổ, menu, liên kết đuôi tệp, đọc/ghi tệp, in, chụp màn hình |
| `ke-hoach/` | Kế hoạch xây dựng (dự thảo mới nhất: 3.12). Không ghi đè, mỗi lần sửa lưu dự thảo mới |
| `cong-cu-ke-hoach/` | Script sinh file kế hoạch Word (`build.py`, `content.py`) |
| `docs/` | Hướng dẫn sử dụng, bảng phím tắt, báo cáo kiểm thử (`docs/kiem-thu/`) |
| `KE_HOACH_TRIEN_KHAI.md` | Lộ trình 6 đợt của bản 1.0 và nhật ký tiến độ |

## Dựng từ mã nguồn

```bash
cd ui
npm ci
npm run dev            # bản web, http://localhost:5173
npm test               # Vitest + Playwright (cần python3 openpyxl python-docx python-pptx, LibreOffice)
npm run tauri build    # gói cài đặt cho máy đang dùng (cần Rust), kết quả ở src-tauri/target/release/bundle/
```

GitHub Actions:

- `build.yml` chạy mỗi lần đẩy lên `main`: kiểm tra TypeScript, build, toàn bộ kiểm thử, lưu `dist/` và kết quả kiểm thử thành artifact.
- `release.yml` dựng gói cài đặt cho macOS, Windows, Linux khi đẩy nhãn `v*` hoặc chạy tay, rồi đưa lên GitHub Release.
