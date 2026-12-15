# P.OFFICE

Bộ phần mềm văn phòng thương hiệu riêng: **P.Office Writer**, **P.Office Sheet**, **P.Office Slide** và P.Office Center.

| Thư mục | Nội dung |
|---|---|
| `ui/` | Mã nguồn giao diện (React 18 + TypeScript + Vite 5). Bản hiện tại: 0.5 (đang bổ sung theo góp ý 15/12) |
| `ke-hoach/` | Kế hoạch xây dựng (dự thảo mới nhất: 3.2). Không ghi đè, mỗi lần sửa lưu dự thảo mới |
| `cong-cu-ke-hoach/` | Script sinh file kế hoạch Word (`build.py`, `content.py`) |
| `BAN_GIAO.md` | Tài liệu bàn giao, quy ước và việc còn lại |

## Build

```bash
cd ui
npm install
npm run dev      # http://localhost:5173
npm run build    # bản tĩnh trong dist/
```

GitHub Actions (`.github/workflows/build.yml`) tự build khi đẩy lên `main`: kiểm tra TypeScript, build Vite, lưu `dist/` thành artifact `poffice-ui-dist` và đưa lên GitHub Pages nếu kho đã bật Pages (Settings > Pages > Source: GitHub Actions).
