# Máy chủ cấp phép P.Office

Cloudflare Worker và cơ sở dữ liệu D1: cấp mã kích hoạt cho từng người, ký giấy phép gắn với thiết bị (kế hoạch Mục 7.12).

- `src/index.js`: `POST /api/activate`, `POST /api/refresh`, `GET /api/key`, trang quản lý `/admin`.
- `npm test`: kiểm thử bằng SQLite có sẵn trong Node, không cần cài gì.
- `npm run deploy`: đưa lên Cloudflare; trên GitHub chạy workflow "Triển khai máy chủ cấp phép".
- Lần triển khai đầu in ra `PO_LICENSE_URL` và `PO_LICENSE_PUBKEY`: ghi vào `ui/src-tauri/license.conf` rồi mới dựng gói phát hành.

Khóa ký chỉ nằm trên Cloudflare. Mất hoặc đổi khóa thì mọi người phải cài bản dựng lại với khóa công khai mới.

Máy chủ đang chạy: https://poffice-license.itdvietnam.workers.dev (trang quản lý: `/admin`).
