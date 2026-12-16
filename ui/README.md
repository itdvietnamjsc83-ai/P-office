# P.OFFICE – mã nguồn ứng dụng (bản 1.0.0)

Bản giao diện chạy được theo kế hoạch dự thảo 2.8 (bố cục Ribbon), viết bằng React + TypeScript (Vite).
Xem README ở thư mục gốc để dựng và đóng gói; phần dưới đây là ghi chú cấu trúc từ các bản dựng trước.

## Chạy thử
```
npm install
npm run dev      # mở http://localhost:5173
npm run build    # bản tĩnh trong dist/
```

## Cấu trúc
- `src/shell/` khung dùng chung: `Shell.tsx` (thanh tiêu đề, thanh truy cập nhanh, ô tìm lệnh Alt+Q, KeyTips Alt, hàng tab, thu gọn Ribbon Ctrl+F1, trang Tệp, thanh trạng thái, sáng/tối), `Ribbon.tsx` (vẽ Ribbon từ cấu hình), `types.ts` (kiểu Tab/Group/Cmd), `ui.tsx` (thông báo, hộp thoại, hộp thoại Ký hiệu dùng chung).
- `src/apps/Writer.tsx` soạn thảo: trang bìa section 1 có viền trang riêng, định dạng chữ/đoạn, kiểu, bảng + tab ngữ cảnh, nhận xét, theo dõi thay đổi, chế độ xem (đọc, bố cục in, web, dàn ý, bản nháp), xem trước khi in.
- `src/apps/writer/` phần riêng của Writer 0.2: `borders.tsx` (24 kiểu nét, 15 họa tiết, 6 hoa văn góc, 18 khung mẫu, hộp thoại Viền trang), `layout.ts` (khổ giấy, lề, phân trang theo khối, ngắt trang/cột/section, đổi kiểu chữ 5 chế độ + Shift+F3), `design.ts` (chủ đề, bộ kiểu, màu, phông, giãn đoạn, hình mờ, màu trang), `TableTools.tsx` (chọn cả bảng, chọn cột/hàng, nút + chèn, kéo đổi độ rộng cột).
- Writer 0.3: `writer/chart.tsx` (biểu đồ), `writer/objects.tsx` (Sắp xếp đối tượng, Ngăn Lựa chọn), `writer/textfmt.tsx` (hộp thoại Phông chữ, Đoạn văn, Tab, đánh số, đánh số đề mục, mục lục tự cập nhật). Xem trước khi in toàn màn hình: Ctrl+F2.
- Sheet 0.4: `formula.ts` có khoảng 120 hàm (tài chính, tra cứu, có điều kiện, ngày giờ, văn bản, thống kê), tên vùng, mã định dạng số tùy chỉnh; Sheet có Dán đặc biệt, Đi tới đặc biệt, Quản lý tên, truy vết công thức, tính thủ công (F9), nhóm hàng, Văn bản thành cột, danh sách thả xuống, liên kết, biểu đồ trên trang tính, tab Thiết kế bảng. Phạm vi lọc theo kế hoạch dự thảo 2.8, Mục 5.13.
- `src/shell/Menu.tsx` menu thả xuống và menu chuột phải dùng chung; nút tách (bấm phần trên chạy lệnh, mũi tên mở menu).
- `src/apps/Sheet.tsx` + `formula.ts` (0.2: cố định ngăn tại ô/hàng/cột, tay cầm điền chuỗi, lọc tự động, sắp xếp, gộp ô, viền ô, định dạng có điều kiện, định dạng thành bảng, chèn/xóa hàng cột tự chỉnh công thức, hộp thoại Định dạng ô Ctrl+1, Đi tới Ctrl+G, ghi chú ô) bảng tính: công thức (SUM, AVERAGE, IF…, tham chiếu sheet và 3-D), nhóm trang tính (Ctrl/Shift + bấm tab), thiết lập trang 4 thẻ áp dụng cho nhóm, Xem ngắt trang, Bố cục trang, in nhiều trang tính.
- `src/apps/Slide.tsx` trình chiếu: danh sách slide, vẽ/kéo/đổi cỡ hình, tab Định dạng hình, chủ đề, chuyển tiếp, hiệu ứng + ngăn hiệu ứng, trình chiếu F5, chế độ người thuyết trình.
- `src/apps/Center.tsx` trang khởi chạy.

Mỗi lệnh khai báo một lần trong cấu hình Ribbon; ô tìm lệnh dùng chung danh sách đó. Lệnh chưa làm hiển thị thông báo "sẽ có trong bản dựng sau".
Biểu tượng: lucide-react (giấy phép ISC).

## Slide 0.5 (kế hoạch dự thảo 2.9, Mục 6.7–6.13)
- `src/apps/slide/model.ts` mô hình Master, bố cục, phần, chuyển tiếp, hiệu ứng và dòng thời gian; `SlideView.tsx` vẽ slide theo bố cục + chân trang; `MasterView.tsx` chế độ Slide Master; `SlideShow.tsx` trình chiếu (bút, tô sáng, laser, lưới G, tự chuyển, lặp, cửa sổ, chế độ người thuyết trình).
- Slide.tsx: tab ngữ cảnh Slide Master (chèn/nhân bản/đổi tên/xóa bố cục, chỗ giữ chỗ, chủ đề, nền, logo), Phần (thêm/đổi tên/xóa/di chuyển/thu gọn), kéo thả sắp xếp, chọn nhiều slide Ctrl/Shift, chuyển tiếp 8 kiểu có hướng/thời lượng/tự chuyển, hiệu ứng 3 nhóm có Bắt đầu/Thời lượng/Độ trễ, theo từng đoạn, ngăn hiệu ứng sắp xếp được, Chép hiệu ứng, Đầu trang và chân trang, Thiết lập trình chiếu.

## Giới hạn của bản 0.5
- Phân trang theo khối: một đoạn văn dài không bị tách giữa hai trang.
- Chia cột chỉ áp dụng cho đoạn đang chọn; Chia cửa sổ (Split) mới là chỗ giữ.
