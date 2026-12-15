# Bàn giao dự án P.OFFICE (cập nhật 15/12/2026, lần 2 – kế hoạch 2.9, giao diện 0.5)

Tài liệu này giúp tiếp tục công việc ở một tài khoản Claude khác: tóm tắt các file, các quyết định và yêu cầu đã chốt, và những việc còn lại.

## 1. Nội dung gói bàn giao

| Thư mục / tệp | Nội dung |
|---|---|
| `ke-hoach/Ke_hoach_xay_dung_P.OFFICE_v2.9.docx` | Kế hoạch mới nhất, dự thảo 2.9, 29 trang (chốt tên và màu; Slide Mục 6.7–6.13) |
| `ke-hoach/cac-phien-ban-truoc/` | Dự thảo 2.8 (các bản 2.0–2.7 và 1.0 nằm trong gói bàn giao lần 1) |
| `giao-dien/poffice-ui-0.5-source.zip` | Mã nguồn giao diện 0.5 (React 18 + TypeScript + Vite 5, lucide-react), không kèm node_modules |
| `giao-dien/ban-dung-0.5-dist/` (và `poffice-ui-0.5-dist.zip`) | Bản đã build, chạy bằng một máy chủ tĩnh, ví dụ `npx serve ban-dung-0.5-dist` |
| `anh-chup/` | Ảnh chụp màn hình Slide 0.5 |
| `cong-cu-ke-hoach/` | Script sinh file kế hoạch (`build.py`, `content.py`); `content.py` là nội dung kế hoạch dạng mã |
| `tai-lieu-tham-khao/` | (giữ trong gói bàn giao lần 1) |

Chạy giao diện từ mã nguồn:

```bash
unzip poffice-ui-0.5-source.zip -d poffice && cd poffice
npm install
npm run dev        # hoặc: npx tsc -p . && npx vite build && npx vite preview
```

## 2. Quy ước và quyết định đã chốt

- Làm việc bằng tiếng Việt.
- Luôn cập nhật kế hoạch trước, sau đó mới làm giao diện hoặc mã.
- Không ghi đè file kế hoạch. Mỗi lần sửa lưu thành dự thảo mới, ví dụ `_v2.9.docx`.
- Mức ưu tiên:
  - P1: bản 1.0 (MVP);
  - P2: các bản 1.x;
  - P3: bản 2.x trở đi.
- Lộ trình hiện tại: khoảng 12–15 tháng cho bản 1.0, cộng thêm 3–4 tháng cho phần P2.
- Giao diện bố cục giống Microsoft Office: Ribbon, tab, trang Tệp, thanh trạng thái, tab ngữ cảnh. Thương hiệu là riêng, không dùng logo hay tên của Microsoft.
- **ĐÃ CHỐT (15/12/2026):** tên ứng dụng P.Office Writer, Sheet và Slide. Màu nhấn:
  - Writer: #3C81B5 (xanh dương theo mẫu người dùng, 15/12/2026; trước là #1F4E79, #283593);
  - Sheet: #0F766E;
  - Slide: #9D174D.
- Tham khảo thêm ý tưởng của Google Docs và Google Sheets.

## 3. Yêu cầu riêng của người dùng (đã ghi vào kế hoạch)

**Writer**

- Xem trước khi in và tab Xem đầy đủ. Trong bản xem trước vẫn dùng được nhận xét và theo dõi thay đổi (chấp nhận, từ chối).
- Viền trang theo từng section, phục vụ trang bìa. Có khung mẫu và họa tiết góc.
- Vẽ hình như Word, dùng chung engine cho Sheet và Slide.
- Có ký hiệu và ký tự đặc biệt.
- Đổi chữ hoa/thường theo cả hai chiều.
- Ngắt trang và section như Word.
- Có tab Thiết kế.
- Thao tác bảng bằng chuột.
- Các hộp thoại Thiết lập trang, Phông chữ, Đoạn văn, Tab và Đánh số làm theo Word 2019:
  - lề tính bằng mm, có lề đóng gáy;
  - lề đối xứng;
  - nút Set As Default;
  - cỡ chữ lẻ, ví dụ 13,5;
  - giữ dòng, giữ đoạn với đoạn sau.
- **Đánh số đề mục và mục lục phải ĐƠN GIẢN hơn Word:**
  - một nút bật, kèm ít mẫu;
  - mục lục tự cập nhật;
  - người dùng tự chỉnh mẫu mục lục;
  - phông và cỡ chữ đặt riêng cho từng cấp, không phụ thuộc kiểu tiêu đề, để mục lục không "nhảy lung tung".
- **Tương thích DOCX tạo bằng Word:**
  - mở ra phải hiển thị đầy đủ, đúng định dạng gốc;
  - khi sửa những phần hoạt động khác (mục lục, đánh số, tiêu đề), hỏi người dùng có chuyển sang cách của P.Office không (Mục 4.31).
- Bảng màu:
  - ô màu sẵn không kèm chữ;
  - có "Màu khác…" để chọn màu tự do;
  - có danh sách màu dùng gần đây.
- Ribbon không được để biểu tượng và chữ chồng lên nhau.
- Có chế độ hiện ranh giới văn bản: khung chấm quanh từng đoạn, như Word 2013 trở lên.

**Sheet**

- Có các chế độ xem: Thường, Xem ngắt trang, Bố cục trang.
- Thiết lập trang đầy đủ.
- In nhiều trang tính cùng lúc.
- Khi chọn nhóm trang tính, định dạng và thiết lập trang áp dụng cho cả nhóm.
- Cố định ngăn theo hàng, theo cột hoặc tại ô.
- Lọc tính năng Excel, bỏ qua những phần quá phức tạp. Kết quả nằm ở Mục 5.13:
  - **Bỏ qua:** Power Query, Macro/VBA, Add-in, OneDrive/SharePoint, @nhắc tên, Dịch, Từ điển đồng nghĩa;
  - **Để sau (P2):** PivotTable, Goal Seek, Tổng phụ, Lọc nâng cao, Sparkline;
  - **Để sau (P3):** Flash Fill, Slicer, Timeline, Scenario, Data Table, Forecast;
  - **Đưa lên P1:** nhóm hàm tài chính.

## 4. Giao diện đã dựng (bản 0.4)

**Writer**

- Ribbon đủ các tab.
- Xem trước toàn màn hình bằng Ctrl+F2, có tab Xem lại và Xem.
- Tab Chèn có trang bìa mẫu, biểu đồ (8 loại), sơ đồ, biểu tượng, hình.
- Sắp xếp đối tượng và Ngăn Lựa chọn.
- Các hộp thoại Phông chữ, Đoạn văn, Tab, Thiết lập trang.
- Đánh số, danh sách nhiều cấp.
- Đánh số đề mục một nút.
- Mục lục tùy chỉnh theo cấp.
- Ranh giới văn bản.
- Bảng màu mới.

**Sheet**

- Công thức có khoảng 120 hàm. Hộp Chèn hàm tìm được bằng tiếng Việt.
- Tên vùng và Ô tên.
- Dán đặc biệt.
- Đi tới đặc biệt, cùng Ctrl+Enter để điền nhiều ô.
- Mũi tên truy vết công thức.
- Tính thủ công, F9 để tính lại.
- Nhóm hàng +/−.
- Văn bản thành cột.
- Danh sách thả xuống.
- Liên kết (Ctrl+K).
- Biểu đồ trên trang tính.
- Tab Thiết kế bảng, có Hàng tổng.
- Mã định dạng số tùy chỉnh.
- Cố định ngăn, lọc, sắp xếp, tay cầm điền, định dạng có điều kiện, nhóm trang tính, in nhiều trang tính.

**Slide (bản 0.5):**

- Slide Master: ngăn trái Master + 8 bố cục (số trang dùng), tab ngữ cảnh: chèn/nhân bản/đổi tên/xóa bố cục, chèn chỗ giữ chỗ (nội dung, ảnh), bật/tắt tiêu đề và chân trang, ẩn đồ họa nền, chủ đề, phông tiêu đề/nội dung, màu nền/nhấn/tiêu đề, dải màu, logo. Kéo/đổi cỡ chỗ giữ chỗ; sửa trên Master áp dụng xuống bố cục.
- Phần (Section): thêm, đổi tên (bấm đúp), xóa, di chuyển, thu gọn; kéo thả sắp xếp slide; chọn nhiều Ctrl/Shift; Trang mới theo bố cục; Bố cục; Đặt lại.
- Chuyển tiếp: 8 kiểu, hướng, thời lượng, khi bấm, tự chuyển sau N giây, áp dụng cho tất cả, xem trước.
- Hiệu ứng: 3 nhóm (xuất hiện xanh, nhấn mạnh vàng, biến mất đỏ), nhiều hiệu ứng trên một đối tượng, theo từng đoạn, Bắt đầu (Khi bấm / Cùng / Sau), thời lượng, độ trễ, hướng; ngăn hiệu ứng có số lần bấm, lên/xuống, sửa chi tiết, Phát từ dòng chọn; thẻ số trên slide; Chép hiệu ứng.
- Trình chiếu: thanh công cụ mờ góc trái, bút/tô sáng/tẩy/laser (Ctrl+P/I/E/L), lưới mọi slide (G), B/W, số + Enter, Home/End, màn hình kết thúc, hỏi giữ nét bút; Thiết lập trình chiếu (toàn màn hình/cửa sổ, lặp, chiếu trang ẩn, dùng thời gian tự chuyển); chế độ đọc trong cửa sổ; người thuyết trình có bộ đếm hiệu ứng.
- Đầu trang và chân trang: ngày (tự cập nhật/cố định), số trang, chân trang, không hiện ở slide tiêu đề.

**Giới hạn của bản 0.5:**

- Chưa đọc và ghi DOCX, XLSX, PPTX thật. Chế độ tương thích Word mới nằm trong kế hoạch.
- Writer chia trang theo khối: một đoạn không bị tách qua hai trang.
- Tab stop mới căn trái.
- Chia cửa sổ (Split) mới là chỗ giữ chỗ.
- Chưa đóng gói thành ứng dụng desktop. Kế hoạch định hướng dùng Tauri.

**Cấu trúc mã chính:**

| Tệp | Nội dung |
|---|---|
| `src/shell/` | Ribbon, Menu, colors, ui |
| `src/apps/Writer.tsx` | Writer |
| `src/apps/writer/` | `chart.tsx`, `objects.tsx`, `textfmt.tsx`, `layout.ts` |
| `src/apps/Sheet.tsx` | Sheet |
| `src/apps/formula.ts` | Bộ tính công thức của Sheet |
| `src/apps/Slide.tsx` | Slide (Ribbon, ngăn trái, ngăn hiệu ứng, hộp thoại) |
| `src/apps/slide/` | `model.ts` (dữ liệu, dòng thời gian hiệu ứng), `SlideView.tsx`, `MasterView.tsx`, `SlideShow.tsx` |
| `src/styles.css` | Giao diện chung |

## 5. Việc còn lại / bước tiếp theo đề xuất

1. ~~Chốt tên ứng dụng và màu thương hiệu~~ – đã chốt, ghi ở dự thảo 2.9.
2. ~~Slide ngang mức Writer và Sheet~~ – đã làm ở giao diện 0.5; còn lại cho Slide: bảng/biểu đồ/ảnh thật trên slide, đường chuyển động (P2), diễn tập thời gian (P2), kích thước 4:3.
3. Thử đọc và ghi DOCX, XLSX thật, rồi làm chế độ tương thích Word (Mục 4.31).
4. Sheet:
   - Chia cửa sổ;
   - nhóm cột;
   - Goal Seek, Tổng phụ (P2);
   - PivotTable cơ bản (P2).
5. Writer: chia trang theo dòng, để một đoạn tách được qua hai trang.
6. Đóng gói desktop bằng Tauri, thêm tự lưu và phục hồi.
7. Lập SRS chi tiết từ kế hoạch 2.8.
