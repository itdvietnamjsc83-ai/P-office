# Hướng dẫn sử dụng P.Office

P.Office gồm bốn phần: **P.Office Center** (màn hình khởi động), **Writer** (văn bản .docx), **Sheet** (bảng tính .xlsx) và **Slide** (trình chiếu .pptx). Ứng dụng làm việc trên máy, không gửi nội dung tệp đi đâu. Chỉ cần Internet khi kích hoạt và khi kiểm tra lại giấy phép.

> Đây là bản thử nghiệm nội bộ, chưa ký số của nhà phát triển. Hệ điều hành sẽ cảnh báo khi mở lần đầu, xem Mục 1.

## 1. Cài đặt và kích hoạt

Bộ cài do người phụ trách trong đơn vị gửi cho bạn.

| Hệ điều hành | Tệp cài | Cách cài |
|---|---|---|
| macOS 10.15 trở lên (Apple Silicon và Intel) | `.dmg` | Mở tệp .dmg, kéo **P.Office** vào **Applications**. |
| Windows 10/11 | `.exe` hoặc `.msi` | Bấm đúp để cài. Bản .exe cài cho riêng người dùng hiện tại, không cần quyền quản trị. |
| Linux (Ubuntu 22.04 trở lên) | `.deb` hoặc `.AppImage` | Gói .deb: `sudo apt install ./` kèm tên tệp. AppImage: `chmod +x` rồi chạy. |
| Android (điện thoại, máy gập, máy tính bảng) | `.apk` | Mở tệp .apk trên máy, cho phép cài ứng dụng từ nguồn này nếu được hỏi, rồi bấm **Cài đặt**. |

**Mở lần đầu**

- **macOS** báo “không thể xác minh nhà phát triển”. Mở **Cài đặt hệ thống › Quyền riêng tư & Bảo mật**, kéo xuống và bấm **Vẫn mở**. Cách khác là chuột phải vào P.Office trong Applications rồi chọn **Mở**. Nếu macOS báo ứng dụng “bị hỏng”, chạy lệnh sau trong Terminal rồi mở lại:

  ```
  xattr -cr /Applications/P.Office.app
  ```

- **Windows** SmartScreen báo “Windows đã bảo vệ máy tính của bạn”. Bấm **Thông tin thêm › Vẫn chạy**.
- Máy Windows cần WebView2 (có sẵn trên Windows 10/11 cập nhật). Nếu thiếu, trình cài sẽ tự tải về.

**Trên điện thoại và máy tính bảng**

- Mở tệp có sẵn thì bàn phím được khóa để tiện xem. Chạm nút bàn phím ở góc dưới bên phải trang để gõ, chạm lần nữa để khóa.
- Chạm đúp để chọn chữ, chạm giữ để mở menu lệnh. Nút phóng to, thu nhỏ trang và cỡ giao diện nằm ở thanh dưới.
- Cắm màn hình ngoài hoặc dùng Samsung DeX, P.Office chuyển sang giao diện như trên máy tính.

**Kích hoạt**

- Chưa có giấy phép, P.Office mở và đọc được mọi tệp nhưng không sửa, không lưu được (**Chế độ xem**).
- Bấm **Nhập mã kích hoạt** ở Trang chủ hoặc ở dải thông báo phía trên trang, gõ mã 20 ký tự được cấp rồi bấm **Kích hoạt**. Lúc này máy cần có Internet.
- Mã cấp theo từng người, có hạn dùng và giới hạn số thiết bị. Tên người được cấp và hạn dùng hiện ở Trang chủ.
- P.Office tự kiểm tra lại giấy phép mỗi ngày khi có mạng. Không có mạng vẫn dùng được tối đa 14 ngày.
- Khi kích hoạt, P.Office chỉ gửi tên máy và mã thiết bị, không gửi nội dung hay tên tệp.

Sau khi cài, các tệp `.docx`, `.xlsx`, `.pptx` và tệp kiểu cũ `.doc`, `.xls`, `.ppt` (từ bản 1.0.30) có thêm lựa chọn **Mở bằng › P.Office**. Muốn bấm đúp luôn mở bằng P.Office, đặt P.Office làm ứng dụng mặc định cho từng đuôi tệp trong Finder (Lấy thông tin › Mở bằng › Thay đổi tất cả) hoặc Windows (Cài đặt › Ứng dụng › Ứng dụng mặc định).

## 2. P.Office Center

Center là màn hình đầu tiên khi mở ứng dụng.

- **Mới**: văn bản, bảng tính hoặc bản trình chiếu trống.
- **Mẫu tiếng Việt**: 8 mẫu văn bản hành chính theo Nghị định 30/2020/NĐ-CP (công văn, quyết định, tờ trình, báo cáo, thông báo, kế hoạch, biên bản, giấy mời).
- **Gần đây**: tệp đã mở gần đây. Ở bản cài đặt, bấm vào là mở lại đúng tệp trên máy. Chuột phải để ghim, bỏ ghim, sao chép đường dẫn hoặc xóa khỏi danh sách.
- **Phục hồi tài liệu**: nếu ứng dụng bị tắt đột ngột, các bản tự lưu hiện ở đây để mở lại.
- **Mở tệp**: chọn hai cách mở, **Nhiều tệp trong một cửa sổ** (mỗi tệp một tab) hoặc **Mỗi tệp một cửa sổ riêng**.
- Nút mặt trăng/mặt trời đổi giao diện sáng/tối.

## 3. Mở và lưu tệp

- **Mở**: Tệp › Mở (Ctrl+O), bấm đúp tệp trong Finder/Explorer, hoặc kéo tệp vào cửa sổ P.Office. Ứng dụng tự chọn Writer, Sheet hay Slide theo đuôi tệp.
- **Lưu** (Ctrl+S) ghi đè đúng tệp đang mở. **Lưu thành tệp mới** (F12 hoặc Ctrl+Shift+S) hỏi tên và nơi lưu mới.
- **Tự lưu**: bật công tắc *Tự lưu* trên thanh tiêu đề để mỗi thay đổi được ghi ngay vào tệp.
- Thành phần P.Office chưa hỗ trợ (ví dụ macro, SmartArt, PivotTable) vẫn hiển thị nội dung và **được giữ nguyên khi lưu**. Thanh thông tin dưới Ribbon cho biết tệp có những thành phần nào như vậy.
- Đóng tab hoặc cửa sổ khi còn thay đổi chưa lưu, P.Office sẽ hỏi trước khi đóng.
- **Nhiều tệp**: mỗi tệp một tab trên thanh tab tệp. Trong hộp Mở, giữ Ctrl hoặc Shift để chọn nhiều tệp, mỗi tệp mở thành một tab. Kéo tab thả vào thanh tab của cửa sổ khác để ghép chung một cửa sổ. Hộp Tìm và Thay thế chỉ cần mở một lần, bấm sang tab hay cửa sổ nào thì tìm trong tài liệu đó. Chuột phải vào tab để **Mở trong cửa sổ riêng**, đóng tab khác, sắp xếp. Ctrl+Tab chuyển tab, Ctrl+W đóng tab.

## 4. Ba ứng dụng

Cả ba dùng giao diện Ribbon quen thuộc: trang **Tệp** (Mới, Mở, Lưu, In, Xuất, Tùy chọn), thanh truy cập nhanh, ô **Tìm lệnh** (Alt+Q), thanh trạng thái có thu phóng. Bấm Alt để hiện phím tắt chữ cái cho từng tab. Ctrl+con lăn chuột để thu phóng vùng làm việc.

**Đổi ngôn ngữ giao diện:** vào **Tệp › Tùy chọn › Ngôn ngữ giao diện**, chọn Tiếng Việt hoặc English, rồi đóng P.Office và mở lại. Chỉ nút lệnh, bảng chọn và thông báo đổi ngôn ngữ; nội dung tài liệu giữ nguyên.

**Writer** (tab Trang đầu, Chèn, Thiết kế, Bố cục, Tham chiếu, Xem lại, Xem)

- Văn bản được chia trang thật theo khổ giấy và lề (mm), như khi in.
- Định dạng chữ và đoạn, kiểu (ngăn Kiểu), đánh số đề mục, danh sách nhiều cấp.
- Bảng, ảnh, hình, biểu đồ, ký hiệu, trang bìa, đầu trang và chân trang, số trang, viền trang, hình mờ.
- Mục lục, danh mục bảng/hình, chú thích tự đánh số, dấu trang, tham chiếu chéo, chú thích cuối trang.
- Nhận xét, theo dõi thay đổi, kiểm tra chính tả tiếng Việt (F7, tắt được kiểm tra khi gõ).
- **Chọn nhiều vùng**: bôi đen một đoạn, giữ **Ctrl** (macOS: **⌘**) rồi bôi đen thêm các đoạn khác; đậm, nghiêng, màu, phông, cỡ chữ, căn lề, Kiểu áp cho mọi vùng cùng lúc. Bấm chuột không giữ phím hoặc Esc để bỏ.
- **Chép định dạng**: bấm một lần để chép cho một chỗ; bấm đúp để chép hàng loạt (bôi đen chỗ nào áp dụng ngay chỗ đó); bấm lại nút, Esc hoặc phím bất kỳ để dừng.
- **Chèn › Chụp màn hình** chụp màn hình chính và chèn vào văn bản. Lần đầu trên macOS cần cho phép **Ghi màn hình** trong Cài đặt hệ thống.
- **Xem › Cửa sổ mới** mở cửa sổ thứ hai của cùng tài liệu. **Xem › Chia đôi** chia hai ngăn. Hai bên đồng bộ với nhau.
- Từ bản 1.0.3: **Chèn › Bảng › Chuyển văn bản thành bảng** (và Bố cục bảng › Chuyển thành văn bản), **Vẽ bảng** bằng bút, **Chèn › Phương trình**; **Thư tín** – Trộn thư từ tệp XLSX/CSV; **Tham chiếu › Chèn trích dẫn**, Quản lý nguồn, **Tài liệu tham khảo**; **Xem lại › So sánh** hai phiên bản hoặc Kết hợp bản rà soát; **Xem › Xem song song**; **Xem lại › Chặn tác giả**.
- Từ bản 1.0.4: mở tệp Word giữ đúng **hình vẽ, đường kẻ, hộp văn bản** (đường kẻ dưới Quốc hiệu, Tiêu ngữ) và **phông gốc** của tệp; **xem nhiều trang cạnh nhau** khi màn hình rộng hoặc thu nhỏ (**Xem › Thu phóng › Một trang / Nhiều trang**); **bảng dài qua trang** ngắt theo dòng trong hàng, hàng tiêu đề chỉ lặp khi bật **Lặp lại hàng tiêu đề** như Word; **kéo cạnh, đường kẻ cột/hàng bảng** (kéo tràn ra ngoài lề được) và kéo dấu cột trên **thước**; thước có dấu thụt đầu dòng/thụt treo/thụt trái phải; hộp thoại kéo đi được; Thiết lập trang chọn đơn vị mm/cm; in chữ màu thành đen khi máy in đặt mực đen; tài liệu vài trăm trang gõ, đổi phông, Thay tất cả nhanh như Word.
- Từ bản 1.0.5: tài liệu có **trang ngang xen trang dọc** (mỗi section một khổ giấy, hướng, lề – như phụ lục bảng rộng) hiện, chia trang, in/xuất PDF đúng khổ từng trang như Word; chữ và bảng của trang ngang dàn theo bề rộng trang ngang. **Bố cục › Lề / Hướng / Khổ giấy** tác động section chứa con trỏ; **Hướng › Trang ngang (dọc) từ đây trở đi** tự chèn ngắt section. **Thiết lập trang › Áp dụng cho**: Toàn bộ tài liệu / Section này / Từ điểm này trở đi / **Mọi trang dọc** / **Mọi trang ngang** (đặt khổ, lề một lần cho mọi trang cùng hướng). Đổi hướng giấy thì lề xoay theo trang như Word.
- Từ bản 1.0.30: **kéo ô vuông ở góc trên trái của bảng** để đặt bảng vào bất kỳ chỗ nào trong trang; **Bố cục bảng › Tách ô** theo số hàng, số cột tùy ý; chọn cả bảng rồi **Cắt** là cắt cả bảng. Hộp **Viền và tô nền** dùng chung cho đoạn văn, ô, bảng và trang. **Thiết kế › Viền trang** có sẵn ô chọn Áp dụng cho, kiểu nét, độ dày, Đo từ, khoảng cách, màu, cùng các khung mẫu và họa tiết. **Chèn › Ký hiệu** có nhóm Hoa văn trang bìa, Ngôi sao, Mũi tên đậm và các phông Wingdings, Webdings, Symbol; tệp Word dùng các phông này hiện đúng hình dù máy không cài phông. **Xem › Ranh giới văn bản** chọn được cả vùng soạn thảo và từng đoạn.

**Sheet** (tab Trang đầu, Chèn, Bố cục trang, Công thức, Dữ liệu, Vẽ, Xem lại, Xem)

- Hàm thông dụng các nhóm toán, thống kê, logic, chữ, ngày giờ, tra cứu, tài chính; tên vùng, định dạng số, định dạng có điều kiện, kiểm tra dữ liệu.
- Lọc, sắp xếp nhiều cấp, định dạng bảng, cố định ngăn, chia cửa sổ, nhóm hàng/cột.
- Biểu đồ, ảnh, ghi chú, liên kết, hộp kiểm, nét vẽ tay.
- Bảo vệ trang tính, vùng in, hàng tiêu đề lặp lại khi in, ngắt trang.
- Bấm đúp đường chia giữa hai tiêu đề cột (hoặc hàng) để cột/hàng tự vừa khít nội dung; chọn nhiều cột/hàng hoặc cả trang tính trước thì tất cả cùng tự vừa. Giữ **Ctrl** (macOS: **⌘**) để chọn nhiều vùng ô rời nhau.
- Ẩn hàng/cột: chọn hàng (hoặc cột), chuột phải vào số hàng › **Ẩn hàng** (**Ẩn cột**). Chỗ có hàng ẩn hiện đường kép giữa hai số hàng. Để hiện lại, chọn các hàng hai bên chỗ ẩn rồi chuột phải › **Hiện hàng**.

- Từ bản 1.0.3: **Dữ liệu › Tổng phụ** và nút dàn ý 1-2-3; **Dữ liệu › Phân tích Giả định › Goal Seek**; **Xem lại › Bảo vệ sổ làm việc**, **Cho phép sửa vùng**; **Chèn › PivotTable** (ngăn Trường PivotTable, tab Phân tích/Thiết kế PivotTable, Slicer); **Chèn › Sparkline** (Đường, Cột, Thắng/Thua); **Xem › Dạng xem tùy chỉnh**; **Bố cục trang › Nền**; **Xem lại › Nhận xét mới** (Ctrl+Alt+M) – nhận xét dạng luồng có trả lời, Giải quyết, ngăn Nhận xét; ghi chú kiểu cũ ở **Xem lại › Ghi chú**.
- Từ bản 1.0.4: viền ô đúng khi **Cố định ngăn**; **Xuống dòng** tự giãn cao hàng như Excel; nút **Gộp & căn giữa** hiện trạng thái bật khi chọn ô đã gộp (bấm lại để bỏ gộp); công thức **tham chiếu cả cột/cả hàng** như `=VLOOKUP(B2,'Danh mục'!$A:$D,4,FALSE)`, `=SUM(B:B)`, `=SUM(2:3)`; gõ ngay dưới **Bảng** thì bảng tự giãn và cột công thức tự điền; **Ô tên/Đi tới** một tên vùng ở trang khác chọn đúng ô đích; **SUBTOTAL** tính lại ngay khi lọc ở trang khác.
- Từ bản 1.0.30: chép một ô hoặc một vùng rồi chọn nhiều ô để **dán vào tất cả các ô đã chọn**; công thức tự đổi tham chiếu theo từng ô; kéo ô vuông nhỏ ở góc vùng chọn để điền tiếp.

**Slide** (tab Trang đầu, Chèn, Thiết kế, Chuyển tiếp, Hiệu ứng, Trình chiếu, Xem lại, Xem)

- Bố cục, Slide Master, chủ đề, kích thước trang chiếu (16:9, 4:3…).
- Hộp văn bản, hình, ảnh, bảng, biểu đồ, liên kết, nhận xét, ghi chú người thuyết trình.
- Chuyển tiếp, hiệu ứng, phần (section), ẩn trang chiếu.
- Trình chiếu (F5), chế độ người thuyết trình, bút vẽ và con trỏ laser khi trình chiếu.
- Từ bản 1.0.3: **Chèn › Video** và **Chèn › Âm thanh** (tệp trên máy). Chọn video/âm thanh để có tab **Định dạng video** và **Phát lại**: Phát/Tạm dừng (Alt+P), Cắt video, Mờ dần, Âm lượng, Bắt đầu (Theo trình tự bấm, Tự động, Khi bấm vào), Phát toàn màn hình, Lặp lại, Phát qua các trang chiếu, **Phát ở nền**. Định dạng nên dùng: MP4 (H.264/AAC), MP3, M4A, WAV. Việc phát dùng bộ giải mã của hệ điều hành; trên Linux cần gói `gstreamer1.0-libav` để phát MP4. Tệp không phát được trên máy vẫn được chèn và giữ nguyên khi lưu, ứng dụng báo rõ định dạng nên đổi.

## 5. In và xuất PDF

1. Mở **Tệp › In** (Ctrl+P) để xem trước đúng từng trang sẽ in.
2. Ô **Máy in** liệt kê các máy in đã cài trên máy tính, chọn sẵn máy in mặc định. Bấm **In** là gửi thẳng tới máy in đó (kể cả in hai mặt tự động nếu máy in hỗ trợ), không qua hộp thoại in.
3. Chọn **Lưu thành PDF** rồi bấm **Lưu PDF** (hoặc **Tệp › Xuất › Xuất PDF**): chọn nơi lưu, P.Office dựng tệp PDF ngay.
4. Cần tùy chọn riêng của máy in (khay giấy, chất lượng…): chọn **Hộp thoại in của hệ thống…** để mở hộp thoại in của hệ điều hành như trước.

**In hai mặt**: ở mục **Mặt in** chọn lật theo cạnh dài, cạnh ngắn hoặc in hai mặt thủ công (in mặt trước, lật giấy theo hướng dẫn rồi in mặt sau). Trang đánh số 1 luôn in ở mặt trước của một tờ mới: tài liệu có trang bìa sẽ được tự chèn một trang trắng sau bìa. Bảng In còn có phạm vi trang (1-3, 5, p2s3…), số bản theo bộ và nhiều trang trên một tờ.

Nếu in hoặc xuất trực tiếp không thành công, cửa sổ in ở lại với nút **In…** để dùng hộp thoại in của hệ điều hành. Cửa sổ in có nút **In…** để in lại và nút **Đóng**. Slide in được toàn trang, trang ghi chú, dàn ý và bản phát tay 1/2/3/4/6/9 trang chiếu mỗi tờ.

## 6. Tự lưu và phục hồi

- P.Office tự lưu bản sao của tài liệu đang mở vào bộ nhớ riêng của ứng dụng khoảng 20 giây một lần.
- Nếu ứng dụng hoặc máy tắt đột ngột, lần mở sau Center hiện khung **Phục hồi tài liệu**. Bấm vào bản cần lấy lại rồi **Lưu thành tệp mới** để ghi ra tệp.
- Bản tự lưu cũ hơn 30 ngày được xóa tự động.

## 7. Bảng phím tắt

Trên macOS dùng phím **Cmd** thay cho **Ctrl**.

**Chung (cả ba ứng dụng)**

| Phím | Lệnh |
|---|---|
| Ctrl+N | Tài liệu mới |
| Ctrl+O | Mở tệp |
| Ctrl+S | Lưu |
| Ctrl+Shift+S hoặc F12 | Lưu thành tệp mới |
| Ctrl+P | In (xem trước khi in) |
| Ctrl+W | Đóng tab tệp |
| Ctrl+Tab / Ctrl+Shift+Tab | Chuyển tab tệp |
| Ctrl+Z / Ctrl+Y | Hoàn tác / Làm lại |
| Ctrl+C / Ctrl+X / Ctrl+V | Sao chép / Cắt / Dán |
| Ctrl+A | Chọn tất cả |
| Ctrl+B / Ctrl+I / Ctrl+U | Đậm / Nghiêng / Gạch chân |
| Alt+Q | Tìm lệnh |
| Alt | Hiện phím chữ cái của các tab Ribbon |
| Ctrl+F1 | Thu gọn / mở Ribbon |
| Ctrl+con lăn chuột | Thu phóng vùng làm việc |
| Ctrl+0 | Thu phóng 100% |
| F7 | Kiểm tra chính tả |
| Esc | Đóng hộp thoại, menu, trang Tệp |

**Writer**

| Phím | Lệnh |
|---|---|
| Ctrl+Enter | Ngắt trang |
| Ctrl+Shift+Enter | Ngắt cột |
| Ctrl+Alt+1 / 2 / 3 | Đề mục cấp 1 / 2 / 3 |
| Ctrl+Shift+N | Đoạn thường |
| Tab / Shift+Tab (ở đầu đề mục) | Hạ / nâng cấp đề mục |
| Tab (trong đoạn) | Nhảy tới điểm dừng tab kế tiếp |
| Shift+F3 | Đổi chữ hoa / thường |
| Ctrl+D | Hộp thoại Phông chữ |
| Ctrl+F2 | Xem trước khi in |
| Mũi tên (khi chọn hình) | Dịch hình, giữ Ctrl để dịch từng điểm ảnh |

**Sheet**

| Phím | Lệnh |
|---|---|
| F2 | Sửa ô |
| Enter / Tab | Xuống ô dưới / sang ô phải |
| Ctrl+Enter (khi sửa ô) | Nhập và giữ nguyên ô |
| F4 (khi sửa công thức) | Đổi kiểu tham chiếu $A$1, A$1, $A1, A1 |
| Alt+= | Tổng tự động |
| Shift+F3 | Chèn hàm |
| Ctrl+; | Ngày hiện tại |
| Ctrl+1 | Định dạng ô |
| Ctrl+D / Ctrl+R | Điền xuống / điền sang phải |
| Ctrl+F / Ctrl+H | Tìm / Thay thế |
| Ctrl+G | Đi tới |
| Ctrl+K | Chèn liên kết |
| Ctrl+T | Định dạng thành bảng |
| Ctrl+Shift+L | Bật / tắt lọc |
| Ctrl+Alt+V | Dán đặc biệt |
| Ctrl+` | Hiện công thức |
| Ctrl+mũi tên | Tới cuối vùng dữ liệu (thêm Shift để chọn) |
| Ctrl+Space / Shift+Space | Chọn cả cột / cả hàng |
| Ctrl+PgDn / Ctrl+PgUp | Trang tính sau / trước |
| Shift+F11 | Trang tính mới |
| Alt+mũi tên xuống | Mở danh sách chọn của ô có kiểm tra dữ liệu |

**Slide**

| Phím | Lệnh |
|---|---|
| Ctrl+M | Trang chiếu mới |
| Ctrl+D | Nhân bản trang chiếu |
| Ctrl+F / Ctrl+H | Tìm / Thay thế |
| Delete | Xóa hình đang chọn |
| F5 | Trình chiếu từ đầu |
| Shift+F5 | Trình chiếu từ trang hiện tại |

**Khi trình chiếu**

| Phím | Lệnh |
|---|---|
| Mũi tên phải/xuống, Space, Enter, PgDn, N | Trang tiếp theo |
| Mũi tên trái/lên, Backspace, PgUp, P | Trang trước |
| Home / End | Trang đầu / trang cuối |
| Số rồi Enter | Tới trang số đó |
| B hoặc . / W hoặc , | Màn hình đen / trắng |
| G hoặc - | Xem lưới tất cả trang chiếu |
| Ctrl+P / Ctrl+I / Ctrl+L / Ctrl+E | Bút / bút đánh dấu / con trỏ laser / tẩy |
| E | Xóa nét vẽ trên trang |
| Esc | Thoát công cụ, thoát trình chiếu |

## 8. Menu của bản cài đặt

- **Tệp**: Văn bản/Bảng tính/Bản trình chiếu mới, Mở…, P.Office Center, Lưu, Lưu thành tệp mới…, In…, Đóng cửa sổ, Thoát.
- **Sửa** (macOS): Hoàn tác, Làm lại, Cắt, Sao chép, Dán, Chọn tất cả.
- **Xem**: Phóng to, Thu nhỏ, Cỡ thật, Toàn màn hình.
- **Cửa sổ**: Cửa sổ mới, Thu xuống, Phóng cực đại / Khôi phục.
- **Trợ giúp**: Hướng dẫn sử dụng (nội dung này), Bảng phím tắt, Thông tin phần mềm. Ngay trong cửa sổ, nút dấu hỏi trên thanh tab tệp có cùng các mục này.

## 9. Giới hạn của bản chạy thử và xử lý sự cố

- Chưa ký số và chưa tự cập nhật. Có bản mới thì cài đè lên bản cũ.
- PDF chưa có dấu trang (bookmark) theo đề mục.
- **Không sửa được tệp**: xem dải thông báo dưới Ribbon. Nếu ghi *Chế độ xem* thì cần nhập mã kích hoạt (Mục 1).
- Trên macOS và Linux, mọi trang của một lần in dùng chung một hướng giấy. Văn bản có trang ngang xen trang dọc nên in phần ngang riêng.
- Chụp màn hình chưa hỗ trợ trên Linux.
- Lệnh còn ghi **(P2)** hoặc **(P3)** thuộc các bản sau (ví dụ Mô hình 3D, Từ đồng nghĩa, PivotChart).
- Trên Windows, kéo tệp từ Explorer vào cửa sổ mở được tệp nhưng lần Lưu đầu tiên sẽ hỏi nơi lưu. Mở bằng Ctrl+O hoặc bấm đúp tệp thì Lưu ghi đè đúng chỗ.
- Tệp mở bị lệch hoặc thiếu nội dung: gửi tệp đó cho nhóm phát triển kèm ảnh chụp, đừng lưu đè lên bản gốc.
- Dữ liệu riêng của ứng dụng (tự lưu, Gần đây, từ điển riêng, tùy chọn) nằm trong thư mục dữ liệu người dùng của hệ điều hành, gỡ ứng dụng không xóa tài liệu của bạn.
