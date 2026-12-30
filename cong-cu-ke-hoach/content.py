# -*- coding: utf-8 -*-
W=[1900,6492,1400]
# ---------------- BÌA ----------------
P('KẾ HOẠCH XÂY DỰNG',jc='center',b=True,color='64748B',sz=28)
P('P.OFFICE – PERSONAL OFFICE',jc='center',b=True,color='3C81B5',sz=56)
P('Bộ phần mềm văn phòng thương hiệu cá nhân',jc='center',color='475569',sz=28)
IMG('rId9','personal_office_architecture.png',3188880)
CAP('Hình 1. Kiến trúc tổng thể định hướng')
P('Tài liệu kế hoạch và phạm vi chức năng – phiên bản dự thảo 3.30 (cập nhật 29/12/2026)',jc='center',i=True)
P('Bổ sung các chức năng văn phòng thông dụng tương đương Microsoft Office và bố cục lại giao diện theo mô hình Ribbon',jc='center',i=True,color='64748B',sz=20)
PB()

# ---------------- ĐIỂM MỚI ----------------
H1('Những điểm mới của dự thảo 2.x')
P('So với dự thảo 1.0, kế hoạch được cập nhật theo yêu cầu: bổ sung các chức năng thông dụng của Microsoft Office (Word, Excel, PowerPoint) và bố cục lại giao diện tương tự Microsoft Office, nhưng dùng nhận diện thương hiệu riêng. Các thay đổi chính:')
BL([
 'Thêm Mục 3 “Giao diện người dùng và bố cục”: mô hình Ribbon, trang Tệp (Backstage), thanh truy cập nhanh, tab ngữ cảnh, ngăn tác vụ, thanh trạng thái, phím tắt và nguyên tắc nhận diện thương hiệu riêng.',
 'Mỗi ứng dụng có bản đồ tab Ribbon và nhóm lệnh; hình minh họa giao diện được vẽ lại theo bố cục mới.',
 'Writer: bổ sung tham chiếu (mục lục, chú thích, trích dẫn, caption), trộn thư, theo dõi thay đổi đầy đủ, so sánh tài liệu, bảo vệ tài liệu, thiết kế trang (hình mờ, viền trang).',
 'Sheet: mở rộng thư viện hàm (khoảng 130 hàm), thêm PivotTable, công cụ dữ liệu, kiểm tra công thức, bảo vệ trang tính, biểu đồ mở rộng và sparkline.',
 'Slide: thêm Slide Master, hiệu ứng động và ngăn hiệu ứng, chế độ người thuyết trình, căn chỉnh đối tượng, sơ đồ, chèn âm thanh/video, xuất ảnh.',
 'Toàn bộ chức năng được phân mức ưu tiên P1/P2/P3; lộ trình được tính lại theo phạm vi mới.',
 'Dự thảo 2.1: bổ sung đầy đủ chức năng Xem trước khi in và tab Xem của Writer (Mục 4.10, 4.11); viền trang áp dụng theo từng section, trang bìa và căn dọc trang (Mục 4.5) – chuyển lên mức P1.',
 'Dự thảo 2.2: cho phép rà soát ngay trong Xem trước khi in và Chế độ đọc – chèn nhận xét, theo dõi thay đổi, chấp nhận/từ chối (Mục 4.12).',
 'Dự thảo 2.3: vẽ hình như Word – thư viện hình khối, đường nối, vẽ tự do, sửa điểm, khung vẽ, tab Định dạng hình (Mục 4.13), dùng chung cho Sheet và Slide.',
 'Dự thảo 2.4: bổ sung các chức năng Word thông dụng còn thiếu (Mục 4.14); Sheet có đủ chế độ xem trang in, thiết lập trang in đầy đủ, in nhiều trang tính cùng lúc và áp dụng thiết lập trang/định dạng cho nhóm trang tính đã chọn (Mục 5.6–5.9).',
 'Dự thảo 2.5: Ký hiệu và ký tự đặc biệt tương tự Word – hộp thoại Ký hiệu, thẻ Ký tự đặc biệt, phím tắt, tự sửa thành ký hiệu, mã Unicode (Mục 4.15), dùng chung cho Sheet và Slide.',
 'Dự thảo 2.6: viền trang và khung mẫu đa dạng (đậm ngoài mảnh trong, họa tiết góc, khung dựng sẵn), đổi chữ hoa/thường đủ chiều, bố cục trang đầy đủ, tab Xem lại duyệt và chấp nhận/từ chối từng thay đổi, tab Xem hiện ranh giới văn bản và đường lưới dòng, thao tác bảng bằng chuột, ngắt trang và section như Word, tab Thiết kế đầy đủ (Mục 4.16–4.23); Sheet cố định ngăn tại hàng/cột/ô và các chức năng Excel thông dụng (Mục 5.11–5.12).',
 'Dự thảo 2.7: Xem trước khi in toàn màn hình kèm tab Xem lại và Xem; tab Chèn đầy đủ (trang bìa mẫu, biểu đồ, sơ đồ, biểu tượng, hình dạng); nhóm Sắp xếp đối tượng; hộp thoại Phông chữ, Đoạn văn, Thiết lập trang chi tiết; đánh số và đánh số đề mục đơn giản; mục lục tự cập nhật do người dùng tự chỉnh mẫu; nguyên tắc mở tệp Word ở chế độ tương thích (Mục 4.24–4.31).',
 'Dự thảo 2.8: rà soát danh sách tính năng Microsoft Excel theo tài liệu người dùng gửi, phân loại Làm trong 1.0 / Để sau / Bỏ qua (Mục 5.13); đưa nhóm hàm tài chính, Name Box đặt tên, Căn giữa qua vùng chọn, Co cho vừa ô, định dạng số tùy chỉnh, Đi tới đặc biệt, Dán đặc biệt có chuyển vị, Bảng (Ctrl+T) có hàng tổng, nhóm hàng/cột lên P1; Power Query, Macro/VBA, Add-in, OneDrive/SharePoint không làm.',
 'Dự thảo 3.30: chế độ tập trung trên máy cảm ứng chỉ để đọc, màn hình chỉ có trang và nút Thoát, phóng to thu nhỏ bằng hai ngón; thay cách hai nút của dự thảo 3.29 (Mục 7.10, yêu cầu 29/12/2026).',
 'Dự thảo 3.29: chế độ tập trung trên máy cảm ứng thu hàng thẻ tệp và thanh trạng thái thành hai nút, vùng giờ và pin của Android trong suốt để văn bản hiện hết màn hình (Mục 7.10, yêu cầu 29/12/2026).',
 'Dự thảo 3.28: cấp phép dùng thử bằng mã kích hoạt trực tuyến (Mục 7.12, yêu cầu 27/12/2026) – có giấy phép mới sửa và lưu được tệp; chưa có giấy phép vẫn mở, đọc, in được. Áp dụng cho bản Windows, macOS, Linux và Android.',
 'Dự thảo 3.27: bản di động có nút khóa bàn phím nổi ở góc dưới bên phải trang; mở tệp có sẵn thì bàn phím khóa sẵn để xem, chạm nút mới gõ (Mục 7.10, duyệt 27/12/2026). Gói phát hành của cả hai bản làm rối mã giao diện để chống dịch ngược: đổi tên biến, mã hóa câu chữ, không xáo trộn luồng chạy để giữ tốc độ.',
 'Dự thảo 3.26: bản di động bỏ thanh màu phía trên, dời các nút lên hàng thẻ tệp; cỡ trang và cỡ giao diện thành hai nút ở thanh dưới (Mục 7.10, duyệt 26/12/2026).',
 'Dự thảo 3.25: thao tác kéo bằng ngón tay trong cả ba ứng dụng bản di động (Mục 7.10, yêu cầu 26/12/2026) – kéo biểu đồ, ảnh, hình, bảng, hộp thoại; đổi rộng cột, cao hàng; vuốt chuyển trang khi trình chiếu; Cắt, Dán theo chữ đang chọn.',
 'Dự thảo 3.24: bôi đen nhiều ô bằng ngón tay trong Sheet bản di động (Mục 7.10, yêu cầu 26/12/2026) – hai chấm tròn ở góc vùng chọn, tự cuộn ở mép lưới, chọn nhiều cột/hàng và vùng trong công thức.',
 'Dự thảo 3.23: mật khẩu bảo vệ tệp như Office (Mục 7.11, yêu cầu 19/12/2026) – mở được tệp Word/Excel/PowerPoint có mật khẩu (hộp hỏi mật khẩu khi mở; mã hóa Agile của Office 2010 trở đi, Standard của Office 2007, RC4 của tệp .doc/.xls/.ppt 97–2003); đặt và gỡ mật khẩu mở tệp ở Tệp › Thông tin › Bảo vệ tài liệu › Mã hóa bằng mật khẩu và ở Lưu thành › Tùy chọn chung (mật khẩu mở, mật khẩu sửa, khuyên mở chỉ đọc); tệp có mật khẩu sửa mở ở chế độ Chỉ đọc khi không nhập mật khẩu.',
 'Dự thảo 3.22: thẻ ngữ cảnh Danh sách dùng chung bản máy tính và bản di động (Mục 7.10, góp ý 19/12/2026, người dùng đã duyệt bản thiết kế) – đặt con trỏ vào danh sách thì hiện thẻ Danh sách: kiểu dấu và kiểu số bày sẵn, Lên cấp/Xuống cấp, Đánh số lại từ 1/Tiếp tục/Bắt đầu từ, thụt lề bằng nút − / + (bước 0,25 cm), Bỏ danh sách; tay nắm ⋮⋮ trước dấu đầu dòng kéo ngang để đổi cấp bằng chuột hoặc ngón tay. Bản di động: chạm đúp bôi đen kèm hai tay cầm đầu/cuối, chạm giữ mở lệnh đúng chỗ chạm, khóa phóng cả giao diện.',
 'Dự thảo 3.21: bản di động khi cắm màn hình ngoài (Samsung DeX, chế độ máy tính của Android qua Type-C) dùng nguyên giao diện bản Windows/Mac – Ribbon đầy đủ, thanh trạng thái, thu phóng, cỡ giao diện, ngăn bên như bản máy tính; rút màn hình ngoài tự về giao diện cảm ứng, tài liệu giữ nguyên (Mục 7.10). Cùng một tệp hiển thị giống hệt nhau ở bản máy tính và bản di động (cùng chia trang, ngắt dòng) như Word.',
 'Dự thảo 3.20: thiết kế lại giao diện màn trong máy gập và máy tính bảng (Mục 7.10, góp ý bản APK 1.0.5 ngày 18/12/2026, người dùng đã duyệt bản thiết kế) – không bê Ribbon máy tính vào: thanh tiêu đề gọn, một hàng thẻ và MỘT hàng lệnh lớn cho mỗi thẻ kèm nút Thêm mở đủ lệnh; nút thu phóng nổi chỉ phóng nội dung (có nhãn Tài liệu/Trang tính/Trang chiếu), chụm hai ngón cũng chỉ phóng nội dung; cỡ giao diện chỉnh bằng nút A−/A+ riêng; Sheet hàng ô lớn dễ chạm; Slide dải hình thu nhỏ dọc; gập nửa máy thì nửa dưới là bảng lệnh; bản di động nhận đủ các sửa của bản máy tính sau 1.0.5.',
 'Dự thảo 3.19: bản P.Office cho thiết bị di động (Mục 7.10) theo yêu cầu 17/12/2026 – người dùng chốt làm cả Android và iOS, Android chạy thử trước; dùng chung lõi với bản máy tính qua Tauri 2 mobile; giao diện cảm ứng theo cách vận hành của Office trên điện thoại và máy tính bảng, chạy trên điện thoại dạng thanh, máy tính bảng và máy gập Galaxy Z Fold 6/7/8, iPhone Duo (màn ngoài bố cục điện thoại, màn trong bố cục máy tính bảng, gập/mở không mất trạng thái); đợt đầu mở, xem, sửa vừa phải, lưu, chia sẻ, xuất PDF.',
 'Dự thảo 3.18: làm W29 trang ngang xen trang dọc theo section như Word (hiện, chia trang, in, lưu đúng khổ từng section; Lề/Hướng/Khổ giấy theo section chứa con trỏ; Từ điểm này trở đi) và W30 theo góp ý 16:03 17/12/2026 – Thiết lập trang › Áp dụng cho thêm lựa chọn riêng Mọi trang dọc / Mọi trang ngang (Mục 7.9).',
 'Dự thảo 3.17: kết quả chạy thử trên tài liệu lớn trước khi dựng bản 1.0.4 (Mục 7.9) – Writer tài liệu 293 trang đủ ngữ cảnh (W28), Sheet sổ 5.000 giao dịch đủ ngữ cảnh (S31), các lỗi tìm ra đã sửa; dựng bản chạy thử 1.0.4; kế hoạch trang ngang xen trang dọc theo section như Word (W29).',
 'Dự thảo 3.16: tiếp góp ý chạy thử bản 1.0.3 (Mục 7.9) – đã làm hình vẽ của Word (W13); giữ đúng phông của tệp gốc theo phông chủ đề và ngôn ngữ (W25); đổi phông, cỡ chữ, đậm/nghiêng cả tài liệu dài tức thì (W26); bảng dài nhiều trang ngắt hàng theo dòng, lặp hàng tiêu đề khi bật Lặp lại hàng tiêu đề như Word (W24); kéo cạnh, đường kẻ cột/hàng của bảng tràn ra ngoài lề và kéo cột trên thước như Word (W27); xem nhiều trang cạnh nhau khi thu nhỏ hoặc màn hình rộng, vẫn soạn thảo được (W18).',
 'Dự thảo 3.15: góp ý chạy thử bản 1.0.3 (Mục 7.9) – Writer hiện và sửa được hình vẽ của Word (đường thẳng, hình khối, hộp văn bản, nhóm hình, kiểu DrawingML và VML) đặt đúng vị trí neo như Word và lưu lại nguyên vẹn; nhiều trang cạnh nhau khi thu nhỏ hoặc màn hình rộng; thước có dấu thụt lề; in đen trắng theo cài đặt máy in; Enter/Ctrl+Enter sang trang không nhảy trang; hộp thoại kéo được; đầu/chân trang tự đẩy nội dung; bộ kịch bản kiểm thử soạn thảo; Sheet giữ viền khi cố định ngăn, Xuống dòng tự giãn hàng, nút Gộp & căn giữa bật/tắt như Excel. Số bản kế tiếp 1.0.4.',
 'Dự thảo 3.14: sửa và bổ sung sau chạy thử bản 1.0.1/1.0.2 (Mục 7.8) theo cách vận hành của Office cho Windows – Sheet ẩn hàng thật, Thiết lập trang và Xem ngắt trang, Định dạng có điều kiện, Định dạng như bảng (60 kiểu), Chèn/Xóa/Định dạng, hộp Định dạng ô, Tìm & Chọn; Slide mở PowerPoint giữ nguyên định dạng; Writer và Slide vận hành như Word/PowerPoint (Hoàn tác riêng, phím tắt, định dạng theo ngữ cảnh, menu chuột phải). Làm 11 lệnh P2 trước bản 1.0.3: Chuyển văn bản ↔ bảng; Tổng phụ và dàn ý; Goal Seek; Bảo vệ sổ làm việc và Cho phép sửa vùng; Trộn thư; PivotTable và Slicer; Sparkline; Vẽ bảng, Phương trình, Trích dẫn và Tài liệu tham khảo; So sánh, Kết hợp, Xem song song, Chặn tác giả; Dạng xem tùy chỉnh, Ảnh nền trang tính, Nhận xét luồng; Video và Âm thanh trong Slide. Số bản 1.0.3.',
 'Dự thảo 3.13: sửa lỗi và bổ sung sau chạy thử bản 1.0.0 theo góp ý của người dùng ngày 16/12/2026 (Mục 7.8), bốn đợt: (1) mở tệp Word thật ra đúng bố cục – viền trang w:pgBorders kể cả viền họa tiết, giãn dòng “đơn”/“bội số” theo chiều cao tự nhiên của phông, đường lưới theo dòng chữ, Ranh giới văn bản, ngăn Nhận xét theo chế độ đánh dấu; (2) Writer soạn thảo như Word – Chép định dạng mọi thuộc tính và chép hàng loạt, đánh số đề mục 9 cấp kiểu tùy ý, dấu đầu dòng tùy chỉnh, Kiểu (Style) đủ tính năng Word nhưng trình bày gọn, mục lục theo số cấp tùy chọn, bảng chọn cột/hàng và chèn cột, tắt kiểm tra chính tả, đổi tên người nhận xét, hỏi lưu khi đóng tệp, tài liệu mới là trang trắng, biểu tượng nét mảnh cho mọi menu và tên lệnh nêu rõ đối tượng; (3) đầu/chân trang và số trang theo section như Word, vị trí số trang tùy chỉnh cho in hai mặt/đóng quyển, thiết kế đầu/chân trang tự do có mẫu riêng, in hai mặt trong bảng In với trang số 1 luôn ở mặt trước; (4) phím tắt chạy ở cả ba ứng dụng (Ctrl/⌘), Sheet kéo cột mượt – bấm đúp tự vừa – chọn nhiều vùng – chép định dạng như Word – phân cách hàng nghìn, Writer chọn nhiều vùng bằng Ctrl/⌘, in thẳng tới máy in của máy tính và Xuất PDF một bước (không còn treo), ô chọn phông liệt kê mọi phông đã cài, gõ phím trên văn bản 100 trang nhanh gấp đôi (0,05 giây); số bản 1.0.1.',
 'Dự thảo 3.12: Đợt 6 – đóng gói máy tính và bàn giao (Mục 7.7): vỏ ứng dụng Tauri 2 (cửa sổ hệ điều hành thật, menu ứng dụng tiếng Việt, mở tệp bằng bấm đúp trong Finder/Explorer nhờ liên kết đuôi .docx/.xlsx/.pptx, kéo thả tệp từ hệ điều hành kèm đường dẫn thật để lưu lại đúng chỗ, mỗi tệp một cửa sổ thật khi người dùng chọn, hỏi khi đóng cửa sổ còn thay đổi chưa lưu, in và xuất PDF qua cửa sổ in riêng và hộp thoại in của hệ điều hành, chụp màn hình trên macOS/Windows); quy trình dựng gói tự động trên GitHub Actions cho macOS (.dmg universal), Windows (.msi và .exe) và Linux (.AppImage và .deb); hướng dẫn sử dụng và bảng phím tắt (docs/HUONG_DAN_SU_DUNG.md); số bản 1.0.0 (bản chạy thử, chưa cấp phép bản quyền theo quyết định 15/12/2026); cập nhật Mục 8, 10.1, 11 và 12.',
 'Dự thảo 3.11: Đợt 5 – kiểm thử toàn bộ hoàn thành (Mục 7.6): kịch bản Playwright tự duyệt 1.686 lượt bấm qua mọi lệnh Ribbon, menu thả xuống, thư viện, nút mở hộp thoại và menu chuột phải của ba ứng dụng (0 lỗi JavaScript, 0 hộp thoại kẹt; 27 lệnh còn báo “bản dựng sau” đều thuộc P2/P3 hoặc cần bản cài đặt); bộ 42 tệp tương thích sinh bằng openpyxl, python-docx, python-pptx và LibreOffice mở – lưu – mở lại đạt 42/42, qua đó sửa 7 lỗi (trang tính rất ẩn, ô chữ dạng số, số có định dạng @, hàng tiêu đề in mặc định, đầu trang kế thừa section, kích thước trang chiếu sai 172 EMU, khai báo XML khi lưu tệp LibreOffice); đo hiệu năng theo Mục 9 (bảng 100.000 ô, văn bản 100 trang, bài 100 trang chiếu) và viết lại thuật toán chia trang Writer theo ba pha đo – ghi – hiệu chỉnh: gõ phím trên văn bản 100 trang từ ~10 giây xuống 0,13 giây; bổ sung các lệnh P1 còn thiếu (Writer: Cửa sổ mới và Chia đôi đồng bộ hai chiều; menu chuột phải Slide; Mở tệp từ thanh tab); cập nhật Mục 8, 9, 10.1 và tiêu chí kiểm thử (Mục 11). Tiếp theo: Đợt 6 đóng gói Tauri và bàn giao.',
 'Dự thảo 3.10: Đợt 4d – phần dùng chung ba ứng dụng hoàn thành (Mục 7.2–7.5): in và xuất PDF thật từ đúng bố cục trang (Writer theo từng trang đã chia, Sheet chia trang theo độ rộng cột/chiều cao hàng thật với vùng in, hàng tiêu đề lặp, ngắt trang, co giãn, đầu/chân trang có mã; Slide toàn trang, trang ghi chú, dàn ý, tài liệu phát tay 1/2/3/4/6/9 trang một tờ); bộ máy biểu đồ dùng chung ghi/đọc DrawingML Chart ở cả XLSX (liên kết vùng nguồn, Excel tính lại được) và DOCX (ngoài PPTX đã có); 8 mẫu văn bản hành chính theo Nghị định 30/2020 mở từ Center và Tệp › Mới; tự lưu phục hồi sau sự cố (bản chụp định kỳ, danh sách phục hồi ở Center). Kiểm thử: 34 đơn vị + 11 kịch bản giao diện đạt; Đợt 4 kết thúc, chuyển sang Đợt 5 kiểm thử toàn bộ.',
 'Dự thảo 3.9: Đợt 4c – Slide hoàn thiện các mục P1 còn lại (Mục 6.15): bảng và biểu đồ chèn/sửa trực tiếp trên trang chiếu (bảng trong tệp PPTX mở ra sửa được, biểu đồ Excel đọc thành biểu đồ P.Office; ghi lại thành bảng/biểu đồ PowerPoint thật), kích thước trang chiếu 16:9 / 4:3 / 16:10 / A4 / tùy chỉnh, Cắt–Sao chép–Dán, Chép định dạng, Dấu đầu dòng/Đánh số, Sắp xếp lớp, Kiểu nhanh, Tìm và thay thế, Ngăn Chọn (ẩn/đổi tên đối tượng), Liên kết và hành động, Nhận xét có trả lời, đường lưới và đường căn; cập nhật Mục 10.1 và tiêu chí kiểm thử (Mục 11).',
 'Dự thảo 3.8: Đợt 4b – Writer hoàn thiện các mục P1 còn lại (Mục 4.34): ngăn Kiểu, Dấu trang, Tham chiếu chéo, Danh mục bảng/hình tự cập nhật, chú thích tự đánh số; đề mục/chú thích có neo được ghi thành bookmark trong DOCX; kiểm tra chính tả tiếng Việt (F7) dùng chung ba ứng dụng theo luật cấu tạo âm tiết, gợi ý sửa, từ điển người dùng (Mục 7.1); cập nhật Mục 8, 10.1 và tiêu chí kiểm thử (Mục 11).',
 'Dự thảo 3.7: Đợt 4a – Sheet hoàn thiện các mục P1 còn lại (Mục 5.17): ảnh và đối tượng vẽ trong XLSX (đọc/ghi phần vẽ, biểu đồ Excel giữ nguyên), chia cửa sổ 2/4 ngăn, cửa sổ mới đồng bộ, nhóm cột, sắp xếp tùy chỉnh nhiều cấp, tab Vẽ, tăng/giảm cỡ chữ, hộp kiểm, công tắc Tự lưu ở cả ba ứng dụng; cập nhật Mục 10.1 và tiêu chí kiểm thử (Mục 11).',
 'Dự thảo 3.6: hoàn thành Đợt 3 – Slide đọc/ghi PPTX bằng bộ đọc/ghi riêng (Mục 6.14): slide, bố cục, master, chủ đề, hình khối, hộp văn bản, ảnh, chuyển tiếp, hiệu ứng, ghi chú, phần, slide ẩn; bảng, biểu đồ, SmartArt, nhóm hình giữ nguyên; chèn ảnh từ tệp; cập nhật tiến độ Mục 10.1 và tiêu chí kiểm thử Slide (Mục 11).',
 'Dự thảo 3.5: hoàn thành Đợt 2 – Writer đọc/ghi DOCX bằng bộ đọc/ghi riêng (Mục 4.32), chia trang theo dòng thật với widow/orphan cơ bản (Mục 4.33); cập nhật tiến độ Mục 10.1; kiểm thử tự động mở rộng (Mục 11).',
 'Dự thảo 3.4: bắt đầu xây dựng phần mềm thật theo quyết định 15/12/2026 (làm toàn bộ phạm vi bản 1.0, kiểm thử toàn bộ, rồi mới đóng gói). Chốt công nghệ đã thử nghiệm ở Đợt 1 (Mục 8): bộ đọc/ghi OOXML riêng (JSZip + XML), lưới ảo Sheet, lớp tệp dùng chung, bộ kiểm thử tự động Vitest + Playwright. Ghi lộ trình 6 đợt và tiến độ Đợt 1 (Mục 10); bổ sung tiêu chí kiểm thử tự động (Mục 11).',
 'Dự thảo 3.3: màu nhấn P.Office Writer chốt lại là xanh dương 3C81B5 theo mẫu màu người dùng gửi 15/12/2026 (thay 283593 của dự thảo 3.2); Sheet và Slide giữ nguyên (Mục 3.6).',
 'Dự thảo 3.2: đổi màu nhấn P.Office Writer sang xanh tím than 283593 (thay 1F4E79) theo yêu cầu 15/12/2026; Sheet và Slide giữ nguyên (Mục 3.6).',
 'Dự thảo 3.1: mở nhiều tệp trong một cửa sổ theo tab hoặc mỗi tệp một cửa sổ riêng, giống phần mềm chỉnh sửa PDF (Mục 3.2, 3.7); bảng chọn màu dùng chung giống nhau ở ba ứng dụng (Mục 3.6).',
 'Dự thảo 3.0: bổ sung theo yêu cầu khi dùng thử giao diện 0.5 và đối chiếu ảnh Ribbon Excel (Trang đầu, Chèn, Vẽ, menu chuột phải tab trang tính): Center xóa/ghim mục Gần đây (Mục 7); Sheet kéo giãn linh hoạt hàng/cột và hộp thoại kích thước (Mục 5.2); menu chuột phải tab trang tính đầy đủ như Excel (Mục 5.2); Ctrl + con lăn chuột thu phóng ở cả ba ứng dụng (Mục 3.2); tab Vẽ cho Sheet dùng chung bộ bút với Writer và Slide, nút tăng/giảm cỡ chữ và thập phân, rà soát các lệnh còn thiếu trên Ribbon Excel (Mục 5.14); menu lệnh có biểu tượng minh họa như Excel (Mục 5.15); bảng ánh xạ lệnh Sheet ↔ cấu trúc XLSX để mở tệp Excel không lỗi (Mục 5.16).',
 'Dự thảo 2.9: CHỐT tên ứng dụng con là P.Office Writer, P.Office Sheet, P.Office Slide và màu nhấn Writer 1F4E79, Sheet 0F766E, Slide 9D174D (Mục 3.6, Mục 13); nâng P.Office Slide lên mức chi tiết tương đương Writer và Sheet: Slide Master và bố cục tùy chỉnh, Phần (Section), chuyển tiếp có tùy chọn và tự chuyển, hiệu ứng có thời điểm bắt đầu/thời lượng/độ trễ và ngăn hiệu ứng sắp xếp được, Chép hiệu ứng, công cụ khi trình chiếu, thiết lập trình chiếu, đầu/chân trang (Mục 6.7–6.13).',
])
P('Quy ước mức ưu tiên dùng trong toàn bộ tài liệu:',b=True)
T(['Mức','Ý nghĩa','Thời điểm'],[
 ['P1','Bắt buộc, là các chức năng người dùng văn phòng dùng hằng ngày.','Bản phát hành đầu 1.0 (MVP)'],
 ['P2','Quan trọng, dùng thường xuyên ở một số nhóm người dùng.','Các bản 1.x sau MVP'],
 ['P3','Mở rộng, xem xét theo nhu cầu thực tế và phản hồi.','Bản 2.x trở đi'],
],[1200,5400,3192])

# ---------------- 1 ----------------
H1('1. Mục tiêu và định hướng')
P('Xây dựng bộ phần mềm văn phòng mang thương hiệu cá nhân P.OFFICE, gồm ba ứng dụng: P.Office Writer (soạn thảo văn bản, trước đây gọi là Personal Word), P.Office Sheet (bảng tính) và P.Office Slide (trình chiếu), cùng ứng dụng trung tâm P.Office Center. Sản phẩm tập trung vào nghiệp vụ văn phòng phổ biến; ưu tiên dễ sử dụng, tốc độ, ổn định, làm việc ngoại tuyến và khả năng trao đổi tài liệu hai chiều với Microsoft Office.')
BL([
 'Không đặt mục tiêu sao chép toàn bộ Microsoft Office; bao phủ các chức năng thông dụng mà đa số người dùng văn phòng sử dụng, phân kỳ theo mức ưu tiên.',
 'Giao diện bố cục tương tự Microsoft Office (Ribbon, tab, nhóm lệnh, trang Tệp, thanh trạng thái) để người dùng chuyển sang không phải học lại; đồng thời dùng tên, logo, biểu tượng và màu sắc riêng.',
 'Tên lệnh, vị trí lệnh và phím tắt thông dụng giữ theo thói quen người dùng Office để giảm thời gian làm quen.',
 'Hỗ trợ font chữ cài trên hệ điều hành; giữ tên font và thuộc tính định dạng khi trao đổi tài liệu.',
 'Ưu tiên lưu trữ cục bộ, không bắt buộc tài khoản hoặc kết nối Internet cho tác vụ cơ bản.',
 'Tối ưu cho người dùng Việt Nam: giao diện tiếng Việt, gõ tiếng Việt ổn định với các bộ gõ phổ biến, kiểm tra chính tả tiếng Việt, mẫu văn bản hành chính.',
])

# ---------------- 2 ----------------
H1('2. Phạm vi sản phẩm')
T(['Thành phần','Phạm vi chính','Định dạng'],[
 ['P.Office Writer','Soạn thảo; định dạng chữ và đoạn; kiểu (Styles); bảng; bố cục trang; tham chiếu (mục lục, chú thích); rà soát và theo dõi thay đổi; trộn thư; in và xuất PDF.','DOCX, DOTX, RTF, TXT, PDF; mở ODT, DOC (P2)'],
 ['P.Office Sheet','Bảng tính; công thức và hàm văn phòng; định dạng ô; sắp xếp, lọc, công cụ dữ liệu; PivotTable; biểu đồ; bảo vệ; in và xuất PDF.','XLSX, XLTX, CSV, PDF; mở XLS, ODS (P2)'],
 ['P.Office Slide','Tạo và sắp xếp slide; Slide Master; văn bản; ảnh, hình khối, bảng, biểu đồ, sơ đồ; chuyển tiếp và hiệu ứng; trình chiếu và chế độ người thuyết trình.','PPTX, POTX, PDF, PNG/JPG; mở PPT, ODP (P2)'],
 ['P.Office Center','Khởi chạy ứng dụng; tài liệu gần đây; thư viện mẫu; tìm kiếm; thiết lập chung; font; tự lưu và phục hồi.','Quản lý tệp cục bộ'],
],[1800,6000,1992])

# ---------------- 3 GIAO DIỆN ----------------
H1('3. Giao diện người dùng và bố cục')
P('Cả ba ứng dụng dùng chung một khung giao diện theo mô hình Ribbon, bố cục tương tự Microsoft Office: thanh tiêu đề có thanh truy cập nhanh, hàng tab lệnh, dải Ribbon chia nhóm, vùng làm việc ở giữa, các ngăn tác vụ hai bên và thanh trạng thái phía dưới. Khung này được xây dựng một lần dưới dạng thư viện thành phần dùng chung, mỗi ứng dụng chỉ khai báo danh sách tab, nhóm và lệnh của mình.')
IMG('rId20','ui_layout_anatomy.png',CY)
CAP('Hình 2. Bố cục giao diện chung (minh họa trên P.Office Writer) – các số tương ứng bảng dưới')
H2('3.1. Các vùng giao diện')
T(['Số','Thành phần','Mô tả và yêu cầu'],[
 ['1','Thanh truy cập nhanh','Lưu, Hoàn tác, Làm lại; người dùng tự thêm/bớt lệnh; hiển thị trên thanh tiêu đề.'],
 ['2','Thanh tiêu đề','Tên tệp, tên ứng dụng, trạng thái lưu; nút thu nhỏ, phóng to, đóng.'],
 ['3','Ô tìm lệnh (Alt+Q)','Gõ tên lệnh để tìm và thực hiện ngay (ví dụ “ngắt trang”, “gộp ô”); gợi ý lệnh gần đây.'],
 ['4','Tab Tệp','Mở trang Tệp toàn màn hình (Backstage): Mới, Mở, Thông tin, Lưu, In, Xuất, Tùy chọn.'],
 ['5','Hàng tab Ribbon','Các tab cố định theo ứng dụng (Trang đầu, Chèn, Bố cục, Xem lại, Xem…).'],
 ['6','Tab ngữ cảnh','Chỉ hiện khi chọn đối tượng: bảng, ảnh, hình khối, biểu đồ, đầu/chân trang; có màu nhấn riêng.'],
 ['7','Nút tác vụ nhanh','Nhận xét, Xuất PDF, Thu gọn Ribbon; chuyển chế độ hiển thị Ribbon (đầy đủ, chỉ tab, ẩn).'],
 ['8','Nhóm lệnh','Mỗi tab chia nhóm có nhãn; nút lớn cho lệnh chính, nút nhỏ và danh sách thả xuống cho lệnh phụ.'],
 ['9','Nút mở hộp thoại','Góc dưới phải mỗi nhóm; mở hộp thoại đầy đủ (Phông chữ, Đoạn văn, Định dạng ô…).'],
 ['10','Bộ sưu tập (Gallery)','Kiểu, kiểu bảng, hình khối, chủ đề; có xem trước trực tiếp khi rê chuột (Live Preview).'],
 ['11','Ngăn trái','Writer: Dẫn hướng theo Heading; Slide: danh sách hình thu nhỏ; Sheet: không dùng (để rộng lưới).'],
 ['12','Vùng làm việc','Trang giấy, lưới bảng tính hoặc slide; thước ngang/dọc; menu chuột phải và thanh công cụ nhỏ khi chọn văn bản.'],
 ['13','Ngăn tác vụ phải','Nhận xét, theo dõi thay đổi, định dạng hình, ngăn hiệu ứng, ngăn chọn đối tượng; đóng/mở và kéo đổi độ rộng.'],
 ['14','Thanh trạng thái (trái)','Trang/số từ (Writer), tổng/trung bình/đếm (Sheet), số slide (Slide); ngôn ngữ; trạng thái tự lưu.'],
 ['15','Thanh trạng thái (phải)','Chuyển chế độ xem; thanh trượt thu phóng và tỷ lệ %; bấm tỷ lệ để về 100%. Ở cả ba ứng dụng: Ctrl + con lăn chuột (hoặc Ctrl + vuốt hai ngón trên bàn di) thu phóng vùng làm việc theo bước 10% trong khoảng 25–300%, Ctrl+0 về 100%; con lăn không giữ Ctrl thì cuộn như bình thường.'],
],[600,2300,6892])
H2('3.2. Thành phần giao diện dùng chung')
BL([
 'Ribbon thích ứng: khi cửa sổ hẹp, nhóm lệnh tự thu gọn thành nút thả xuống theo thứ tự ưu tiên; hỗ trợ màn hình từ 1024 px và tỷ lệ hiển thị 100–200%.',
 'KeyTips: nhấn Alt hiện chữ cái tắt trên từng tab và lệnh để thao tác hoàn toàn bằng bàn phím.',
 'Thanh công cụ nhỏ (Mini Toolbar) khi bôi đen văn bản; menu chuột phải theo ngữ cảnh đối tượng.',
 'Tùy chọn dán (Paste Options) sau khi dán: giữ định dạng nguồn, hợp nhất định dạng, chỉ giữ văn bản, ảnh.',
 'Xem trước trực tiếp (Live Preview) khi rê chuột qua font, kiểu, màu, chủ đề.',
 'Giao diện sáng/tối, màu nhấn theo ứng dụng; chế độ tương phản cao; có thể tùy biến Ribbon (thêm tab/nhóm riêng – P2).',
 'Hộp thoại dùng chung: Phông chữ, Đoạn văn, Ký hiệu, Chèn ảnh, Tìm và Thay thế, In, Tùy chọn.',
 'Mở nhiều tệp cùng lúc: theo tab trong một cửa sổ hoặc mỗi tệp một cửa sổ riêng (Mục 3.7); chia đôi cửa sổ, xem song song (P2).',
])
H2('3.3. Trang Tệp (Backstage)')
T(['Mục','Chức năng','Ưu tiên'],[
 ['Trang chủ / Mới','Tạo tài liệu trống hoặc từ mẫu; danh sách tài liệu gần đây, đã ghim.','P1'],
 ['Mở','Mở từ máy, thư mục gần đây, thư mục mạng; mở tệp được bảo vệ bằng mật khẩu.','P1'],
 ['Thông tin','Thuộc tính tài liệu (tác giả, tiêu đề, từ khóa); bảo vệ tài liệu; kiểm tra tài liệu trước khi chia sẻ (P2); quản lý phiên bản tự lưu.','P1/P2'],
 ['Lưu / Lưu thành','Lưu, lưu thành định dạng khác, lưu thành mẫu; cảnh báo khi định dạng đích làm mất tính năng.','P1'],
 ['In','Xem trước khi in cùng trang thiết lập: máy in, số bản, phạm vi trang, in hai mặt, khổ giấy, lề, số trang/tờ.','P1'],
 ['Xuất','Xuất PDF (có mục lục bookmark), xuất ảnh (Slide), đổi định dạng.','P1'],
 ['Chia sẻ','Gửi tệp qua ứng dụng thư mặc định dưới dạng đính kèm hoặc PDF.','P2'],
 ['Tùy chọn','Chung, hiển thị, chính tả, lưu, ngôn ngữ, tùy biến Ribbon và thanh truy cập nhanh, nâng cao.','P1'],
],[1900,6692,1200])
H2('3.4. Phím tắt thông dụng')
P('Giữ các phím tắt quen thuộc để người dùng chuyển sang không phải học lại. Danh sách đầy đủ được chốt trong SRS và cho phép xem trong Tùy chọn.')
T(['Nhóm','Phím tắt'],[
 ['Chung','Ctrl+N mới; Ctrl+O mở; Ctrl+S lưu; F12 lưu thành; Ctrl+P in; Ctrl+Z / Ctrl+Y hoàn tác / làm lại; Ctrl+C / X / V; Ctrl+A chọn tất cả; Ctrl+F tìm; Ctrl+H thay thế; Ctrl+K chèn liên kết; Alt+Q tìm lệnh.'],
 ['Định dạng','Ctrl+B / I / U đậm / nghiêng / gạch chân; Ctrl+L / E / R / J căn trái / giữa / phải / đều; Ctrl+Shift+> / < tăng / giảm cỡ chữ; Ctrl+Shift+C / V sao chép / dán định dạng; Ctrl+Space xóa định dạng ký tự.'],
 ['Writer','Ctrl+Enter ngắt trang; Ctrl+1 / 2 / 5 giãn dòng; Ctrl+Alt+1..3 Heading 1–3; Ctrl+Shift+E bật/tắt theo dõi thay đổi; F7 kiểm tra chính tả.'],
 ['Sheet','F2 sửa ô; F4 đổi kiểu tham chiếu $; Alt+= tổng tự động; Ctrl+; ngày hiện tại; Ctrl+Shift+L bật lọc; Ctrl+T định dạng bảng; Ctrl+1 định dạng ô; Ctrl+mũi tên di chuyển đến cuối vùng dữ liệu.'],
 ['Slide','Ctrl+M slide mới; Ctrl+D nhân bản; F5 trình chiếu từ đầu; Shift+F5 từ slide hiện tại; B/W màn hình đen/trắng; số + Enter đến slide; Ctrl+G nhóm đối tượng.'],
],[1500,8292])
H2('3.5. Ngôn ngữ và bản địa hóa')
BL([
 'Giao diện tiếng Việt mặc định, có tiếng Anh; tên lệnh tiếng Việt kèm chú giải tên tiếng Anh tương đương trong tooltip để người dùng tra cứu tài liệu hướng dẫn Office.',
 'Tên hàm bảng tính giữ nguyên tiếng Anh (SUM, VLOOKUP…) để tương thích tệp và tài liệu tham khảo.',
 'Định dạng số, ngày, tiền tệ theo vùng (dấu phẩy thập phân, dấu chấm phân cách hàng nghìn, đồng ₫); dấu phân cách đối số hàm “;” hoặc “,” theo thiết lập vùng.',
 'Gõ tiếng Việt ổn định với các bộ gõ phổ biến (Telex, VNI; Unikey, EVKey, bộ gõ hệ điều hành), kể cả khi gõ trong ô bảng tính, hộp văn bản và ô tìm kiếm.',
])
H2('3.6. Nhận diện thương hiệu và lưu ý sở hữu trí tuệ')
BL([
 'Bố cục và cách tổ chức lệnh tương tự Microsoft Office, nhưng không sao chép biểu tượng, logo, hình ảnh, âm thanh hay tài liệu của Microsoft.',
 'Bộ biểu tượng tự thiết kế hoặc dùng bộ biểu tượng mã nguồn mở có giấy phép cho phép dùng thương mại; thống nhất phong cách và màu nhận diện P.OFFICE.',
 'Tên ứng dụng con đã chốt (dự thảo 2.9): P.Office Writer (soạn thảo), P.Office Sheet (bảng tính), P.Office Slide (trình chiếu), cùng P.Office Center.',
 'Màu nhấn đã chốt cho từng ứng dụng: Writer xanh dương 3C81B5 (theo mẫu màu người dùng gửi, dự thảo 3.3; trước đó 1F4E79 rồi 283593), Sheet xanh ngọc 0F766E, Slide đỏ mận 9D174D; dùng cho thanh tiêu đề, tab đang chọn, nút chính và biểu tượng ứng dụng; khác bảng màu đặc trưng của Microsoft.',
 'Bảng chọn màu (màu chữ, tô sáng, tô nền, viền, màu trang, màu tab) là một bảng dùng chung, giống nhau ở cả ba ứng dụng và trình bày như Excel: 10 cột màu chủ đề với 5 sắc độ sáng/tối, hàng màu chuẩn, mục Không màu/Tự động và Màu khác… (bổ sung dự thảo 3.1 theo góp ý 15/12/2026). Bộ màu chủ đề của tài liệu Writer chỉ áp dụng cho kiểu đề mục, không làm đổi bảng chọn màu.',
 'Không dùng “Microsoft”, “Office”, “Word”, “Excel”, “PowerPoint” trong tên sản phẩm, logo, quảng cáo; chỉ dùng khi mô tả khả năng tương thích (ví dụ “mở và lưu tệp DOCX, XLSX, PPTX”).',
 'Không đóng gói font thuộc bản quyền Microsoft; dùng font của hệ điều hành và font mã nguồn mở cho giao diện.',
 'Trước khi phát hành thương mại cần rà soát pháp lý về nhãn hiệu (tên P.OFFICE và tên ứng dụng con) và thiết kế giao diện.',
])

# ---------------- 4 WRITER ----------------
H2('3.7. Mở nhiều tệp: theo tab trong một cửa sổ hoặc mỗi tệp một cửa sổ (P1)')
P('Yêu cầu 15/12/2026: làm giống phần mềm chỉnh sửa PDF – người dùng chọn mở nhiều tệp trong cùng một cửa sổ (thanh tab tệp) hoặc mở mỗi tệp một cửa sổ riêng. Áp dụng chung cho cả ba ứng dụng; một cửa sổ có thể chứa đồng thời tài liệu Writer, bảng tính Sheet và trình chiếu Slide.')
BL([
 'Thanh tab tệp nằm trên cùng cửa sổ, phía trên thanh tiêu đề của ứng dụng: tab Trang chủ (P.Office Center) luôn ở đầu; mỗi tệp một tab gồm huy hiệu màu ứng dụng (W/S/P), tên tệp và nút đóng; nút + để tạo tệp mới (Writer, Sheet, Slide) hoặc mở tệp; bên phải hiện số tệp đang mở trong cửa sổ.',
 'Chuyển tab bằng bấm chuột hoặc Ctrl+Tab / Ctrl+Shift+Tab; đóng bằng nút ×, bấm chuột giữa hoặc Ctrl+W; kéo thả để đổi thứ tự tab. Tài liệu ở tab không hiện vẫn giữ nguyên trạng thái (vị trí con trỏ, vùng chọn, lịch sử hoàn tác) và không nhận phím tắt.',
 'Menu chuột phải trên tab: Mở trong cửa sổ riêng (tách tab ra cửa sổ mới), Đóng, Đóng các tab khác, Đóng tất cả. Kéo tab ra ngoài cửa sổ để tách – P2.',
 'Tùy chọn trong Tệp › Tùy chọn › Mở tệp (và trong menu +): "Nhiều tệp trong một cửa sổ" (mặc định) hoặc "Mỗi tệp một cửa sổ riêng". Ở chế độ cửa sổ riêng, mở tệp từ Center hoặc từ hộp thoại Mở luôn tạo cửa sổ mới; cửa sổ mới vẫn có thanh tab để người dùng kéo thêm tệp vào nếu muốn.',
 'Tiêu đề cửa sổ hệ điều hành theo tệp đang hiện: "Tên_tệp – P.Office Sheet"; khi đóng cửa sổ có tệp chưa lưu thì hỏi lưu từng tệp (Lưu tất cả / Không lưu / Hủy).',
 'Bản đóng gói máy tính (Mục 8): mỗi cửa sổ là một cửa sổ hệ điều hành thật, nhận kéo thả tệp vào thanh tab để mở; mở tệp từ Explorer/Finder tuân theo tùy chọn trên; nhớ danh sách tệp đang mở để phục hồi sau sự cố (Mục 7).',
])

H1('4. P.Office Writer – yêu cầu chức năng')
IMG('rId10','writer_ui_mockup.png',CY)
CAP('Hình 3. Minh họa giao diện P.Office Writer – bố cục Ribbon, ngăn Dẫn hướng, ngăn Nhận xét, thanh trạng thái')
H2('4.1. Bố cục Ribbon')
T(['Tab','Nhóm lệnh chính','Ưu tiên'],[
 ['Trang đầu','Bộ nhớ tạm (Dán, Cắt, Sao chép, Chép định dạng); Phông chữ; Đoạn văn; Kiểu; Chỉnh sửa (Tìm, Thay thế, Chọn).','P1'],
 ['Chèn','Trang (trang bìa, trang trắng, ngắt trang); Bảng; Minh họa (ảnh, hình khối, biểu tượng, biểu đồ, sơ đồ); Liên kết (siêu liên kết, dấu trang, tham chiếu chéo); Đầu trang, chân trang, số trang; Văn bản (hộp văn bản, chữ nghệ thuật, chữ hoa lớn đầu đoạn, ngày giờ); Ký hiệu, phương trình.','P1 (sơ đồ, phương trình: P2)'],
 ['Thiết kế','Chủ đề; bộ kiểu tài liệu; màu, phông, khoảng cách đoạn; hình mờ; màu trang; viền trang theo từng section.','P1 (viền trang); P2 (còn lại)'],
 ['Bố cục','Lề, hướng, khổ giấy, cột, ngắt trang/section; căn dọc trang theo section; số dòng, ngắt từ (P3); thụt lề và khoảng cách đoạn; sắp xếp đối tượng (bao quanh văn bản, căn, xoay, nhóm).','P1'],
 ['Tham chiếu','Mục lục; chú thích cuối trang và cuối tài liệu; trích dẫn và danh mục tài liệu tham khảo; chú thích hình/bảng và danh mục hình, bảng; chỉ mục.','P1 (trích dẫn, chỉ mục: P2)'],
 ['Thư tín','Trộn thư từ danh sách Sheet/CSV; chèn trường; xem trước kết quả; xuất từng văn bản hoặc gộp; phong bì, nhãn.','P2'],
 ['Xem lại','Chính tả và ngữ pháp; đếm từ; nhận xét; theo dõi thay đổi; chấp nhận/từ chối; so sánh tài liệu; hạn chế chỉnh sửa.','P1 (so sánh: P2)'],
 ['Xem','Chế độ xem (đọc, bố cục in, bố cục web, dàn ý, bản nháp); chế độ tập trung; di chuyển trang (dọc, lật ngang); hiển thị (thước, đường lưới, ngăn Dẫn hướng); thu phóng (100%, một trang, nhiều trang, độ rộng trang); cửa sổ (mới, sắp xếp, chia đôi, xem song song, cuộn đồng bộ, chuyển cửa sổ). Chi tiết ở Mục 4.11.','P1 (xem song song, chế độ tập trung: P2)'],
 ['Tab ngữ cảnh','Thiết kế bảng, Bố cục bảng; Định dạng ảnh; Định dạng hình; Đầu trang và chân trang; Phương trình.','P1'],
],[1500,6892,1400])
H2('4.2. Soạn thảo và định dạng chữ')
BL([
 'Nhập, sửa, xóa, chọn, sao chép, cắt, dán; hoàn tác và làm lại nhiều bước; tìm kiếm và thay thế.',
 'Tìm nâng cao: phân biệt hoa/thường, cả từ, ký tự đại diện, tìm theo định dạng và ký tự đặc biệt (ngắt đoạn, tab); Đi tới trang/heading/bảng.',
 'Font, cỡ chữ, đậm, nghiêng, gạch chân (nhiều kiểu), gạch ngang, chỉ số trên/dưới, màu chữ, tô sáng, giãn cách ký tự, hiệu ứng chữ cơ bản.',
 'Đổi kiểu chữ hoa/thường; xóa định dạng; sao chép định dạng (Format Painter); tùy chọn dán.',
 'Styles: Normal, Title, Subtitle, Heading 1–9, Quote, Caption…; tạo, sửa, cập nhật kiểu theo vùng chọn; ngăn Kiểu; danh sách Bullet, Numbering, Multilevel List gắn với Heading.',
 'Tự động sửa (AutoCorrect) và tự định dạng khi gõ: viết hoa đầu câu, danh sách tự động, thay thế cụm từ do người dùng định nghĩa.',
 'Chèn ký hiệu, ký tự đặc biệt; chèn ngày giờ tự cập nhật.',
])
H2('4.3. Paragraph – định dạng đoạn văn')
BL([
 'Căn trái, giữa, phải, đều hai bên; thụt lề trái/phải; First line và Hanging.',
 'Khoảng cách Before/After; giãn dòng Single, 1.5, Double, At least, Exactly, Multiple.',
 'Tab Stops: trái, phải, giữa, thập phân và dấu dẫn; Borders và Shading.',
 'Các tùy chọn phân trang: Widow/Orphan Control, Keep with next, Keep lines together, Page break before.',
 'Hiển thị ký tự định dạng; thước đo; hỗ trợ đơn vị cm, inch và pt.',
])
H2('4.4. Table – bảng và nội dung trong bảng')
BL([
 'Tạo bảng (lưới chọn nhanh, hộp thoại, vẽ bảng); thêm/xóa ô, hàng, cột; gộp/tách ô; tách bảng; chuyển văn bản thành bảng và ngược lại.',
 'Điều chỉnh chiều cao hàng, độ rộng cột; AutoFit Contents/Window; phân phối đều hàng/cột.',
 'Căn chỉnh ngang/dọc; hướng chữ; lề ô; đường viền, màu viền và tô nền; bộ sưu tập kiểu bảng (Table Styles) với tùy chọn hàng tiêu đề, hàng tổng, dải màu.',
 'Lặp hàng tiêu đề khi bảng qua trang; cho phép/không cho phép hàng ngắt qua trang; thuộc tính bảng; sắp xếp dữ liệu trong bảng.',
 'Mỗi ô hỗ trợ nhiều đoạn văn và định dạng chữ/Paragraph như vùng văn bản thông thường: font, cỡ chữ, màu, căn lề, giãn dòng, danh sách và thụt đầu dòng.',
 'Công thức đơn giản trong bảng (SUM, AVERAGE theo hàng/cột) – P2.',
])
H2('4.5. Trang, chèn nội dung và đối tượng')
BL([
 'Khổ giấy A4/A3/A5/Letter và tùy chỉnh; lề (có mẫu lề văn bản hành chính); hướng dọc/ngang theo từng section; ngắt trang, ngắt section; chia cột.',
 'Header, Footer khác nhau cho trang đầu, trang chẵn/lẻ và từng section; số trang với nhiều định dạng, bắt đầu lại số trang.',
 'Ảnh (chèn, cắt, đổi kích thước, xoay, viền, bao quanh văn bản), hình khối, biểu tượng, hộp văn bản, chữ nghệ thuật, chữ hoa lớn đầu đoạn.',
 'Biểu đồ dùng chung bộ máy với P.Office Sheet; sơ đồ (danh sách, quy trình, phân cấp) – P2; phương trình – P2.',
 'Siêu liên kết, dấu trang, tham chiếu chéo đến Heading, hình, bảng.',
 'Hình mờ (watermark) chữ/ảnh, màu trang – P2.',
])
P('Viền trang (Page Borders) và trang bìa – P1:',b=True)
BL([
 'Hộp thoại Viền trang: kiểu Không, Hộp, Bóng, 3-D, Tùy chỉnh (từng cạnh riêng); kiểu nét (đơn, đôi, ba, nét đứt, dày–mỏng…), màu, độ dày; viền họa tiết (Art) dùng bộ họa tiết tự thiết kế – P2.',
 'Phạm vi áp dụng: toàn bộ tài liệu; section hiện hành; chỉ trang đầu của section; mọi trang trừ trang đầu của section. Mỗi section giữ thiết lập viền riêng.',
 'Tùy chọn: đo từ mép giấy hoặc từ lề chữ; khoảng cách trên/dưới/trái/phải; bao quanh đầu trang và chân trang; luôn hiển thị phía trước; căn viền đoạn văn và bảng theo viền trang.',
 'Tạo trang bìa: chèn ngắt section trang mới sau trang bìa; viền trang chỉ áp dụng cho section bìa; căn dọc trang (trên, giữa, đều, dưới) theo section; trang đầu khác (không đầu/chân trang, không đánh số); bắt đầu lại số trang từ section nội dung.',
 'Bộ sưu tập Trang bìa (Chèn > Trang bìa) gồm mẫu tự thiết kế: bìa báo cáo, bìa thuyết minh dự án viền đôi, bìa hồ sơ, bìa luận văn; lưu trang bìa tự tạo vào bộ sưu tập.',
 'Bảo toàn khi trao đổi DOCX: viền trang, phạm vi áp dụng theo section, căn dọc trang và thiết lập trang đầu khác phải mở đúng trong Microsoft Word và xuất PDF đúng.',
])
H2('4.6. Tham chiếu và tài liệu dài')
BL([
 'Mục lục tự động từ Heading, nhiều mẫu, cập nhật toàn bộ hoặc chỉ số trang; liên kết bấm được trong tài liệu và PDF.',
 'Chú thích cuối trang và cuối tài liệu; đổi định dạng số chú thích.',
 'Caption tự đánh số cho hình, bảng; danh mục hình, danh mục bảng.',
 'Ngăn Dẫn hướng: xem cấu trúc Heading, kéo thả để di chuyển cả mục; chế độ Dàn ý.',
 'Trích dẫn và danh mục tài liệu tham khảo (APA, IEEE…), chỉ mục – P2.',
])
H2('4.7. Rà soát, cộng tác và bảo vệ')
BL([
 'Đếm từ/ký tự/đoạn/trang; kiểm tra chính tả tiếng Việt và tiếng Anh khi gõ; từ điển người dùng.',
 'Nhận xét: thêm, trả lời, đánh dấu đã giải quyết, xóa; ngăn Nhận xét.',
 'Theo dõi thay đổi đầy đủ: ghi nhận chèn/xóa/định dạng theo tác giả; chế độ hiển thị (tất cả đánh dấu, đơn giản, không đánh dấu, bản gốc); chấp nhận/từ chối từng thay đổi hoặc tất cả.',
 'So sánh hai phiên bản tài liệu và sinh bản có đánh dấu thay đổi – P2.',
 'Bảo vệ: mã hóa tệp bằng mật khẩu mở; hạn chế chỉnh sửa (chỉ đọc, chỉ nhận xét, chỉ theo dõi thay đổi); đánh dấu bản cuối cùng.',
])
H2('4.8. Trộn thư (P2)')
BL([
 'Nguồn dữ liệu: tệp XLSX/CSV hoặc danh sách nhập tay; chọn, lọc người nhận.',
 'Chèn trường trộn, quy tắc điều kiện đơn giản (If…Then…Else); xem trước từng bản ghi.',
 'Kết quả: một tài liệu gộp, từng tệp riêng hoặc PDF riêng; in phong bì và nhãn.',
])
H2('4.9. Xuất tài liệu')
BL([
 'Xuất PDF giữ font, liên kết và bookmark theo Heading; tùy chọn phạm vi trang, có/không kèm đánh dấu thay đổi, chất lượng chuẩn hoặc tối thiểu; xuất PDF/A – P2.',
 'Lưu thành DOCX, DOTX, RTF, TXT.',
])
H2('4.10. Xem trước khi in và In (P1)')
P('Trang In nằm trong trang Tệp (Ctrl+P), gồm cột thiết lập bên trái và vùng xem trước bên phải; mọi thay đổi thiết lập cập nhật ngay vào bản xem trước.')
T(['Nhóm','Chức năng','Ưu tiên'],[
 ['Vùng xem trước','Hiển thị đúng như bản in (viền trang, đầu/chân trang, hình mờ, màu nền nếu chọn in); chuyển trang trước/sau, nhập số trang; thanh thu phóng; xem một trang, hai trang, nhiều trang; vừa trang.','P1'],
 ['Máy in','Chọn máy in hệ thống, trạng thái máy in, thuộc tính máy in; in ra tệp PDF.','P1'],
 ['Số bản và thứ tự','Số bản in; in theo bộ (collated) hoặc không theo bộ; in đảo thứ tự trang.','P1'],
 ['Phạm vi in','Tất cả; trang hiện tại; vùng chọn; phạm vi tùy chỉnh (1-3, 5, 8-10); theo section (ví dụ p1s2-p3s2); chỉ trang lẻ, chỉ trang chẵn.','P1'],
 ['Nội dung in','In tài liệu; in kèm/không kèm đánh dấu và nhận xét; in danh sách nhận xét, thuộc tính tài liệu, danh sách kiểu – P2.','P1/P2'],
 ['In hai mặt','In một mặt; hai mặt tự động lật cạnh dài/cạnh ngắn; hai mặt thủ công (in trang lẻ, nhắc lật giấy rồi in trang chẵn).','P1'],
 ['Trang giấy','Hướng dọc/ngang; khổ giấy; lề (dùng thiết lập Bố cục hoặc chỉnh nhanh); liên kết sang hộp thoại Thiết lập trang.','P1'],
 ['Co giãn','Số trang trên một tờ (1, 2, 4, 6, 8, 16); co theo khổ giấy (ví dụ tài liệu A4 in ra A5).','P1'],
 ['Tùy chọn in','In màu nền và ảnh nền; in văn bản ẩn; cập nhật trường và mục lục trước khi in; in bản nháp chất lượng thấp – P2.','P1/P2'],
],[1900,6492,1400])
H2('4.11. Chế độ xem và tab Xem (P1)')
T(['Nhóm','Chức năng','Ưu tiên'],[
 ['Bố cục in','Chế độ mặc định, hiển thị trang giấy đúng bản in: lề, đầu/chân trang, viền trang, cột, đối tượng; ẩn/hiện khoảng trắng giữa các trang.','P1'],
 ['Chế độ đọc','Toàn màn hình, ẩn Ribbon; lật trang bằng phím/chuột; độ rộng cột chữ (hẹp, mặc định, rộng); màu trang (trắng, nâu nhạt, đảo màu tối); phóng to ảnh, bảng khi bấm.','P1'],
 ['Bố cục web','Hiển thị không ngắt trang, chữ tự xuống dòng theo cửa sổ; nền và ảnh như trang web.','P1'],
 ['Dàn ý','Hiển thị theo cấp Heading; chọn số cấp hiển thị; nâng/hạ cấp, chuyển lên/xuống cả mục; thu gọn/mở rộng; chỉ hiện dòng đầu; ẩn/hiện định dạng.','P1'],
 ['Bản nháp','Chỉ văn bản, không hiển thị đầu/chân trang và đối tượng nổi; hiện ngắt trang, ngắt section dạng đường kẻ để chỉnh nhanh.','P1'],
 ['Chế độ tập trung','Ẩn Ribbon và thanh công cụ, chỉ còn trang soạn thảo; trình đọc nâng cao (giãn chữ, tô dòng đang đọc, đọc to) – P3.','P2/P3'],
 ['Di chuyển trang','Cuộn dọc; lật ngang từng trang (side to side) kèm hình thu nhỏ.','P1/P2'],
 ['Hiển thị','Thước ngang/dọc; đường lưới; ngăn Dẫn hướng (Heading, hình thu nhỏ trang, kết quả tìm kiếm); hiện/ẩn ký tự định dạng (¶), ranh giới văn bản, vùng cắt.','P1'],
 ['Thu phóng','Hộp thoại thu phóng; 100%; một trang; nhiều trang; độ rộng trang; độ rộng văn bản; thanh trượt trên thanh trạng thái; Ctrl + con lăn chuột.','P1'],
 ['Cửa sổ','Cửa sổ mới cho cùng tài liệu; sắp xếp tất cả; chia đôi cửa sổ; xem song song hai tài liệu, cuộn đồng bộ, đặt lại vị trí; chuyển cửa sổ.','P1 (xem song song: P2)'],
 ['Thanh trạng thái','Nút chuyển nhanh Chế độ đọc, Bố cục in, Bố cục web; số trang, số section, số từ; người dùng chọn mục hiển thị.','P1'],
],[1900,6492,1400])
H2('4.12. Rà soát trong Xem trước khi in và Chế độ đọc (P1)')
P('Người rà soát thường đọc tài liệu ở dạng trang hoàn chỉnh. Vì vậy, ngoài tab Xem lại, các lệnh rà soát chính được đưa vào thanh công cụ Rà soát nổi trong vùng Xem trước khi in, Chế độ đọc và chế độ tập trung, để không phải quay lại chế độ soạn thảo.')
T(['Nhóm','Chức năng','Ưu tiên'],[
 ['Nhận xét','Bôi đen văn bản hoặc bấm vào vị trí trên trang xem trước để chèn nhận xét; trả lời, sửa, xóa, đánh dấu đã giải quyết; đi tới nhận xét trước/sau; ngăn Nhận xét mở bên phải bản xem trước; @ nhắc tên người rà soát – P3.','P1'],
 ['Theo dõi thay đổi','Bật/tắt theo dõi thay đổi (Ctrl+Shift+E) ngay trong xem trước; sửa nhanh văn bản tại chỗ (chèn, xóa, thay từ) được ghi nhận là thay đổi có tên tác giả và thời gian; khóa theo dõi bằng mật khẩu.','P1'],
 ['Chấp nhận/Từ chối','Đi tới thay đổi trước/sau; chấp nhận hoặc từ chối từng thay đổi, tất cả thay đổi hiển thị, tất cả thay đổi của một người, hoặc chấp nhận tất cả và tắt theo dõi; ngăn Danh sách sửa đổi tóm tắt số lượng chèn/xóa/định dạng/nhận xét.','P1'],
 ['Hiển thị đánh dấu','Chọn chế độ: Đánh dấu đơn giản, Tất cả đánh dấu, Không đánh dấu (bản cuối), Bản gốc; hiển thị sửa đổi trong bóng chú thích lề phải hoặc ngay trong dòng; lọc theo loại (chèn/xóa, định dạng, nhận xét) và theo người rà soát; mỗi người một màu.','P1'],
 ['Tô sáng và ghi chú nhanh','Tô sáng văn bản, đánh dấu cần xem lại; ghi chú tay bằng bút/chuột trên trang (lưu như nhận xét) – P3.','P2/P3'],
 ['In và xuất kèm rà soát','Bản xem trước phản ánh đúng chế độ đánh dấu đang chọn; in/xuất PDF kèm hoặc không kèm đánh dấu và nhận xét; in riêng danh sách đánh dấu; bóng chú thích tự thu nhỏ trang để vừa lề khi in.','P1'],
 ['Bảo vệ khi rà soát','Khi tài liệu ở chế độ hạn chế “chỉ nhận xét” hoặc “chỉ theo dõi thay đổi”, thanh Rà soát chỉ bật đúng các lệnh được phép.','P1'],
],[1900,6492,1400])
H2('4.13. Vẽ hình và đối tượng đồ họa (P1)')
P('Writer cho phép vẽ hình trực tiếp trên trang như trong Word (Chèn > Hình khối). Bộ máy vẽ hình là thành phần dùng chung, nên Sheet và Slide có cùng thư viện hình và cùng tab Định dạng hình. Hình được lưu dạng DrawingML để mở, sửa đúng trong Microsoft Office.')
T(['Nhóm','Chức năng','Ưu tiên'],[
 ['Thư viện hình','Hình dùng gần đây; Đường kẻ (thẳng, mũi tên, hai đầu mũi tên, đường cong, đường nối gấp khúc/cong, tự do, vẽ nguệch ngoạc); Hình chữ nhật (thường, bo góc, cắt góc); Hình cơ bản (tròn, elip, tam giác, hình thoi, ngũ giác, lục giác, hình trụ, khối lập phương, trái tim, mặt trăng, ngoặc…); Mũi tên khối; Hình phương trình (+, −, ×, ÷, =); Lưu đồ (Flowchart); Sao và băng rôn; Chú thích (Callout).','P1'],
 ['Vẽ và chỉnh dáng','Kéo để vẽ; giữ Shift vẽ đúng tỷ lệ (vuông, tròn, đường 45°); Ctrl vẽ từ tâm; điểm điều chỉnh màu vàng để đổi dáng hình (bo góc, đầu mũi tên…); xoay tự do và theo bước 15°; lật ngang/dọc; đổi hình sang hình khác giữ nguyên định dạng.','P1'],
 ['Sửa điểm (Edit Points)','Thêm, xóa, kéo điểm; điểm góc, điểm trơn, điểm thẳng; mở/đóng đường; chuyển hình bất kỳ thành hình tự do.','P2'],
 ['Đường nối','Đường nối thẳng, gấp khúc, cong gắn vào điểm nối của hình; tự bám theo khi di chuyển hình – dùng để vẽ sơ đồ, lưu đồ.','P1'],
 ['Khung vẽ (Drawing Canvas)','Gom nhiều hình trong một khung, di chuyển và bao quanh văn bản như một đối tượng; tùy chọn tự tạo khung vẽ khi chèn hình.','P2'],
 ['Văn bản trong hình','Thêm/sửa chữ trong hình và hộp văn bản; căn ngang/dọc, hướng chữ, lề trong; tự co hình theo chữ hoặc chữ tràn; liên kết hộp văn bản để chữ chảy tiếp – P2.','P1'],
 ['Kiểu và tô màu','Bộ sưu tập kiểu hình nhanh; tô màu đơn, chuyển sắc, ảnh, họa tiết, độ trong suốt; đường viền (màu, độ dày, nét đứt, kiểu đầu mũi tên); công cụ chọn màu; đặt làm kiểu hình mặc định.','P1'],
 ['Hiệu ứng hình','Bóng đổ, phản chiếu, phát sáng, viền mềm – P1; vát cạnh, xoay 3-D – P2.','P1/P2'],
 ['Chữ nghệ thuật','Kiểu chữ nghệ thuật (WordArt) cho chữ trong hình: tô chữ, viền chữ, hiệu ứng, uốn cong chữ (Transform) – P2.','P1/P2'],
 ['Sắp xếp và bố trí','Vị trí trên trang; kiểu bao quanh văn bản (cùng dòng, hình vuông, sát, xuyên qua, trên–dưới, sau chữ, trước chữ); neo vào đoạn, khóa neo; đưa lên trước/ra sau; ngăn Chọn (ẩn/hiện, đổi tên, sắp thứ tự); căn và phân bố đều; nhóm/bỏ nhóm; lưới và đường căn thông minh.','P1'],
 ['Kích thước','Nhập chiều cao, chiều rộng chính xác (cm), khóa tỷ lệ; kích thước tương đối theo trang hoặc lề.','P1'],
 ['Gộp hình','Hợp nhất, kết hợp, phân mảnh, giao, trừ hình (Merge Shapes).','P2'],
 ['Vẽ tay (tab Vẽ)','Bút, bút chì, bút tô sáng, tẩy bằng chuột/bút cảm ứng; chuyển nét vẽ tay thành hình chuẩn – P3.','P2/P3'],
],[1900,6492,1400])
H2('4.14. Các chức năng thông dụng khác của trình soạn thảo')
P('Đối chiếu với các tab lệnh của Microsoft Word, bổ sung các chức năng người dùng văn phòng thường dùng chưa nêu ở các mục trên:')
T(['Nhóm','Chức năng','Ưu tiên'],[
 ['Trang đầu','Ngăn Bộ nhớ tạm lưu nhiều mục (tới 24 mục) để dán lần lượt; Dán đặc biệt (văn bản không định dạng, HTML, ảnh); sắp xếp đoạn văn/danh sách theo A–Z, số, ngày; chọn văn bản có định dạng tương tự; chữ hoa nhỏ (Small Caps), chữ ẩn, giãn cách ký tự; đổi chữ hoa/thường đủ chiều (xem Mục 4.17).','P1'],
 ['Ngắt và đánh số trang','Các loại ngắt: trang, cột, ngắt dòng bao quanh đối tượng, section (trang mới, liên tục, trang chẵn, trang lẻ); định dạng số trang theo section (i, ii, iii / 1, 2, 3 / a, b, c), “Trang x/y”, số trang gồm số chương.','P1'],
 ['Trường (Field)','Chèn trường: số trang, tổng số trang, ngày tạo/ngày lưu/ngày in, tên tệp và đường dẫn, tác giả, thuộc tính tài liệu, số từ; cập nhật trường (F9); khóa trường; xem mã trường.','P1'],
 ['Phần nhanh và văn bản tự động','Lưu đoạn văn, bảng, logo, khối chữ ký thành Phần nhanh (Quick Parts/AutoText) để chèn lại; chèn văn bản từ tệp khác (gộp tài liệu).','P2'],
 ['Ảnh chụp màn hình','Chèn ảnh chụp một cửa sổ đang mở hoặc vùng màn hình.','P2'],
 ['Biểu mẫu','Điều khiển nội dung: ô đánh dấu, danh sách thả xuống, chọn ngày, ô văn bản có chữ gợi ý; khóa biểu mẫu chỉ cho điền.','P2'],
 ['Đánh số dòng','Đánh số dòng liên tục, theo trang hoặc theo section; bỏ đánh số cho đoạn chọn (văn bản pháp lý, hợp đồng).','P2'],
 ['Nhúng font','Nhúng font vào tệp DOCX khi lưu (chỉ ký tự đã dùng) để mở trên máy khác không thiếu font, tôn trọng quyền nhúng của font.','P2'],
 ['Ngôn ngữ và trợ năng','Đặt ngôn ngữ kiểm tra chính tả cho đoạn chọn; kiểm tra trợ năng (thiếu văn bản thay thế cho ảnh, bảng thiếu hàng tiêu đề); văn bản thay thế (Alt Text) cho ảnh, hình.','P2'],
 ['Kiểm tra trước chia sẻ','Kiểm tra tài liệu: tìm và xóa nhận xét, thay đổi chưa xử lý, thuộc tính cá nhân, văn bản ẩn; kiểm tra tương thích với định dạng cũ.','P2'],
 ['Phục hồi','Khôi phục tài liệu chưa lưu; khoảng thời gian tự phục hồi cấu hình được; lịch sử phiên bản cục bộ xem và khôi phục.','P1'],
 ['Gộp tài liệu rà soát','Gộp (Combine) nhận xét và thay đổi từ nhiều bản rà soát của nhiều người vào một tài liệu.','P2'],
 ['Đọc to, từ điển, dịch','Đọc to văn bản (giọng tiếng Việt của hệ điều hành); từ đồng nghĩa; dịch văn bản (cần Internet, tùy chọn).','P3'],
 ['Chữ ký','Dòng chữ ký; chèn ảnh chữ ký; ký số tài liệu bằng chứng thư số – cần đánh giá riêng.','P3'],
],[1900,6492,1400])
H2('4.15. Ký hiệu và ký tự đặc biệt (P1)')
P('Lệnh Chèn > Ký hiệu hoạt động như Word: nút thả xuống hiện 20 ký hiệu dùng gần đây để chèn nhanh, và mục “Ký hiệu khác…” mở hộp thoại Ký hiệu gồm hai thẻ. Thành phần này dùng chung cho Writer, Sheet (chèn vào ô, thanh công thức) và Slide.')
T(['Thành phần','Chức năng','Ưu tiên'],[
 ['Thẻ Ký hiệu','Lưới ký hiệu theo phông; chọn phông (mọi phông cài trên máy, kể cả phông ký hiệu); chọn nhóm con Unicode (Latin, Hy Lạp, Kirin, Mũi tên, Toán học, Hình học, Ký hiệu tiền tệ, Dấu câu tổng quát, Hình hộp, Dingbats…); danh sách ký hiệu dùng gần đây; ô tìm theo tên ký hiệu (ví dụ “mũi tên”, “độ”, “đánh dấu”) – P2.','P1'],
 ['Mã ký tự','Hiển thị tên và mã của ký hiệu đang chọn; nhập mã để nhảy đến ký hiệu; chọn hệ mã Unicode (hex) hoặc ASCII (thập phân); trong văn bản gõ mã hex rồi nhấn Alt+X để đổi thành ký tự và ngược lại.','P1'],
 ['Thẻ Ký tự đặc biệt','Gạch ngang dài (—), gạch ngang ngắn (–), gạch nối không ngắt, gạch nối tùy chọn, khoảng trắng dài, khoảng trắng ngắn, khoảng trắng 1/4, khoảng trắng không ngắt, bản quyền ©, đã đăng ký ®, nhãn hiệu ™, mục §, đoạn ¶, dấu ba chấm …, ngoặc kép/ngoặc đơn mở–đóng, ngắt tùy chọn độ rộng 0, không ngắt độ rộng 0; mỗi dòng hiển thị phím tắt tương ứng.','P1'],
 ['Gán phím tắt và tự sửa','Từ hộp thoại: gán phím tắt riêng cho ký hiệu; tạo mục Tự sửa (AutoCorrect) để gõ chuỗi thay bằng ký hiệu.','P1'],
 ['Tự sửa mặc định','(c) → ©, (r) → ®, (tm) → ™, ... → …, -- → –, --> → →, <-- → ←, ==> → ⇒, <== → ⇐, <=> → ⇔, 1/2 → ½, 1/4 → ¼, 3/4 → ¾, ngoặc kép thẳng → ngoặc kép cong (tùy chọn); người dùng thêm/bớt được.','P1'],
 ['Phím tắt sẵn có','Ctrl+Alt+C ©, Ctrl+Alt+R ®, Ctrl+Alt+T ™, Ctrl+Alt+. …, Ctrl+Alt+dấu trừ (bàn phím số) —, Ctrl+dấu trừ (bàn phím số) –, Ctrl+Shift+Space khoảng trắng không ngắt, Ctrl+Shift+dấu gạch nối gạch nối không ngắt, Shift+Enter ngắt dòng, Ctrl+Enter ngắt trang.','P1'],
 ['Bộ ký hiệu thông dụng','Toán: ± × ÷ ≤ ≥ ≠ ≈ ∞ √ ∑ ∏ ∫ π ° ‰ µ Ω Δ; tiền tệ: ₫ $ € £ ¥; đánh dấu: ☐ ☑ ☒ ✓ ✔ ✗ ✘; mũi tên: ← → ↑ ↓ ↔ ⇒ ⇔; đầu dòng: • ◦ ▪ ■ □ ► ◆ ★ ☆; chỉ số: ² ³ ¹ ₁ ₂; phân số ½ ⅓ ¼ ¾; số La Mã dạng ký tự Unicode (U+2160–U+217F); khác: № © ® ™ § ¶ † ‡. Trình bày thành bảng chọn nhanh “Ký hiệu thường dùng” bên cạnh danh sách gần đây.','P1'],
 ['Ký tự đặc biệt trong Tìm/Thay thế','Menu “Đặc biệt” chèn mã tìm: dấu đoạn (^p), tab (^t), ngắt dòng (^l), ngắt trang (^m), ngắt section (^b), khoảng trắng không ngắt (^s), gạch ngang dài/ngắn (^+ / ^=), bất kỳ ký tự (^?), bất kỳ chữ số (^#), bất kỳ chữ cái (^$), dấu chú thích, trường, ảnh.','P1'],
 ['Hiển thị ký tự ẩn','Nút ¶ hiện/ẩn dấu đoạn, tab (→), khoảng trắng (·), khoảng trắng không ngắt (°), gạch nối tùy chọn, ngắt trang/section, văn bản ẩn; tùy chọn chọn loại ký tự luôn hiển thị.','P1'],
 ['Phông dự phòng và tương thích','Khi phông hiện hành không có ký hiệu, tự dùng phông dự phòng mã nguồn mở (ví dụ họ Noto Symbols) để hiển thị và xuất PDF; lưu DOCX giữ đúng ký hiệu theo Unicode và ký hiệu theo phông (w:sym) để mở đúng trong Microsoft Word.','P1'],
 ['Phương trình và ký hiệu toán','Ký hiệu toán học dùng trong trình soạn phương trình (phân số, căn, tích phân, ma trận) – xem phương trình ở Mục 4.5.','P2'],
],[1900,6492,1400])

# ---------------- 5 SHEET ----------------
H2('4.16. Viền trang, khung mẫu và trang bìa nâng cao (P1)')
P('Mở rộng Mục 4.5 theo hộp thoại Viền và tô nền của Word: người dùng có nhiều kiểu đường viền, khung mẫu và họa tiết để làm trang bìa, khung văn bản hành chính, giấy khen, thiệp.')
T(['Nhóm','Chức năng','Ưu tiên'],[
 ['Kiểu thiết lập','Không viền; Hộp; Bóng; 3-D (nổi/chìm); Tùy chỉnh – bật/tắt riêng cạnh trên, dưới, trái, phải bằng sơ đồ xem trước bấm được.','P1'],
 ['Kiểu nét (khoảng 24 kiểu)','Đơn; chấm; gạch; gạch–chấm; gạch–chấm–chấm; đôi; ba; đậm ngoài mảnh trong và mảnh ngoài đậm trong (khoảng hở nhỏ, vừa, lớn); mảnh–đậm–mảnh; gợn sóng; gợn sóng đôi; gạch xiên; nổi 3-D; chìm 3-D; lồi; lõm.','P1'],
 ['Màu và độ dày','Màu theo bảng màu chủ đề và màu tùy chọn; độ dày 1/4 – 6 pt cho nét, 1 – 31 pt cho viền họa tiết.','P1'],
 ['Viền họa tiết (Art)','Thư viện viền họa tiết tự thiết kế: hoa văn trống đồng, hoa sen, mây, sóng nước, lá, dây leo, sao, ngôi sao năm cánh, hình học, chấm bi; họa tiết ở bốn góc (góc hoa văn, góc vuông kép, góc lượn); mỗi họa tiết đơn sắc đổi được màu hoặc nhiều màu.','P1 (bộ cơ bản 20 mẫu), P2 (mở rộng)'],
 ['Khung mẫu (gallery)','Bộ khung dựng sẵn chọn nhanh: khung hành chính viền đôi, khung luận văn đậm ngoài mảnh trong, khung giấy khen hoa văn góc, khung báo cáo mảnh ngoài đậm trong, khung hiện đại một cạnh trái đậm; xem trước thu nhỏ; lưu khung tự tạo thành mẫu.','P1'],
 ['Phạm vi và vị trí','Toàn tài liệu; section hiện hành; chỉ trang đầu section; mọi trang trừ trang đầu; đo từ mép giấy hoặc từ chữ, lề từng cạnh (pt); bao đầu/chân trang; luôn hiển thị phía trước.','P1'],
 ['Viền đoạn văn và ô','Cùng bộ kiểu nét áp dụng cho đoạn văn, vùng chữ, ô bảng; đường kẻ ngang nhanh (gõ --- , === , ___ rồi Enter).','P1'],
 ['Trang bìa mẫu','Bộ trang bìa tự thiết kế kết hợp khung, họa tiết góc, khối màu và ô nhập (tên cơ quan, tiêu đề, tác giả, ngày); thay mẫu không mất nội dung đã nhập.','P1'],
],[1900,6492,1400])
H2('4.17. Đổi kiểu chữ hoa/thường (P1)')
BL([
 'Đủ 5 chiều chuyển đổi như Word: Viết hoa đầu câu; chữ thường; CHỮ HOA; Viết Hoa Mỗi Từ; đảo hoa/thường.',
 'Shift+F3 xoay vòng: chữ thường → CHỮ HOA → Viết Hoa Mỗi Từ → chữ thường; giữ nguyên vùng chọn sau khi đổi để đổi tiếp.',
 'Xử lý đúng tiếng Việt có dấu (ví dụ “đường” ↔ “ĐƯỜNG”), không làm mất định dạng, nhận xét và theo dõi thay đổi trong vùng chọn.',
 'Định dạng hiển thị không đổi dữ liệu: Small Caps, All Caps trong hộp thoại Phông chữ; dùng chung cho ô Sheet và hộp văn bản Slide.',
])
H2('4.18. Bố cục trang đầy đủ (tab Bố cục) (P1)')
T(['Nhóm','Chức năng','Ưu tiên'],[
 ['Lề','Mẫu lề: Thông thường, Hẹp, Vừa, Rộng, Đối xứng (gương), Văn bản hành chính (trên 2 cm, dưới 2 cm, trái 3 cm, phải 1,5 cm); lề tùy chỉnh; lề đóng gáy và vị trí gáy (trái/trên); dùng làm mặc định.','P1'],
 ['Hướng và khổ giấy','Dọc/ngang theo section; A4, A3, A5, B5, Letter, Legal và khổ tùy chỉnh; nguồn giấy cho trang đầu/trang khác.','P1'],
 ['Nhiều trang','Bình thường; lề đối xứng; 2 trang trên một tờ; gấp sách (book fold) với số trang mỗi tập.','P1/P2'],
 ['Cột','Một, hai, ba cột, cột trái/phải hẹp; số cột tùy chọn, độ rộng và khoảng cách từng cột, đường phân cách giữa cột; áp dụng từ vị trí con trỏ trở đi.','P1'],
 ['Ngắt','Trang, cột, dòng bao quanh; section trang mới, liên tục, trang chẵn, trang lẻ.','P1'],
 ['Bố cục section','Section bắt đầu (liên tục/trang mới/chẵn/lẻ); căn dọc trang (trên, giữa, đều, dưới); đánh số dòng; viền trang theo section.','P1'],
 ['Đầu/chân trang','Bộ mẫu đầu trang, chân trang (trống, ba cột, có đường kẻ, có tên tài liệu và số trang); khác trang đầu; khác trang chẵn/lẻ; liên kết với section trước; khoảng cách đầu trang/chân trang từ mép giấy; tab căn trái–giữa–phải trong đầu/chân trang.','P1'],
 ['Số trang','Vị trí: đầu trang, cuối trang, lề trang, vị trí con trỏ; căn trái/giữa/phải; mẫu: số đơn, “Trang X”, “Trang X/Y”, số có đường kẻ; định dạng 1,2,3 / i,ii,iii / I,II,III / a,b,c; kèm số chương; bắt đầu từ số bất kỳ hoặc nối tiếp section trước; bỏ số trang trang bìa.','P1'],
 ['Đoạn văn','Thụt lề trái/phải và giãn trước/sau ngay trên tab Bố cục.','P1'],
 ['Sắp xếp đối tượng','Vị trí trên trang (9 vị trí mẫu), kiểu bao quanh văn bản, đưa lên trước/ra sau, căn chỉnh, nhóm, xoay.','P1'],
 ['Gạch nối','Tự động/thủ công ngắt từ cuối dòng – chủ yếu cho tiếng Anh.','P3'],
 ['Hộp thoại Thiết lập trang','Ba thẻ Lề, Giấy, Bố cục giống Word, có ô Áp dụng cho: toàn tài liệu / section này / từ điểm này trở đi; xem trước trang.','P1'],
],[1900,6492,1400])
H2('4.19. Tab Xem lại mở rộng – duyệt và xử lý thay đổi (P1)')
T(['Nhóm','Chức năng','Ưu tiên'],[
 ['Hiệu đính','Chính tả và ngữ pháp; từ đồng nghĩa; đếm từ; kiểm tra trợ năng.','P1/P2'],
 ['Nhận xét','Mới; xóa (một/tất cả/tất cả đang hiển thị); trước; sau; hiện nhận xét (theo bóng chú/danh sách); trả lời; đánh dấu đã giải quyết.','P1'],
 ['Theo dõi','Bật/tắt theo dõi (cho mọi người/chỉ của tôi); khóa theo dõi bằng mật khẩu; hiển thị: Đánh dấu đơn giản, Tất cả, Không đánh dấu, Bản gốc; Hiện đánh dấu: chèn và xóa, định dạng, nhận xét, theo từng người rà soát; bóng chú hoặc trong dòng.','P1'],
 ['Ngăn Xem lại','Ngăn dọc/ngang liệt kê toàn bộ thay đổi và nhận xét theo thứ tự, có tổng số theo loại (chèn, xóa, định dạng, nhận xét), người sửa, thời gian; bấm để nhảy tới vị trí.','P1'],
 ['Duyệt từng thay đổi','Nút Trước/Sau đi lần lượt qua thay đổi đang chờ, tô sáng vị trí hiện hành, thanh thông tin “Thay đổi 3/12 – Chèn – tên người – thời gian”.','P1'],
 ['Chấp nhận','Chấp nhận thay đổi này; chấp nhận và chuyển tới thay đổi tiếp; chấp nhận tất cả thay đổi đang hiển thị (lọc theo người/loại); chấp nhận tất cả; chấp nhận tất cả và dừng theo dõi.','P1'],
 ['Từ chối','Tương tự chấp nhận: từ chối thay đổi này; từ chối và chuyển tiếp; tất cả đang hiển thị; tất cả; tất cả và dừng theo dõi.','P1'],
 ['Menu chuột phải','Trên thay đổi: Chấp nhận/Từ chối; trên nhận xét: Trả lời, Giải quyết, Xóa.','P1'],
 ['So sánh và gộp','So sánh hai phiên bản thành tài liệu có đánh dấu; gộp bản rà soát của nhiều người.','P2'],
 ['Bảo vệ','Chặn tác giả khác; giới hạn chỉnh sửa (chỉ đọc, chỉ nhận xét, chỉ theo dõi thay đổi, chỉ điền biểu mẫu); vùng ngoại lệ.','P1/P2'],
 ['Tham khảo Google Docs','Chế độ Gợi ý (Suggesting) tương đương theo dõi thay đổi; lịch sử phiên bản có tên; gán nhận xét cho người khác (@tên) – P2/P3 khi có cộng tác.','P2/P3'],
],[1900,6492,1400])
H2('4.20. Tab Xem – hiển thị hỗ trợ soạn thảo (bổ sung 4.11) (P1)')
BL([
 'Ranh giới văn bản (Text Boundaries): hiện khung mờ vùng chữ trong lề, vùng đầu/chân trang; hiện viền mép trang (Page Border hint) để căn chỉnh nội dung.',
 'Đường lưới dòng (Gridlines): kẻ các dòng ngang mờ như giấy kẻ ô ly, khoảng cách theo giãn dòng hoặc cấu hình (Lưới vẽ: ngang, dọc, khoảng cách, bám lưới).',
 'Vạch cắt góc lề (crop marks); hiện vùng trắng giữa các trang hoặc gộp liền (bấm đúp giữa hai trang).',
 'Ký tự định dạng: ¶, dấu cách, tab, ngắt trang, ngắt section, văn bản ẩn; chọn từng loại trong Tùy chọn.',
 'Thu phóng nhanh: Một trang, Nhiều trang, Độ rộng trang; chia cửa sổ; cửa sổ mới; xem song song.',
])
H2('4.21. Thao tác bảng trực quan bằng chuột (P1)')
BL([
 'Nút chọn bảng: rê chuột vào bảng hiện ô vuông có dấu bốn mũi tên ở góc trên bên trái; bấm để chọn toàn bảng, kéo để di chuyển bảng; ô vuông nhỏ ở góc dưới phải để co giãn cả bảng.',
 'Dấu cộng chèn nhanh: rê chuột lên đầu đường kẻ giữa hai cột (phía trên bảng) hoặc đầu đường kẻ giữa hai hàng (bên trái bảng) hiện vòng tròn dấu +; bấm để chèn cột/hàng tại vị trí đó.',
 'Chọn cả cột/hàng: rê lên mép trên của cột hiện mũi tên đen chỉ xuống, bấm chọn cả cột (kéo để chọn nhiều cột); rê ra mép trái hàng hiện mũi tên chéo, bấm chọn cả hàng.',
 'Kéo đường kẻ để đổi độ rộng cột, chiều cao hàng; bấm đúp đường kẻ cột để tự vừa nội dung.',
 'Menu chuột phải trong bảng: Chèn cột bên trái/bên phải, hàng bên trên/bên dưới, chèn ô; Xóa ô/hàng/cột/bảng; Chọn ô/hàng/cột/bảng; Gộp ô, Tách ô; Phân phối đều; Viền; Thuộc tính bảng.',
 'Phím: Tab ở ô cuối tự thêm hàng; Alt+Shift+↑/↓ di chuyển hàng; Ctrl+Shift+Enter tách bảng.',
])
H2('4.22. Ngắt trang, ngắt section và phân trang (P1)')
T(['Loại','Hành vi như Word','Ưu tiên'],[
 ['Ngắt trang (Ctrl+Enter)','Nội dung sau điểm ngắt sang đầu trang kế; hiện dấu “Ngắt trang” khi bật ¶ và trong chế độ Bản nháp; chọn dấu rồi Delete để xóa.','P1'],
 ['Ngắt cột (Ctrl+Shift+Enter)','Trong vùng nhiều cột, nội dung sau điểm ngắt sang đầu cột kế.','P1'],
 ['Ngắt dòng bao quanh','Kết thúc dòng hiện tại, chữ tiếp theo xuống dưới ảnh/hình đang bao quanh.','P1'],
 ['Section – Trang kế tiếp','Bắt đầu section mới ở trang mới: đổi hướng giấy, lề, đầu/chân trang, đánh số trang riêng.','P1'],
 ['Section – Liên tục','Section mới ngay trên cùng trang, dùng để đổi số cột giữa trang.','P1'],
 ['Section – Trang chẵn / Trang lẻ','Section mới bắt đầu ở trang chẵn/lẻ kế tiếp, tự chèn trang trống nếu cần (in sách, chương mới luôn ở trang lẻ).','P1'],
 ['Tùy chọn phân trang của đoạn','Kiểm soát dòng mồ côi/góa; Giữ với đoạn sau (mặc định cho Heading); Giữ các dòng cùng nhau; Ngắt trang trước đoạn; Không cho hàng bảng ngắt qua trang; Lặp hàng tiêu đề.','P1'],
 ['Phân trang tự động','Tự chia trang theo khổ giấy và lề; mỗi trang có đầu trang, chân trang, số trang, viền trang và số dòng riêng; cập nhật khi gõ.','P1'],
 ['Hiển thị','Ngắt hiện dạng đường kẻ có nhãn (Ngắt trang, Ngắt section (Trang kế tiếp)…) khi bật ¶; Ẩn khoảng trắng giữa các trang; tìm/thay ^m (ngắt trang), ^b (ngắt section).','P1'],
],[2400,5992,1400])
H2('4.23. Tab Thiết kế (P1)')
T(['Nhóm','Chức năng','Ưu tiên'],[
 ['Chủ đề (Themes)','Bộ chủ đề tự thiết kế gồm bộ màu, cặp phông tiêu đề/nội dung và hiệu ứng; đổi chủ đề cập nhật toàn bộ Heading, bảng, hình; đặt lại về chủ đề mẫu.','P1'],
 ['Bộ kiểu (Style Set)','Thư viện định dạng tài liệu xem trước thu nhỏ (Cơ bản, Hành chính, Trang trọng, Hiện đại, Tối giản…) áp dụng đồng loạt cho Title, Heading, Normal; di chuột xem trước trực tiếp.','P1'],
 ['Màu','Bảng màu chủ đề (6 màu nhấn, màu chữ/nền tối–sáng, siêu liên kết); tạo bộ màu tùy chỉnh.','P1'],
 ['Phông','Cặp phông Tiêu đề/Nội dung (Times New Roman, Arial, Cambria/Calibri…); tạo cặp phông tùy chỉnh.','P1'],
 ['Giãn đoạn (Paragraph Spacing)','Mẫu nhanh: Không giãn đoạn, Gọn, Chặt, Mở, Thoáng, Giãn dòng đôi; tùy chỉnh khoảng trước/sau và giãn dòng của kiểu Normal.','P1'],
 ['Đặt làm mặc định','Lưu chủ đề, bộ kiểu, màu, phông, giãn đoạn hiện tại làm mặc định cho tài liệu mới.','P1'],
 ['Hình mờ (Watermark)','Mẫu: BẢN NHÁP, MẬT, KHẨN, MẪU, KHÔNG SAO CHÉP; chữ tùy chỉnh (phông, cỡ, màu, bán trong suốt, chéo/ngang); hình mờ ảnh có tỷ lệ và làm mờ; xóa hình mờ; theo section.','P1'],
 ['Màu trang','Bảng màu chủ đề, màu tùy chỉnh, không màu; hiệu ứng tô (chuyển sắc, họa tiết) – P2; tùy chọn in màu nền.','P1'],
 ['Viền trang','Mở hộp thoại Viền trang và Khung mẫu (Mục 4.16).','P1'],
],[1900,6492,1400])
H2('4.24. Xem trước khi in toàn màn hình (P1)')
BL(['Mở bằng Ctrl+F2, nút Xem trước trên tab Xem, thanh trạng thái hoặc trang In: tài liệu hiển thị đúng như khi in (ẩn ¶, vạch góc lề, ranh giới, nhãn ngắt), không sửa được chữ.',
 'Ribbon riêng gồm 3 tab: Xem trước khi in (In, Thiết lập trang, trang trước/sau, thu phóng Một trang/Độ rộng trang, hiện đánh dấu khi in, Đóng – Esc); Xem lại (Nhận xét mới, Xóa, Giải quyết, Trước/Tiếp, Hiện nhận xét, Theo dõi thay đổi, Hiển thị đánh dấu, Ngăn Xem lại, Chấp nhận/Từ chối, Thay đổi trước/sau, So sánh); Xem (chế độ xem, Thước, Ngăn Dẫn hướng, Ngăn Nhận xét, thu phóng).'])
H2('4.25. Tab Chèn bổ sung (P1)')
T(['Nhóm','Chức năng','Ưu tiên'],[
 ['Trang','Trang bìa (thư viện mẫu: Hành chính, Luận văn, Báo cáo hiện đại, Giấy khen, Đơn giản – kèm khung viền); Trang trắng; Ngắt trang (menu đủ loại ngắt trang/cột/section).','P1'],
 ['Bảng','Lưới chọn nhanh, Chèn bảng…, Bảng nhanh (Dự toán, Lịch tháng), Vẽ bảng (P2), Chuyển văn bản thành bảng (P2).','P1'],
 ['Minh họa','Ảnh (từ máy, thư viện ngoại tuyến – P2); Hình dạng (thư viện hình); Biểu tượng (bộ biểu tượng giấy phép mở, đổi màu theo chủ đề); Sơ đồ (Quy trình, Chu trình, Phân cấp, Danh sách); Biểu đồ; Chụp màn hình (bản cài đặt); Mô hình 3D (P3).','P1'],
 ['Biểu đồ','Loại: Cột, Cột chồng, Thanh ngang, Đường, Vùng, Tròn, Vành khuyên, Phân tán; bảng dữ liệu sửa trực tiếp (thêm/bớt hàng, chuỗi); tiêu đề, chú giải, nhãn dữ liệu, đường lưới; màu mặc định phân biệt được với người mù màu, màu theo chủ đề hoặc một màu; bấm đúp để sửa lại; dữ liệu lưu cùng biểu đồ; lấy dữ liệu từ Sheet (P2).','P1'],
],[1900,6492,1400])
H2('4.26. Sắp xếp đối tượng (P1)')
T(['Lệnh','Mô tả','Ưu tiên'],[
 ['Vị trí','Đặt nhanh theo lưới 3×3 trong vùng lề của trang (trên/giữa/dưới × trái/giữa/phải); Cùng dòng với văn bản; Tùy chọn bố trí khác.','P1'],
 ['Ngắt chữ','Cùng dòng, Hình vuông, Khít, Xuyên qua, Trên và dưới, Sau văn bản, Trước văn bản; chọn phía chữ bao.','P1'],
 ['Lớp','Đưa lên/xuống một lớp, lên trên cùng/xuống dưới cùng, trước/sau văn bản.','P1'],
 ['Ngăn Lựa chọn','Danh sách mọi đối tượng: chọn nhanh, Ctrl+chọn nhiều, đổi tên, ẩn/hiện từng đối tượng hoặc tất cả, đổi lớp.','P1'],
 ['Căn chỉnh','Trái, giữa, phải, trên, giữa dọc, dưới; dàn đều ngang/dọc; căn theo trang, theo lề hoặc theo các đối tượng đã chọn.','P1'],
 ['Nhóm / Xoay','Nhóm, bỏ nhóm; xoay 90° trái/phải, lật ngang/dọc, xoay góc tùy ý (tay cầm xoay, giữ Shift bước 15°).','P1'],
 ['Kích thước','Kéo tay cầm đổi cỡ (Shift giữ tỉ lệ); hộp thoại Bố trí (vị trí mm, ngắt chữ, rộng/cao, khóa tỉ lệ, góc xoay); phím mũi tên dịch chuyển, Delete xóa.','P1'],
],[1900,6492,1400])
H2('4.27. Hộp thoại Phông chữ (Ctrl+D) (P1)')
BL(['Thẻ Phông: phông, kiểu chữ (Thường/Nghiêng/Đậm/Đậm nghiêng), cỡ nhập số lẻ (13,5 pt); màu chữ; kiểu gạch chân (đơn, chỉ dưới từ, đôi, đậm, chấm, nét đứt, gợn sóng) và màu gạch chân; hiệu ứng: gạch ngang, gạch ngang đôi, chỉ số trên/dưới, chữ hoa nhỏ, tất cả chữ hoa (không đổi dữ liệu gốc), chữ ẩn (chỉ thấy khi bật ¶, không in).',
 'Thẻ Nâng cao: tỉ lệ ngang %, giãn rộng/thu hẹp theo pt, nâng/hạ theo pt, kerning từ cỡ chữ; OpenType: chữ ghép, độ rộng và kiểu chữ số, bộ kiểu dáng.',
 'Xem trước trực tiếp; Đặt làm mặc định (chỉ tài liệu này / mọi tài liệu mới); Hiệu ứng văn bản (đổ bóng, viền chữ, phát sáng, phản chiếu).'])
H2('4.28. Hộp thoại Đoạn văn và Tab (P1)')
BL(['Chung: căn lề; cấp dàn ý (Văn bản thường, Cấp 1–9) để hiện trên Ngăn Dẫn hướng và vào mục lục mà không cần kiểu Heading; thu gọn khi mở.',
 'Thụt lề: trái/phải, đặc biệt Dòng đầu/Treo và ô Bằng; Thụt lề đối xứng (Trong/Ngoài) khi in hai mặt.',
 'Giãn cách: trước/sau (pt); giãn dòng Một dòng, 1,5, Hai dòng, Ít nhất, Chính xác, Bội số; không thêm khoảng cách giữa các đoạn cùng kiểu; khung xem trước.',
 'Ngắt dòng và trang: kiểm soát dòng mồ côi/góa, giữ với đoạn sau, giữ các dòng cùng nhau, ngắt trang trước đoạn; ngoại lệ: không đánh số dòng, không gạch nối.',
 'Nút Tab…: điểm dừng (vị trí cm, căn trái/giữa/phải, dẫn chấm/gạch/gạch liền) cho mẫu đơn; nút Đặt làm mặc định (tài liệu này / mọi tài liệu mới).',
 'Thiết lập trang bổ sung: nhập lề theo mm hoặc cm, vị trí gáy trái/trên, Lề đối xứng, 2 trang/tờ, Gấp sách, xem trước hai trang, Áp dụng cho toàn bộ/section/từ đây trở đi, Đặt làm mặc định.'])
H2('4.29. Đánh số và danh sách nhiều cấp (P1)')
BL(['Nút Đánh số có menu: định dạng dùng gần đây; thư viện (1. 1) I. A. a) a. i. 01. Điều 1. Câu 1:); Không; tăng/giảm cấp (Tab, Shift+Tab); Định dạng số mới (kiểu số, chữ trước/sau số, số in đậm/màu, căn số); Đặt giá trị (bắt đầu danh sách mới từ số bất kỳ hoặc tiếp tục danh sách phía trên).',
 'Đánh số cột STT trong bảng: chọn các ô của cột rồi bấm Đánh số, số tự tăng khi chèn/xóa hàng.',
 'Danh sách nhiều cấp 1. – 1.1. – 1.1.1. cho danh sách lồng nhau.'])
H2('4.30. Đánh số đề mục và mục lục tự động – cách làm đơn giản (P1)')
BL(['Đề mục: chỉ 3 cấp; đặt cấp bằng nút kiểu, Ctrl+Alt+1/2/3 hoặc Tab/Shift+Tab ở đầu dòng đề mục để hạ/nâng cấp; Ctrl+Shift+N trở về văn bản thường.',
 'Đánh số đề mục: một nút bật/tắt với 3 mẫu (1. – 1.1. – 1.1.1.; I. – 1. – a); Chương 1 – 1.1 – 1.1.1). Khi bật lần đầu, số gõ tay ở đầu đề mục được gỡ để không trùng.',
 'Mục lục: chèn bằng một lần bấm; tự cập nhật đề mục và số trang mỗi khi tài liệu thay đổi, không cần lệnh Cập nhật; Ctrl+bấm một dòng để tới đề mục.',
 'Tùy chỉnh mục lục: mẫu nhanh (Hành chính, Luận văn, Hiện đại, Gạch liền, Không số trang); tiêu đề và căn tiêu đề; số cấp hiển thị; hiện số đề mục, số trang, số trang sát lề phải, kiểu dẫn; từng cấp có phông chữ, cỡ, màu, đậm, nghiêng, HOA, thụt lề, khoảng cách trên riêng.',
 'Định dạng của mục lục lưu ngay trong mục lục, không dùng chung kiểu với đề mục nội dung, nên khi tự cập nhật không bị đổi hay nhảy kiểu như các kiểu TOC 1–9 của Word.'])
H2('4.31. Mở tệp tạo bằng Microsoft Word – chế độ tương thích (P1)')
BL(['Tệp DOCX tạo bằng Word (kiểu, đánh số, mục lục dạng trường TOC, khung, section) được hiển thị đầy đủ, đúng định dạng gốc; thanh tiêu đề báo Chế độ tương thích.',
 'Khi người dùng sửa phần mà P.Office làm khác Word (mục lục, đánh số đề mục, danh sách nhiều cấp, kiểu đề mục), hệ thống hỏi có chuyển phần đó sang cách làm của P.Office hay không; chỉ phần được chuyển mới đổi, phần còn lại giữ nguyên.',
 'Lưu lại DOCX vẫn mở đúng trong Word: mục lục P.Office ghi kèm trường TOC, số đề mục ghi bằng danh sách nhiều cấp chuẩn.'])
H2('4.32. Đọc/ghi DOCX (đã làm – dự thảo 3.5)')
P('Writer dùng bộ đọc/ghi DOCX riêng (JSZip + XML), không phụ thuộc thư viện soạn thảo bên ngoài. Khi mở tệp: đoạn và kiểu đoạn (Normal, Title, Heading 1–9, Caption, kiểu tùy chỉnh giữ mã kiểu), thuộc tính chữ (đậm, nghiêng, gạch chân, gạch ngang, chỉ số trên/dưới, phông, cỡ, màu, tô sáng, nền, chữ hoa), căn lề, thụt lề, giãn cách, giãn dòng, giữ với đoạn sau, ngắt trang trước, viền và nền đoạn; đánh số và gạch đầu dòng (numbering.xml, kể cả nhiều cấp 1./1.1./1.1.1. và kiểu tùy chỉnh như “Điều 1.”); bảng (lưới cột, gộp ngang/dọc, nền ô, viền từ kiểu bảng và từng ô, hàng tiêu đề lặp, căn dọc); ảnh nội tuyến và neo (hiển thị, đổi cỡ được); siêu liên kết trong/ngoài, dấu trang; trường PAGE/NUMPAGES/DATE/TITLE, mục lục (trường TOC → mục lục tự cập nhật của Writer); chú thích cuối trang/cuối tài liệu; nhận xét (kể cả trạng thái đã giải quyết); theo dõi thay đổi chèn/xóa với tác giả và thời gian; ngắt trang, ngắt section (giữ nguyên sectPr của từng section); thiết lập trang (khổ, hướng, lề, khoảng cách đầu/chân trang, trang đầu khác, chẵn/lẻ khác, số trang bắt đầu và kiểu số, đánh số dòng, căn dọc); đầu/chân trang ba ô trái–giữa–phải với trường số trang; phông và cỡ mặc định, giãn đoạn mặc định của Normal được đưa vào biến tài liệu.')
P('Thành phần chưa chỉnh sửa được (biểu đồ, SmartArt, hộp văn bản và hình vẽ, công thức toán, đối tượng nhúng, hình VML, điều khiển nội dung) hiển thị bằng ô giữ chỗ có nhãn (hộp văn bản hiện cả chữ bên trong), có thanh thông tin màu vàng liệt kê; khi lưu lại XML gốc được ghi nguyên vẹn. Khi lưu: sinh lại document.xml từ nội dung soạn thảo, giữ nguyên styles.xml (bổ sung kiểu còn thiếu), chủ đề, bảng phông, media, numbering.xml (thêm danh sách mới), đầu/chân trang gốc nếu không sửa, chú thích và nhận xét gốc nếu không đổi; section cuối giữ nguyên nếu không đổi thiết lập trang. Tệp mới sinh gói tối thiểu đầy đủ (styles, settings, numbering, header/footer, footnotes, comments, commentsExtended, docProps). Trang bìa của Writer được ghi thành section riêng căn dọc giữa, không đầu/chân trang.')
H2('4.33. Chia trang theo dòng (đã làm – dự thảo 3.5)')
P('Bố cục in chia trang theo dòng chữ thật: đo các dòng của từng khối bằng hình chữ nhật hiển thị, chèn khoảng trống ngay trước dòng đầu tiên vắt qua lề dưới để phần còn lại chạy tiếp ở đầu trang sau. Quy tắc: tối thiểu 2 dòng ở lại và 2 dòng sang trang (widow/orphan cơ bản); dòng đầu của đoạn hoặc mục danh sách vắt trang thì đẩy cả đoạn/mục; đề mục luôn đi cùng đoạn sau; bảng, vùng nhiều cột, biểu đồ chưa chia – đẩy nguyên khối nếu vừa một trang. Con trỏ và vùng chọn được giữ nguyên theo vị trí ký tự khi bộ phân trang tách/gộp nút chữ; không can thiệp khi đang gõ bộ gõ tiếng Việt (IME). Chia bảng theo hàng để ở Đợt 4.')
H2('4.34. Đợt 4b – các mục P1 còn lại của Writer (đã làm – dự thảo 3.8)')
P('Ngăn Kiểu: nút mở hộp thoại ở góc nhóm Kiểu (Trang đầu) mở ngăn bên phải liệt kê Normal, Title, Heading 1–3, Chú thích (Caption), Trích dẫn (Quote) hiển thị đúng dáng chữ; kiểu của đoạn đang đặt con trỏ được đánh dấu; bấm để áp dụng; có lệnh “Xóa định dạng, về Normal”. Đề mục 1–3 vẫn vào mục lục và ngăn Dẫn hướng như trước.')
P('Dấu trang (Chèn › Dấu trang): hộp thoại đặt tên (khoảng trắng đổi thành gạch dưới), danh sách dấu trang hiện có với Đi tới và Xóa. Dấu trang là neo không hiển thị trong văn bản, ghi thành bookmark trong DOCX và đọc lại được; liên kết trong tài liệu và tham chiếu chéo trỏ tới dấu trang.')
P('Tham chiếu chéo (Chèn › Tham chiếu chéo): chọn loại mục tiêu (Đề mục, Bảng, Hình, Dấu trang, Chú thích cuối trang), chọn nội dung chèn (tên đề mục/nhãn; chỉ số; số trang) và chèn thành liên kết trong tài liệu (Ctrl+bấm để nhảy tới). Đề mục hoặc chú thích được tham chiếu được gắn neo và khi lưu DOCX ghi thành bookmark + hyperlink w:anchor nên Word nhảy tới đúng chỗ.')
P('Chú thích bảng/hình: lệnh Chèn chú thích có menu “Chú thích bảng” / “Chú thích hình”, tự đánh số tiếp theo (Bảng 1., Bảng 2., Hình 1.…) theo số chú thích cùng loại đang có. Danh mục hình, bảng (Tham chiếu): chèn khối danh mục bảng hoặc danh mục hình tự lập từ các chú thích (nhãn + số trang, cập nhật cùng lúc với mục lục); ghi DOCX thành trường TOC \\c "Bảng" (hoặc "Hình") kèm kết quả nên Word hiện ngay và F9 cập nhật được; mở lại tệp nhận ra danh mục để tiếp tục tự cập nhật.')
P('Căn và bao quanh đối tượng: nhóm Sắp xếp (Bố cục và tab ngữ cảnh Định dạng hình) có Vị trí 9 ô, Ngắt chữ (cùng dòng, hình vuông, khít, xuyên qua, trên và dưới, sau/trước văn bản, đối tượng bên trái/phải), Căn chỉnh theo trang/lề/đối tượng đã chọn, Nhóm, Xoay – đã có từ dự thảo 2.7 và được giữ; mục này chỉ bỏ hai lệnh trùng lặp còn báo “sẽ có trong bản dựng sau”. Ảnh bao quanh ghi DOCX thành wp:anchor + wrapSquare như trước.')
P('Chính tả (F7 ở cả ba ứng dụng, xem Mục 7.1): Writer soát toàn bộ thân tài liệu (bỏ qua mục lục, trường, đối tượng giữ nguyên); Sheet soát các ô chữ (không phải công thức) của trang tính hiện hành theo thứ tự hàng, cột; Slide soát tiêu đề, nội dung, hộp văn bản và ghi chú của mọi trang chiếu. Hộp thoại dùng chung: ngữ cảnh có tô đỏ từ sai, danh sách gợi ý, ô Thay bằng, Bỏ qua / Bỏ qua tất cả / Thêm vào từ điển / Thay / Thay tất cả.')
P('Chưa làm trong 4b (giữ nguyên ưu tiên): Trộn thư (P2, Mục 4.8), Phương trình (P2), So sánh tài liệu (P2), kiểm tra chính tả tiếng Anh bằng Hunspell (P2), gạch đỏ ngay khi gõ cho Sheet/Slide (P2; Writer dùng gạch đỏ của trình duyệt).')

H1('5. P.Office Sheet – yêu cầu chức năng')
IMG('rId11','sheet_ui_mockup.png',CY)
CAP('Hình 4. Minh họa giao diện P.Office Sheet – Ribbon, thanh công thức, lưới, biểu đồ, tab trang tính và thanh trạng thái')
H2('5.1. Bố cục Ribbon')
T(['Tab','Nhóm lệnh chính','Ưu tiên'],[
 ['Trang đầu','Bộ nhớ tạm; Phông chữ; Căn chỉnh (wrap, gộp ô, hướng chữ); Số; Kiểu (định dạng có điều kiện, định dạng thành bảng, kiểu ô); Ô (chèn, xóa, định dạng); Chỉnh sửa (tổng tự động, điền, xóa, sắp xếp và lọc, tìm và chọn).','P1'],
 ['Chèn','Bảng; PivotTable (P2); ảnh, hình khối, biểu tượng, ảnh chụp màn hình (P2); hộp kiểm; biểu đồ, biểu đồ đề xuất, PivotChart (P2); sparkline (P2); slicer, timeline (P3); liên kết; nhận xét mới; hộp văn bản, đầu/chân trang, WordArt; phương trình, ký hiệu.','P1/P2'],
 ['Vẽ','Vẽ, Tẩy, Chọn khoanh vùng (Lasso); bộ bút (bút mực, bút chì, bút tô sáng) chọn màu và độ dày, thêm bút; vẽ bằng bàn di chuột; nét vẽ thành hình (P2). Dùng chung bộ máy bút với Writer và Slide (Mục 4.13, 6.11).','P1 (nét thành hình: P2)'],
 ['Bố cục trang','Chủ đề; Thiết lập trang (lề, hướng, khổ giấy, vùng in, ngắt trang, nền, in tiêu đề); Co giãn vừa trang (rộng, cao, tỷ lệ); Tùy chọn trang tính (xem/in đường lưới, xem/in tiêu đề hàng cột); Sắp xếp đối tượng. Áp dụng cho tất cả trang tính đang chọn (Mục 5.9).','P1'],
 ['Công thức','Chèn hàm; thư viện hàm theo nhóm; tổng tự động; quản lý tên (Name Manager); truy vết ô tham chiếu/phụ thuộc, hiển thị công thức, kiểm tra lỗi; tính từng bước (P2); tùy chọn tính toán.','P1/P2'],
 ['Dữ liệu','Nhập từ CSV/TXT; sắp xếp, lọc, lọc nâng cao (P2); tách cột (Text to Columns); xóa trùng lặp; xác thực dữ liệu; hợp nhất (P3); Goal Seek (P2); nhóm, bỏ nhóm, tổng phụ (Subtotal).','P1/P2'],
 ['Xem lại','Chính tả; nhận xét và ghi chú; bảo vệ trang tính, bảo vệ sổ làm việc, cho phép sửa vùng.','P1'],
 ['Xem','Chế độ xem sổ làm việc: Thường, Xem ngắt trang, Bố cục trang, Dạng xem tùy chỉnh (P2); Hiển thị: thước, đường lưới, thanh công thức, tiêu đề; Thu phóng: thu phóng, 100%, vừa vùng chọn; Cửa sổ: cửa sổ mới, sắp xếp tất cả, cố định ô (Freeze Panes), chia, ẩn/hiện cửa sổ, xem song song, cuộn đồng bộ, chuyển cửa sổ.','P1'],
 ['Tab ngữ cảnh','Thiết kế bảng; Biểu đồ (thiết kế, định dạng); PivotTable (phân tích, thiết kế); Định dạng ảnh/hình.','P1/P2'],
],[1500,6892,1400])
H2('5.2. Bảng tính và chỉnh sửa')
BL([
 'Workbook nhiều Worksheet; tạo, mở, lưu, đóng. Menu chuột phải trên tab trang tính như Excel: Chèn trang tính (Shift+F11), Xóa (hỏi lại khi có dữ liệu), Đổi tên (hoặc bấm đúp tab), Di chuyển hoặc sao chép… (chọn vị trí, tạo bản sao), Bảo vệ/Bỏ bảo vệ trang tính, Màu tab (bảng màu), Ẩn, Hiện…, Chọn tất cả trang tính, Bỏ nhóm. Không có Xem mã (VBA) vì ngoài phạm vi (Mục 5.13).',
 'Chọn ô/vùng ô/hàng/cột; thêm/xóa ô, hàng, cột; ẩn/hiện hàng cột.',
 'Kéo giãn linh hoạt độ rộng cột và chiều cao hàng: kéo biên tiêu đề cột/hàng (hiện số đo khi kéo), bấm đúp biên để tự vừa nội dung, kéo một biên khi đang chọn nhiều hàng/cột thì áp dụng cho cả vùng; hộp thoại Độ rộng cột… và Chiều cao hàng… nhập số áp dụng cho vùng chọn; hàng tự giãn theo ô có Xuống dòng; nhập 0 để ẩn; chế độ Tự vừa kích thước (bật/tắt trong Định dạng > Kích thước ô, mặc định bật): khi kéo rộng cột thì các hàng có ô xuống dòng tự thu thấp lại, khi kéo cao hàng thì cột tự thu hẹp vừa đủ, luôn tính theo ô có nhiều nội dung nhất trong hàng hoặc cột đó; nhập hoặc bật xuống dòng cũng tự vừa hàng; độ rộng/chiều cao giữ nguyên khi chèn, xóa hàng cột và lưu vào XLSX.',
 'Định dạng font, cỡ chữ, màu chữ, màu nền, đường viền; căn ngang/dọc; Wrap Text, Orientation, Indent; kiểu ô (Cell Styles).',
 'Gộp ô; định dạng số, tiền tệ, kế toán, ngày, giờ, phần trăm, phân số, khoa học, văn bản và định dạng tùy chỉnh.',
 'Dán đặc biệt (Paste Special): chỉ giá trị, công thức, định dạng, độ rộng cột, phép tính, chuyển vị (Transpose); dán liên kết.',
 'Format Painter, Clear Formatting, Conditional Formatting (tô ô theo quy tắc, thanh dữ liệu, thang màu, bộ biểu tượng), Freeze Panes, Split, Zoom, Gridlines.',
 'Sort, Filter, Remove Duplicates, Data Validation (danh sách thả xuống, khoảng số, ngày, thông báo lỗi), AutoFill (chuỗi số, ngày, tháng, danh sách tùy chỉnh), Find/Replace.',
 'Nhận xét và ghi chú trên ô; siêu liên kết; chèn ảnh, hình khối nổi trên lưới.',
 'Đi tới đặc biệt (Go To Special): chọn ô trống, ô công thức, hằng số, ô hiển thị, ô khác biệt; ẩn/hiện trang tính; điền chuỗi (Fill Series) theo bước, đến giá trị dừng.',
 'Phân tích nhanh (Quick Analysis) khi chọn vùng: gợi ý định dạng, biểu đồ, tổng – P2. Tự điền theo mẫu (Flash Fill) – P3.',
])
H2('5.3. Công thức và hàm thông dụng')
T(['Nhóm','Hàm/phép tính đề xuất','Ưu tiên'],[
 ['Phép toán','Cộng (+), trừ (-), nhân (*), chia (/), lũy thừa (^), phần trăm (%), nối chuỗi (&), so sánh (=, <>, >, <, >=, <=).','P1'],
 ['Tổng hợp','SUM, AVERAGE, MIN, MAX, COUNT, COUNTA, COUNTBLANK, SUMPRODUCT, SUBTOTAL, PRODUCT, LARGE, SMALL, RANK.EQ, MEDIAN.','P1'],
 ['Điều kiện, logic','IF, IFS, AND, OR, NOT, IFERROR, IFNA, SWITCH.','P1'],
 ['Tổng/đếm có điều kiện','SUMIF, SUMIFS, COUNTIF, COUNTIFS, AVERAGEIF, AVERAGEIFS, MAXIFS, MINIFS.','P1'],
 ['Văn bản','LEFT, RIGHT, MID, LEN, TRIM, CONCAT, TEXTJOIN, UPPER, LOWER, PROPER, TEXT, VALUE, SUBSTITUTE, REPLACE, FIND, SEARCH, REPT, EXACT.','P1'],
 ['Ngày tháng','TODAY, NOW, DATE, DAY, MONTH, YEAR, DATEDIF, WEEKDAY, WEEKNUM, EDATE, EOMONTH, NETWORKDAYS, WORKDAY, TIME, HOUR, MINUTE.','P1'],
 ['Làm tròn/số học','ROUND, ROUNDUP, ROUNDDOWN, INT, TRUNC, CEILING, FLOOR, MROUND, ABS, MOD, SQRT, POWER, RAND, RANDBETWEEN.','P1'],
 ['Tra cứu, tham chiếu','VLOOKUP, HLOOKUP, INDEX, MATCH, XLOOKUP, XMATCH, CHOOSE, ROW, COLUMN, ROWS, COLUMNS, INDIRECT, OFFSET.','P1'],
 ['Thông tin','ISBLANK, ISNUMBER, ISTEXT, ISERROR, ISNA, NA.','P1'],
 ['Mảng động','FILTER, SORT, SORTBY, UNIQUE, SEQUENCE; vùng tràn kết quả (spill).','P2'],
 ['Tài chính','PMT, PV, FV, NPV, IRR, RATE, NPER.','P1 (từ dự thảo 2.8)'],
 ['Thống kê','STDEV.S, STDEV.P, VAR.S, MODE, PERCENTILE, QUARTILE, CORREL, FORECAST.','P2'],
],[1900,6492,1400])
BL([
 'Hỗ trợ tham chiếu tương đối, tuyệt đối và hỗn hợp (F4); tham chiếu giữa các Sheet; tên vùng (Named Range) và Name Manager.',
 'Tham chiếu có cấu trúc trong bảng (ví dụ Bảng1[Thành tiền]) – P2.',
 'Tính toán phụ thuộc giữa các ô và tự động tính lại khi dữ liệu thay đổi; chế độ tính thủ công; cảnh báo tham chiếu vòng.',
 'Thông báo lỗi chuẩn (#DIV/0!, #N/A, #NAME?, #REF!, #VALUE!, #NUM!) kèm gợi ý nguyên nhân.',
 'Gợi ý hàm khi gõ (tự hoàn thành), chú giải tham số; hộp thoại Chèn hàm có tìm kiếm và mô tả tiếng Việt.',
 'Truy vết ô tham chiếu/phụ thuộc bằng mũi tên; tính từng bước (Evaluate Formula) – P2.',
 'Thanh công thức (Formula Bar) mở rộng nhiều dòng, Name Box, hiển thị công thức/kết quả và tổng nhanh (Tổng, Trung bình, Đếm, Min, Max) trên thanh trạng thái.',
])
H2('5.4. Dữ liệu và phân tích')
BL([
 'Sắp xếp nhiều cấp theo giá trị, màu ô, màu chữ; danh sách sắp xếp tùy chỉnh.',
 'Lọc tự động theo giá trị, điều kiện số/ngày/văn bản, theo màu; lọc nâng cao – P2.',
 'Tách cột theo ký tự phân cách hoặc độ rộng cố định; xóa trùng lặp; xác thực dữ liệu có danh sách thả xuống.',
 'Nhóm/bỏ nhóm hàng cột (Outline) và tổng phụ tự động (Subtotal).',
 'Nhập CSV/TXT có chọn bảng mã (UTF-8, Unicode) và ký tự phân cách.',
 'PivotTable cơ bản – P2 (đã làm ở bản 1.0.3, kèm Slicer, Mục 7.8): kéo thả trường vào Hàng, Cột, Giá trị, Bộ lọc; tổng/đếm/trung bình/min/max; nhóm theo ngày; làm mới dữ liệu; kiểu PivotTable.',
 'Goal Seek – P2; Hợp nhất dữ liệu (Consolidate), Slicer – P3.',
])
H2('5.5. Bảng dữ liệu và biểu đồ')
BL([
 'Format as Table: kiểu bảng, hàng tổng, nút lọc ở tiêu đề; tự mở rộng vùng bảng khi nhập dữ liệu mới.',
 'Biểu đồ cột, thanh, đường, tròn, vành khuyên, miền, phân tán (XY) và biểu đồ kết hợp có trục phụ.',
 'Chỉnh thành phần biểu đồ: tiêu đề, trục, chú giải, nhãn dữ liệu, đường lưới; kiểu và màu biểu đồ; đổi loại biểu đồ; chọn lại dữ liệu; chuyển hàng/cột.',
 'Sparkline (đường, cột, thắng/thua) trong ô – P2 (đã làm ở bản 1.0.3, Mục 7.8).',
])
H2('5.6. Chế độ xem trang in (P1)')
P('Chuyển nhanh bằng tab Xem hoặc ba nút ở thanh trạng thái (Thường, Bố cục trang, Xem ngắt trang). Chế độ xem được lưu riêng cho từng trang tính trong tệp XLSX.')
T(['Chế độ','Chức năng','Ưu tiên'],[
 ['Thường','Lưới ô liên tục; sau khi xem trước hoặc in hiển thị đường nét đứt đánh dấu ranh giới trang (có thể tắt).','P1'],
 ['Xem ngắt trang','Vùng in hiển thị sáng, ngoài vùng in tô xám; nhãn mờ “Trang 1, Trang 2…” trên từng trang; ngắt tự động nét đứt, ngắt thủ công nét liền; kéo đường ngắt để đổi trang (tự đổi tỷ lệ co giãn tương ứng); kéo viền để đổi vùng in; chuột phải chèn/xóa ngắt trang, đặt lại tất cả ngắt trang, đặt/xóa vùng in.','P1'],
 ['Bố cục trang','Hiển thị từng trang giấy với lề, thước cm; nhập và sửa dữ liệu trực tiếp; bấm vào vùng đầu/chân trang để gõ (trái, giữa, phải) và mở tab ngữ cảnh Đầu trang & Chân trang; kéo lề trên thước; ẩn/hiện khoảng trắng giữa các trang; nhập độ rộng cột, chiều cao hàng theo cm.','P1'],
 ['Dạng xem tùy chỉnh','Lưu và gọi lại tổ hợp thu phóng, hàng/cột ẩn, bộ lọc, thiết lập in theo tên (ví dụ “In tổng hợp”, “Xem chi tiết”).','P2'],
 ['Toàn màn hình','Ẩn Ribbon và thanh trạng thái để xem tối đa vùng dữ liệu.','P2'],
],W)
H2('5.7. Thiết lập trang in (Page Setup) (P1)')
P('Hộp thoại Thiết lập trang mở từ tab Bố cục trang, từ trang In hoặc từ chế độ Bố cục trang; gồm bốn thẻ như sau. Các thiết lập được lưu theo từng trang tính trong tệp XLSX.')
T(['Thẻ','Tùy chọn','Ưu tiên'],[
 ['Trang','Hướng dọc/ngang; co giãn theo tỷ lệ % (10–400%) hoặc vừa N trang rộng × M trang cao; khổ giấy (A4, A3, A5, Letter, Legal, tùy chỉnh); chất lượng in (dpi); số trang bắt đầu (Tự động hoặc số cụ thể).','P1'],
 ['Lề','Lề trên, dưới, trái, phải; khoảng cách đầu trang và chân trang đến mép giấy; căn giữa trang theo chiều ngang và/hoặc chiều dọc; xem trước sơ đồ lề.','P1'],
 ['Đầu trang/Chân trang','Mẫu dựng sẵn; đầu/chân trang tùy chỉnh ba vùng trái–giữa–phải với mã: số trang, tổng số trang, ngày, giờ, đường dẫn, tên tệp, tên trang tính, ảnh (logo); định dạng phông; trang chẵn lẻ khác nhau; trang đầu khác; co giãn theo tài liệu; căn theo lề trang.','P1'],
 ['Trang tính','Vùng in (nhiều vùng); hàng lặp lại ở đầu mỗi trang, cột lặp lại bên trái; in đường lưới; in đen trắng; chất lượng nháp; in tiêu đề hàng và cột; in nhận xét/ghi chú (không in, cuối trang tính, như hiển thị); hiển thị lỗi ô khi in (như hiển thị, trống, “--”, #N/A); thứ tự trang (xuống rồi sang, sang rồi xuống).','P1'],
 ['Nút chung','Xem trước khi in, Tùy chọn máy in; khi nhiều trang tính đang được chọn, mọi thay đổi áp dụng cho tất cả trang tính đó (Mục 5.9).','P1'],
],W)
H2('5.8. Xem trước khi in và In (P1)')
T(['Nhóm','Chức năng','Ưu tiên'],[
 ['Xem trước','Mở bằng Tệp > In hoặc Ctrl+P / Ctrl+F2; xem từng trang của mọi trang tính sẽ in, chuyển trang trước/sau, nhập số trang; thu phóng trang; hiển thị lề và kéo trực tiếp lề, đầu/chân trang và độ rộng cột ngay trên bản xem trước.','P1'],
 ['Phạm vi in','In trang tính đang chọn (một hoặc nhiều); in toàn bộ sổ làm việc; in vùng chọn; in bảng đang chọn; bỏ qua vùng in; in từ trang … đến trang ….','P1'],
 ['Máy in và bản in','Chọn máy in, thuộc tính máy in, số bản, in theo bộ, in một mặt/hai mặt (lật cạnh dài/ngắn, thủ công).','P1'],
 ['Trang giấy nhanh','Hướng; khổ giấy; lề (Thường, Rộng, Hẹp, Tùy chỉnh lần cuối); co giãn: Không co giãn, Vừa trang tính trên một trang, Vừa tất cả cột trên một trang, Vừa tất cả hàng trên một trang, Tùy chỉnh.','P1'],
 ['In nhiều trang tính','Các trang tính được chọn hoặc toàn bộ sổ in trong một lệnh in, đúng thiết lập riêng của từng trang tính; số trang liên tục qua các trang tính khi “Số trang bắt đầu” để Tự động, hoặc đánh số lại từ 1 cho từng trang tính (tùy chọn).','P1'],
 ['Xuất PDF nhiều trang tính','Xuất các trang tính đang chọn/toàn bộ sổ thành một tệp PDF; tùy chọn mỗi trang tính một tệp PDF riêng đặt tên theo tên trang tính.','P1 (tệp riêng: P2)'],
],W)
H2('5.9. Làm việc với nhóm trang tính đã chọn (P1)')
BL([
 'Chọn nhiều trang tính: bấm Shift để chọn liên tiếp, Ctrl để chọn rời; chuột phải > Chọn tất cả trang tính; thanh tiêu đề hiển thị “[Nhóm]”, các tab được chọn tô sáng; bấm một tab ngoài nhóm hoặc chuột phải > Bỏ nhóm để thoát.',
 'Thiết lập trang theo nhóm: khi đang chọn nhiều trang tính, mọi thay đổi ở tab Bố cục trang, hộp thoại Thiết lập trang và trang In (hướng, khổ giấy, lề, co giãn, đầu/chân trang, căn giữa trang, in đường lưới, in đen trắng…) áp dụng đồng thời cho tất cả trang tính trong nhóm.',
 'Vùng in và hàng/cột lặp tiêu đề theo nhóm: cho phép đặt cùng một địa chỉ (ví dụ $1:$3) cho tất cả trang tính trong nhóm – đây là cải tiến so với Excel, vốn chỉ cho đặt từng trang tính; lưu tệp XLSX vẫn ghi riêng cho từng trang tính nên tương thích.',
 'Định dạng và nhập liệu theo nhóm: nhập dữ liệu, công thức, định dạng ô, độ rộng cột, chiều cao hàng, chèn/xóa hàng cột tại một trang tính được áp dụng vào cùng vị trí ở mọi trang tính trong nhóm (phù hợp các trang tính cùng mẫu như Tháng 1…Tháng 12).',
 'Điền qua các trang tính: sao chép một vùng từ trang tính hiện hành sang các trang tính trong nhóm với lựa chọn Tất cả / Chỉ nội dung / Chỉ định dạng.',
 'Sao chép thiết lập trang: lệnh “Áp dụng thiết lập trang cho…” chọn trang tính nguồn và các trang tính đích, chọn nhóm thiết lập cần chép (trang, lề, đầu/chân trang, tùy chọn trang tính) – P2.',
 'In và xuất theo nhóm: in hoặc xuất PDF tất cả trang tính trong nhóm bằng một lệnh; bản xem trước hiển thị liên tục trang của mọi trang tính.',
 'An toàn: khi đang ở chế độ nhóm, thanh trạng thái hiển thị cảnh báo màu “Đang chỉnh sửa N trang tính”; lệnh Hoàn tác khôi phục thay đổi trên toàn bộ nhóm; tự bỏ nhóm khi lưu nếu người dùng chọn tùy chọn này.',
 'Công thức 3-D tham chiếu cùng ô qua nhiều trang tính, ví dụ =SUM(\'Tháng 1:Tháng 12\'!D10).',
])
H2('5.10. Bảo vệ')
BL([
 'Khóa/mở khóa ô, ẩn công thức; bảo vệ trang tính có mật khẩu với các quyền được phép (chọn ô, định dạng, chèn hàng…).',
 'Bảo vệ cấu trúc sổ làm việc; mã hóa tệp bằng mật khẩu mở.',
])

H2('5.17. Đợt 4a – các mục P1 còn lại của Sheet (đã làm – dự thảo 3.7)')
P('Ảnh và đối tượng vẽ: Chèn › Ảnh đưa ảnh từ máy vào trang tính (kéo để di chuyển, kéo góc để đổi cỡ giữ tỷ lệ, Shift để tự do, Delete để xóa). Khi mở XLSX, phần vẽ (drawing) được đọc: ảnh PNG/JPEG/GIF hiển thị đúng vị trí theo neo ô; biểu đồ Excel, SmartArt, hình vẽ, nhóm hình, đối tượng nhúng hiển thị bằng ô nét đứt có nhãn, di chuyển được, và khi lưu XML gốc được ghi nguyên vẹn với vị trí mới. Khi lưu lại, phần vẽ sinh lại gồm ảnh gốc (dùng lại media), ảnh mới (media mới) và đối tượng giữ nguyên.')
P('Chia cửa sổ (Xem › Chia): chia tại ô đang chọn thành 2 hoặc 4 ngăn cuộn độc lập; ngăn trên/trái cuộn đồng bộ với ngăn chính theo trục chung; kéo thanh chia để dời, bấm đúp hoặc bấm Chia lần nữa để bỏ; đọc/ghi <pane state="split"> của XLSX theo topLeftCell. Cửa sổ mới: mở cửa sổ trình duyệt thứ hai của cùng sổ làm việc, mọi thay đổi đồng bộ hai chiều tức thì (BroadcastChannel); ở bản cài đặt là cửa sổ hệ điều hành thật (đã làm 3.12, Mục 7.7).')
P('Nhóm cột: Dữ liệu › Nhóm khi chọn cả cột tạo nhóm cột, nút +/− ở tiêu đề cột bên phải nhóm; thu gọn đặt độ rộng 0 và nhớ độ rộng cũ; đọc từ outlineLevel của <col> và ghi lại tương ứng. Sắp xếp tùy chỉnh: hộp thoại nhiều cấp (tối đa 4 cấp, mỗi cấp chọn cột và chiều), tùy chọn hàng tiêu đề, ổn định, ô trống xếp cuối, chữ so sánh theo tiếng Việt, số theo giá trị.')
P('Tab Vẽ: Chọn, Bút, Bút dạ (trong suốt), Tẩy (xóa cả nét chạm), màu bút và độ dày; nét vẽ là lớp nổi trên lưới theo tọa độ lưới 100%. Lưu vào XLSX: nét vẽ được dựng thành một ảnh PNG neo đúng vị trí để Excel/LibreOffice hiển thị, đồng thời giữ nguyên dữ liệu nét trong phần riêng xl/poffice.json để P.Office mở lại vẫn sửa được từng nét (ink InkML gốc của Excel: P2).')
P('Trang đầu: hai nút Tăng/Giảm cỡ chữ theo dãy 8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72. Chèn › Hộp kiểm: biến các ô đang chọn thành hộp kiểm (bấm để đổi TRUE/FALSE, dùng được trong công thức; bấm lại lệnh để bỏ), ghi thành ô boolean trong XLSX và nhớ danh sách ô hộp kiểm trong xl/poffice.json. Tự lưu: công tắc trên thanh truy cập nhanh của Writer, Sheet, Slide; khi bật và tệp đã có trên máy (hoặc trình duyệt giữ quyền ghi), mọi thay đổi được ghi tự động sau 1,5–2 giây; nếu tệp chưa lưu lần nào thì bật sẵn và có hiệu lực sau lần Lưu đầu tiên.')

# ---------------- 6 SLIDE ----------------
H2('5.11. Cố định ngăn (Freeze Panes) và chia cửa sổ (P1)')
T(['Lệnh','Hành vi','Ưu tiên'],[
 ['Cố định tại ô','Cố định đồng thời các hàng phía trên và các cột bên trái ô đang chọn (chọn C3 → cố định hàng 1–2 và cột A–B); đường kẻ đậm đánh dấu ranh giới.','P1'],
 ['Cố định hàng trên cùng','Giữ hàng 1 khi cuộn dọc.','P1'],
 ['Cố định cột đầu tiên','Giữ cột A khi cuộn ngang.','P1'],
 ['Cố định nhiều hàng/cột','Chọn cả hàng (hoặc cả cột) rồi Cố định để giữ các hàng phía trên (cột bên trái) đó.','P1'],
 ['Bỏ cố định','Trả lại cuộn bình thường; lệnh đổi tên thành “Bỏ cố định ngăn” khi đang cố định.','P1'],
 ['Chia cửa sổ (Split)','Chia thành 2 hoặc 4 vùng cuộn độc lập tại ô chọn; kéo thanh chia; bấm đúp để bỏ.','P1'],
 ['Lưu và in','Lưu trạng thái cố định vào XLSX; khi in dùng “Hàng lặp lại ở đầu trang/Cột lặp lại bên trái” (Mục 5.7).','P1'],
],[2400,5992,1400])
H2('5.12. Các chức năng Excel thông dụng bổ sung (theo hướng dẫn sử dụng)')
T(['Nhóm','Chức năng','Ưu tiên'],[
 ['Trang đầu – Ô','Chèn/xóa ô (dịch phải/xuống), hàng, cột, trang tính; Định dạng: chiều cao hàng, độ rộng cột, tự vừa, ẩn/hiện, đổi tên, màu tab, khóa ô.','P1'],
 ['Trang đầu – Sửa','Tự tính tổng (AutoSum ▾: Tổng, Trung bình, Đếm, Lớn nhất, Nhỏ nhất); Điền (xuống, phải, chuỗi); Xóa (tất cả, định dạng, nội dung, nhận xét); Sắp xếp và lọc; Tìm và chọn (Tìm, Thay, Đi tới, Đi tới đặc biệt).','P1'],
 ['Hộp thoại Định dạng ô','Sáu thẻ: Số, Căn lề (ngang, dọc, xuống dòng, co cho vừa, gộp ô, hướng chữ), Phông, Viền, Tô màu, Bảo vệ.','P1'],
 ['Tay cầm điền','Kéo góc ô để sao chép hoặc điền chuỗi (1,2,3; Thứ 2…; Tháng 1…; ngày); bấm đúp để điền xuống hết vùng dữ liệu; nút tùy chọn sau khi điền.','P1'],
 ['Bảng dữ liệu','Định dạng như bảng (Ctrl+T), hàng tổng, nút lọc tiêu đề, tham chiếu có cấu trúc.','P1'],
 ['Tab Xem','Thường/Xem ngắt trang/Bố cục trang; dạng xem tùy chỉnh; hiện đường lưới, tiêu đề hàng cột, thanh công thức; thu phóng, 100%, thu phóng theo vùng chọn; cửa sổ mới, sắp xếp, cố định ngăn, chia, ẩn/hiện cửa sổ.','P1'],
 ['Công thức','Hiện công thức (Ctrl+`); truy vết ô tham chiếu và ô phụ thuộc; kiểm tra lỗi; định nghĩa tên, quản lý tên; tính toán tự động/thủ công.','P1'],
 ['Dữ liệu','Văn bản thành cột; xóa trùng lặp; xác thực dữ liệu; hợp nhất; nhóm/bỏ nhóm và tổng phụ (Subtotal); phân tích What-If (Goal Seek) – P2.','P1/P2'],
 ['Phím thông dụng','Ctrl+mũi tên, Ctrl+Shift+mũi tên, Ctrl+Space/Shift+Space chọn cột/hàng, Ctrl+; ngày hôm nay, F2 sửa ô, F4 đổi tham chiếu tuyệt đối, Alt+= tự tính tổng, Ctrl+D/Ctrl+R điền, Alt+Enter xuống dòng trong ô.','P1'],
 ['Tham khảo Google Sheets','Gợi ý tự điền thông minh; lọc theo giá trị nhanh trên tiêu đề; ô đánh dấu (checkbox) trong ô; danh sách thả xuống có màu – P2.','P2'],
],[1900,6492,1400])
H2('5.13. Rà soát danh sách tính năng Excel – làm, để sau, bỏ qua (P1/P2/P3)')
P('Đối chiếu “Cẩm nang tra cứu tính năng Microsoft Excel” (Excel 2019/2021/365) do người dùng cung cấp. Nguyên tắc lọc: giữ các chức năng người dùng văn phòng dùng hằng ngày và làm được gọn trong ứng dụng cục bộ; để sau các chức năng phân tích chuyên sâu tốn nhiều công sức; bỏ qua các chức năng gắn với hệ sinh thái, máy chủ hoặc ngôn ngữ lập trình riêng của Microsoft.')
T(['Nhóm (tab)','Làm trong bản 1.0 (P1)','Để sau (P2/P3) hoặc bỏ qua'],[
 ['Giao diện chung','Thanh truy cập nhanh (Lưu, Hoàn tác, Làm lại, tùy thêm nút); Name Box gõ địa chỉ để nhảy tới và đặt tên vùng; thanh công thức; tay cầm điền; tab trang tính; thanh trạng thái tự tính Tổng, Trung bình, Đếm, Lớn nhất, Nhỏ nhất.','–'],
 ['Tệp','Mới, mở, gần đây, mẫu cục bộ; Lưu XLSX, CSV, xuất PDF; In và xem trước; Tùy chọn: phông mặc định, tính tự động/thủ công, danh sách điền tùy chỉnh; đặt mật khẩu bảo vệ sổ.','P2: mã hóa mật khẩu mở tệp, Đánh dấu hoàn tất, Kiểm tra tài liệu (xóa thông tin ẩn), lưu XLSM giữ nguyên macro. Bỏ qua: OneDrive/SharePoint, xuất XPS, Add-in Solver và Analysis ToolPak, tab Developer.'],
 ['Trang đầu','Dán đặc biệt (giá trị, công thức, định dạng, chuyển vị); chép định dạng; phông, viền, tô màu; căn lề, xoay chữ, thụt lề, xuống dòng, gộp ô, Căn giữa qua vùng chọn, Co cho vừa ô; định dạng số và mã tùy chỉnh (#,##0 "VNĐ", dd/mm/yyyy, 0000); định dạng có điều kiện (ngưỡng, trùng lặp, thanh dữ liệu, thang màu, bộ biểu tượng); Định dạng thành bảng; kiểu ô; chèn/xóa, tự vừa hàng cột, đổi tên và tô màu tab; Tự tính tổng, Điền, Xóa, Sắp xếp và lọc, Tìm và chọn, Đi tới đặc biệt (ô trống, công thức, lỗi, hằng số).','–'],
 ['Chèn','Bảng (Ctrl+T); ảnh, hình khối, biểu tượng (dùng chung Writer); biểu đồ cột, thanh, đường, tròn, vành khuyên, vùng, phân tán; liên kết (Ctrl+K) tới ô/trang tính/web; hộp văn bản, đầu/chân trang, ký hiệu.','P2: PivotTable cơ bản, biểu đồ kết hợp có trục phụ, Biểu đồ đề xuất, Sparkline, sơ đồ (SmartArt), phương trình, chụp màn hình. P3: PivotChart, Slicer, Timeline, WordArt.'],
 ['Bố cục trang','Lề, hướng, khổ, vùng in, ngắt trang, in tiêu đề; Co giãn vừa trang (rộng 1 trang, cao tự động); in/xem đường lưới và tiêu đề hàng cột; sắp xếp đối tượng.','P2: Chủ đề (màu, phông) và ảnh nền trang tính.'],
 ['Công thức','Khoảng 130 hàm theo Mục 5.3, trong đó đưa nhóm Tài chính (PMT, PV, FV, NPV, IRR, RATE, NPER) lên P1 vì dùng nhiều trong thẩm định dự án; Chèn hàm có mô tả tiếng Việt; Định nghĩa tên và Quản lý tên; Truy vết ô tham chiếu/phụ thuộc; Hiện công thức (Ctrl+`); Tính tự động/thủ công (F9).','P2: mảng động FILTER, UNIQUE, SORT (vùng tràn), OFFSET, AGGREGATE, Tính từng bước (Evaluate Formula), thống kê nâng cao.'],
 ['Dữ liệu','Sắp xếp nhiều cấp (giá trị, màu); Lọc (Ctrl+Shift+L); Văn bản thành cột; Xóa trùng lặp; Xác thực dữ liệu (danh sách thả xuống, khoảng số, ngày); Nhóm/Bỏ nhóm hàng cột với nút +/−; Nhập CSV/TXT.','P2: Goal Seek, Tổng phụ (Subtotal), Lọc nâng cao. P3: Flash Fill (Ctrl+E), Hợp nhất (Consolidate), Scenario Manager, Data Table, Forecast Sheet. Bỏ qua: Power Query (Get Data từ Web/SQL/thư mục, Refresh All), kết nối dữ liệu ngoài.'],
 ['Xem lại','Chính tả (F7) có tiếng Việt; ghi chú ô (Notes) và nhận xét có trả lời; Bảo vệ trang tính, Cho phép sửa vùng, Bảo vệ cấu trúc sổ.','P2: Kiểm tra trợ năng. Bỏ qua: @nhắc tên người dùng (cần máy chủ cộng tác), Dịch, Từ điển đồng nghĩa.'],
 ['Xem','Thường, Xem ngắt trang (kéo đường ngắt), Bố cục trang; thước, đường lưới, thanh công thức, tiêu đề; thu phóng, 100%, vừa vùng chọn; Cố định ngăn, Chia, Cửa sổ mới, Sắp xếp tất cả, Xem song song.','P2: Dạng xem tùy chỉnh. Bỏ qua: Macro (ghi và chạy VBA).'],
 ['Tab ngữ cảnh','Thiết kế bảng (hàng tổng, tên bảng, chuyển về vùng thường, kiểu bảng); Biểu đồ (thành phần, đổi loại, chọn dữ liệu); Định dạng ảnh/hình (cắt, căn, nhóm, kích thước).','P2: Phân tích và Thiết kế PivotTable, trường tính toán.'],
 ['Phím tắt','Ctrl+T, Ctrl+Shift+L, Ctrl+1, Ctrl+;, Ctrl+mũi tên, Ctrl+Shift+mũi tên, Ctrl+PageUp/PageDown, Ctrl+D, Ctrl+R, Alt+=, F4, Alt+Enter, Ctrl+`, F2, Ctrl+Alt+V (Dán đặc biệt), Ctrl+G (Đi tới).','P3: Ctrl+E (Flash Fill).'],
],[1500,4646,3646])
P('Kết quả lọc: khoảng 85% lệnh trong cẩm nang nằm trong bản 1.0; các mục để sau chủ yếu là công cụ phân tích chuyên sâu (PivotTable, kịch bản, dự báo); các mục bỏ qua gắn với dịch vụ, máy chủ hoặc VBA của Microsoft và không cần cho người dùng cá nhân.')
H2('5.14. Rà soát theo ảnh Ribbon Excel (dự thảo 3.0)')
P('Đối chiếu ảnh các tab Trang đầu, Chèn, Vẽ và menu chuột phải tab trang tính của Excel (người dùng gửi 15/12/2026) với kế hoạch; các lệnh chưa có được bổ sung và phân mức như sau.')
T(['Lệnh trên Ribbon Excel','Xử lý trong P.Office Sheet','Mức'],[
 ['Tab Vẽ: Vẽ, Tẩy, Chọn khoanh vùng, bộ bút, Thêm bút, Vẽ bằng bàn di','Thêm tab Vẽ (Mục 5.1); nét vẽ là đối tượng nổi trên lưới, lưu vào XLSX dạng ink; dùng chung bộ bút với Writer và bút khi trình chiếu của Slide.','P1'],
 ['Tăng/giảm cỡ chữ (A^ A˅)','Hai nút cạnh ô cỡ chữ, bước theo dãy cỡ chuẩn 8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28…','P1'],
 ['Tăng/giảm số thập phân','Hai nút trong nhóm Số, áp dụng cho vùng chọn, giữ định dạng tiền tệ/phần trăm.','P1'],
 ['Hộp kiểm (Checkbox)','Chèn hộp kiểm vào ô, giá trị TRUE/FALSE dùng được trong công thức.','P1'],
 ['Menu chuột phải tab trang tính','Chèn, Xóa, Đổi tên, Di chuyển hoặc sao chép, Bảo vệ, Màu tab, Ẩn, Hiện, Chọn tất cả (Mục 5.2).','P1'],
 ['Menu chuột phải trên ô','Cắt, Sao chép, Dán, Dán đặc biệt ▸ (giá trị, công thức, định dạng, chuyển vị, hộp thoại); Chèn… (dịch ô sang phải/xuống dưới, cả hàng, cả cột); Xóa… (dịch ô sang trái/lên trên, cả hàng, cả cột); Xóa nội dung; Lọc ▸ (theo giá trị ô, theo màu ô, bật/tắt, xóa lọc); Sắp xếp ▸ (A→Z, Z→A, màu ô lên đầu, tùy chỉnh); Nhận xét mới, Ghi chú mới; Định dạng ô… (Ctrl+1); Chọn từ danh sách thả xuống… (các giá trị đã có trong cột); Định nghĩa tên…; Liên kết… (Ctrl+K), Mở liên kết; Cố định ngăn tại ô. Không có Từ điển đồng nghĩa và Writing Tools (Mục 5.13).','P1'],
 ['Tự lưu (AutoSave) trên thanh tiêu đề','Công tắc bật/tắt tự lưu ở thanh truy cập nhanh của cả ba ứng dụng; cơ chế tự lưu theo Mục 7.','P1'],
 ['Biểu đồ đề xuất','Gợi ý 3–4 kiểu biểu đồ theo hình dạng dữ liệu chọn.','P2'],
 ['Biểu đồ thác nước, chứng khoán, phễu, hộp râu','Bổ sung vào bộ biểu đồ mở rộng.','P2'],
 ['Ảnh chụp màn hình','Chèn ảnh chụp cửa sổ hoặc vùng màn hình.','P2'],
 ['PivotChart, PivotTable đề xuất','Theo PivotTable (Mục 5.13).','P2'],
 ['Dữ liệu từ ảnh (From Picture)','Nhận dạng bảng trong ảnh thành ô; cần OCR.','P3'],
 ['Bản đồ (Maps), Mô hình 3D, Đối tượng nhúng (Object)','Ít dùng trong văn phòng; xem xét theo phản hồi.','P3'],
 ['Biểu mẫu (Forms), tab Tự động hóa (Office Scripts), Writing Tools','Gắn với dịch vụ Microsoft hoặc hệ điều hành; không làm (cùng nhóm Macro/VBA, Add-in ở Mục 5.13).','Bỏ qua'],
],[2900,5392,1400])

H2('5.15. Biểu tượng minh họa trong menu lệnh (dự thảo 3.0)')
P('Theo góp ý khi dùng thử (15/12/2026): các mục trong menu thả xuống và menu chuột phải của Sheet học theo Excel – mỗi lệnh có biểu tượng nhỏ bên trái để người dùng hình dung nhanh, không mô tả dài bằng lời. Hai kiểu trình bày:')
BL([
 'Kiểu thẻ (biểu tượng 32 px + tiêu đề đậm + một dòng mô tả ngắn): dùng cho lệnh cần giải thích kết quả, ví dụ Cố định ngăn (hình lưới tô phần hàng/cột được giữ), Dán đặc biệt, Định dạng có điều kiện.',
 'Kiểu dòng (biểu tượng 16 px + tên lệnh + phím tắt): dùng cho các menu còn lại – Gộp ô (hình ô gộp theo từng cách), Viền ô (ô vuông với cạnh được kẻ), Chèn/Xóa hàng cột (lưới tô hàng/cột tác động), Kích thước hàng cột (mũi tên hai chiều), Tự tính tổng, Điền, Xóa, Sắp xếp & Lọc, Tìm & Chọn, Tính toán, What-If, menu chuột phải ô và tab trang tính.',
 'Biểu tượng lưới vẽ bằng SVG theo màu nhấn của ứng dụng; các lệnh chung (Cắt, Sao chép, Tìm, Khóa…) dùng bộ biểu tượng nét mảnh thống nhất toàn bộ P.Office. Writer và Slide áp dụng cùng nguyên tắc ở bản giao diện kế tiếp.',
])
H2('5.16. Ánh xạ lệnh Sheet ↔ cấu trúc XLSX để mở tệp Excel không lỗi (P1)')
P('Yêu cầu: các lệnh của Sheet phải có ý nghĩa và tham số đúng như Excel, để khi đọc một tệp .xlsx (chuẩn OOXML, ECMA-376) mọi thiết lập được hiểu đúng và khi ghi lại Excel mở được không báo lỗi sửa chữa. Bảng dưới là danh mục ánh xạ bắt buộc cho Mục 4.31 (đọc/ghi XLSX thật); mỗi dòng là một trường hợp kiểm thử vòng tròn (mở – sửa – lưu – mở lại bằng Excel).')
T(['Lệnh trong P.Office Sheet','Thành phần XLSX tương ứng','Ghi chú tương thích'],[
 ['Gộp và căn giữa, Gộp theo hàng, Gộp ô, Bỏ gộp','<mergeCells> với <mergeCell ref>; Căn giữa qua vùng chọn = alignment horizontal="centerContinuous"','Gộp theo hàng tạo nhiều mergeCell, mỗi hàng một vùng; giá trị chỉ giữ ở ô góc trên trái.'],
 ['Viền ô (9 kiểu)','<borders>/<border> với left/right/top/bottom/diagonal, style thin, medium, thick, double, dashed, dotted, hair','Viền ngoài đậm = medium; Viền dưới kép = double; viền trong khi tô "Tất cả viền" áp cho từng ô.'],
 ['Cố định ngăn / Chia cửa sổ','<sheetView><pane xSplit ySplit topLeftCell activePane state="frozen|split"/>','Cố định hàng trên cùng: ySplit=1, topLeftCell=A2; cột đầu: xSplit=1; chia cửa sổ dùng state="split".'],
 ['Định dạng số, tiền tệ, phần trăm, ngày, tăng/giảm thập phân','<numFmts> numFmtId chuẩn (0–49) và mã tùy chỉnh; cellXfs applyNumberFormat','Dùng đúng mã dựng sẵn khi trùng (ví dụ 9 = 0%, 14 = ngày); mã tiền Việt dùng [$₫-42A] hoặc "đ" tùy chọn người dùng.'],
 ['Phông, cỡ, đậm nghiêng gạch chân, màu chữ, màu nền','<fonts>, <fills patternFill solid fgColor>, <cellXfs>','Màu theo rgb ARGB hoặc theme+tint; đọc được cả indexed color của tệp cũ.'],
 ['Căn lề, xuống dòng, thu nhỏ vừa ô, góc xoay chữ','<alignment horizontal vertical wrapText shrinkToFit textRotation indent/>','Tự vừa hai chiều (Mục 5.2) chỉ là hành vi giao diện, lưu kết quả vào ht/width; không có thuộc tính riêng trong XLSX.'],
 ['Độ rộng cột, chiều cao hàng, ẩn hàng cột, tự vừa','<cols><col min max width customWidth hidden bestFit/>; <row ht customHeight hidden/>','Đơn vị width của Excel = số ký tự phông mặc định + đệm; quy đổi px ↔ width theo công thức Excel để không lệch.'],
 ['Chèn/Xóa ô dịch chuyển, hàng, cột','Cập nhật địa chỉ ô, công thức, mergeCells, định dạng có điều kiện, xác thực, tên, autoFilter, vùng in','Khi dịch ô phải điều chỉnh mọi tham chiếu như Excel, kể cả tham chiếu tuyệt đối và vùng tên.'],
 ['Sắp xếp & Lọc, Lọc theo màu/giá trị','<autoFilter ref> với <filterColumn><filters>/<colorFilter>/<customFilters>; <sortState>','Trạng thái lọc ẩn hàng ghi bằng row hidden="1"; giữ sortState để Excel hiện mũi tên đúng.'],
 ['Định dạng có điều kiện (lớn hơn, nhỏ hơn, thanh dữ liệu, thang màu, trùng lặp, bộ biểu tượng)','<conditionalFormatting sqref><cfRule type="cellIs|dataBar|colorScale|duplicateValues|iconSet" priority dxfId>; <dxfs>','Phần mở rộng x14 (thanh dữ liệu kiểu mới) đọc được, ghi lại dạng chuẩn; thứ tự priority giữ nguyên.'],
 ['Xác thực dữ liệu, Chọn từ danh sách','<dataValidations><dataValidation type="list|whole|decimal|date|textLength|custom" sqref formula1/>','Danh sách thả xuống chuột phải chỉ lấy giá trị cột hiện có, không ghi vào tệp.'],
 ['Ghi chú, Nhận xét','Ghi chú = comments + vmlDrawing (legacy note); Nhận xét luồng = threadedComments + persons (P2)','Đọc được cả hai; bản 1.0 ghi ghi chú kiểu cũ để mọi Excel mở được.'],
 ['Liên kết','<hyperlinks><hyperlink ref r:id|location display tooltip/> + relationship','Liên kết nội bộ dùng location="Sheet!A1"; liên kết ngoài qua rels TargetMode="External".'],
 ['Bảo vệ trang tính, bảo vệ sổ','<sheetProtection sheet objects scenarios … algorithmName hashValue saltValue spinCount/>; <workbookProtection>','Mật khẩu băm SHA-512 theo chuẩn mới; vẫn đọc được tệp dùng băm 16 bit cũ.'],
 ['Tab trang tính: thêm, xóa, đổi tên, di chuyển/sao chép, màu, ẩn/hiện','workbook.xml <sheets><sheet name sheetId r:id state="hidden|veryHidden"/>; <sheetPr><tabColor rgb/>','Giới hạn tên 31 ký tự, không dùng : \\ / ? * [ ]; sheet veryHidden chỉ hiện qua hộp thoại Hiện… nếu người dùng bật.'],
 ['Nhóm trang tính','Không lưu trạng thái nhóm; thao tác áp dụng ngay vào từng sheet','Giống Excel: nhóm chỉ tồn tại trong phiên làm việc.'],
 ['Tên đã định nghĩa, Định nghĩa tên','<definedNames><definedName name localSheetId hidden>','Vùng in = _xlnm.Print_Area; In tiêu đề = _xlnm.Print_Titles; vùng lọc = _xlnm._FilterDatabase (hidden).'],
 ['Thiết lập trang, ngắt trang, co giãn, lưới/tiêu đề khi in','<pageSetup paperSize orientation scale fitToWidth fitToHeight/>; <pageMargins>; <rowBreaks>/<colBreaks>; <printOptions gridLines headings/>; <headerFooter>','paperSize A4 = 9, A3 = 8, Letter = 1; fitToPage đặt trong <sheetPr><pageSetUpPr fitToPage="1"/>.'],
 ['Nhóm hàng/cột (Phân cấp)','<row outlineLevel collapsed/>, <col outlineLevel/>; <sheetFormatPr outlineLevelRow/>','Nút +/– hiện theo summaryBelow/summaryRight trong <sheetPr><outlinePr>.'],
 ['Công thức, hàm, tính thủ công/tự động','<f> với t="shared|array" khi cần; <calcPr calcMode="auto|manual" fullCalcOnLoad/>','Ghi kèm giá trị đã tính (<v>) để Excel và trình xem khác hiển thị ngay; tên hàm tiếng Anh chuẩn, tham số cách nhau bằng dấu phẩy trong tệp.'],
 ['Bảng (Định dạng như bảng), biểu đồ, ảnh, hình vẽ, nét bút tab Vẽ','tables/table.xml với tableStyleInfo (tên kiểu, cột đầu/cuối, dải hàng/cột), headerRowCount, totalsRowCount, autoFilter; theme/theme1.xml; charts/chart.xml; drawings/drawing.xml (twoCellAnchor); nét bút = ink (P2)','Nhiều bảng một trang; bảng giữ tên cột duy nhất; 60 kiểu bảng dựng sẵn vẽ theo màu chủ đề của tệp; tham chiếu có cấu trúc giữ nguyên trong công thức; biểu đồ loại chưa hỗ trợ đọc vào dạng "giữ nguyên khi lưu lại" không làm mất dữ liệu.'],
 ['Các thành phần chưa hỗ trợ (PivotTable, macro, slicer, sparkline, mô hình 3D…)','Giữ nguyên phần tệp gốc (round-trip) khi lưu lại; báo trên thanh thông tin "Tệp có thành phần chưa hiển thị"','Không được xóa hoặc làm hỏng phần chưa hiểu; .xlsm giữ vbaProject.bin nguyên vẹn.'],
],[2600,3900,3192])
P('Nguyên tắc mở tệp khi gặp lệnh P.Office chưa có (yêu cầu 15/12/2026): không bao giờ từ chối mở hay báo lỗi tệp. Mọi ô vẫn hiển thị nội dung (giá trị đã tính, chữ, số, định dạng cơ bản); thành phần chưa hỗ trợ (PivotTable, slicer, sparkline, macro, biểu đồ lạ, hiệu ứng x14…) được hiển thị ở mức đọc được – giá trị tĩnh của PivotTable, ô trống thay cho sparkline, ảnh thay cho đối tượng nhúng – kèm một dòng thông tin màu vàng dưới Ribbon "Tệp có N thành phần P.Office chưa chỉnh sửa được; sẽ được giữ nguyên khi lưu". Khi lưu, các phần đó được chép nguyên vẹn từ tệp gốc để Excel mở lại đầy đủ.')
P('Bộ kiểm thử tương thích: tối thiểu 30 tệp mẫu .xlsx do Excel 2016/2019/365 tạo (có đủ các trường hợp ở bảng trên) và tệp từ Google Sheets, LibreOffice; tiêu chí đạt là Excel mở tệp P.Office ghi lại mà không hiện thông báo "We found a problem with some content".')

H1('6. P.Office Slide – yêu cầu chức năng')
IMG('rId12','slide_ui_mockup.png',CY)
CAP('Hình 5. Minh họa giao diện P.Office Slide – Ribbon, danh sách slide, vùng soạn, ghi chú và ngăn hiệu ứng')
H2('6.1. Bố cục Ribbon')
T(['Tab','Nhóm lệnh chính','Ưu tiên'],[
 ['Trang đầu','Bộ nhớ tạm; Trang chiếu (trang mới, bố cục, đặt lại, phần); Phông chữ; Đoạn văn; Vẽ (hình khối, sắp xếp, kiểu nhanh, tô/viền); Chỉnh sửa.','P1'],
 ['Chèn','Trang mới; bảng; ảnh, hình khối, biểu tượng; sơ đồ (P2); biểu đồ; hộp văn bản, đầu/chân trang, số trang, ngày giờ; ký hiệu; liên kết và hành động; âm thanh, video (P2).','P1/P2'],
 ['Thiết kế','Chủ đề và biến thể màu/phông; kích thước slide (16:9, 4:3, tùy chỉnh); định dạng nền.','P1'],
 ['Chuyển tiếp','Bộ hiệu ứng chuyển trang; tùy chọn hướng; thời lượng; âm thanh; chuyển khi bấm hoặc sau thời gian; áp dụng cho tất cả.','P1'],
 ['Hiệu ứng','Hiệu ứng xuất hiện, nhấn mạnh, biến mất; đường chuyển động (P2); tùy chọn hiệu ứng; bắt đầu, thời lượng, độ trễ; ngăn hiệu ứng; sao chép hiệu ứng.','P1/P2'],
 ['Trình chiếu','Từ đầu, từ slide hiện tại; chế độ người thuyết trình; ẩn slide; trình chiếu tùy chỉnh, diễn tập thời gian (P2); thiết lập trình chiếu, chọn màn hình.','P1/P2'],
 ['Xem lại','Chính tả; nhận xét; so sánh bản trình bày (P3).','P1'],
 ['Xem','Thường, dàn ý, sắp xếp slide, trang ghi chú, chế độ đọc; Slide Master; thước, lưới, đường căn; thu phóng.','P1'],
 ['Tab ngữ cảnh','Định dạng hình; Định dạng ảnh; Thiết kế bảng, Bố cục bảng; Biểu đồ; Phát lại âm thanh/video (P2).','P1'],
],[1500,6892,1400])
H2('6.2. Slide, bố cục và mẫu')
BL([
 'Tạo, nhân bản, xóa, ẩn, sắp xếp slide (kéo thả ở danh sách và chế độ sắp xếp); chia slide thành Phần (Section).',
 'Bố cục: tiêu đề, tiêu đề và nội dung, hai cột, so sánh, chỉ tiêu đề, trống, ảnh có chú thích.',
 'Slide Master và bố cục tùy chỉnh: sửa phông, màu, logo, chỗ giữ chỗ (placeholder) áp dụng cho toàn bộ bài.',
 'Theme, màu chủ đạo, nền (màu, chuyển sắc, ảnh); tỷ lệ 16:9, 4:3 và tùy chỉnh; tái sử dụng slide từ tệp khác – P2.',
 'Đầu/chân trang, số slide, ngày; không hiện trên slide tiêu đề.',
])
H2('6.3. Văn bản và đối tượng')
BL([
 'Định dạng văn bản, danh sách, căn chỉnh; tự co chữ vừa khung (AutoFit); chia cột trong hộp văn bản.',
 'Chèn ảnh (cắt, đổi kích thước, chỉnh độ sáng/tương phản cơ bản, viền, bóng), hình khối có tô/viền/bóng, đường kẻ, mũi tên, biểu tượng.',
 'Bảng và biểu đồ dùng chung bộ máy với Writer và Sheet.',
 'Căn chỉnh, phân bố đều, nhóm/bỏ nhóm, đưa lên trước/ra sau, xoay, lật; đường căn thông minh khi kéo; ngăn Chọn để ẩn/hiện, đổi tên đối tượng.',
 'Chép định dạng; công cụ chọn màu từ màn hình (Eyedropper) – P2; sơ đồ (danh sách, quy trình, chu trình, phân cấp) – P2.',
 'Chèn âm thanh, video từ tệp; cắt đoạn phát cơ bản – P2 (đã làm ở bản 1.0.3: tab Phát lại đủ tùy chọn như PowerPoint, Mục 7.8).',
])
H2('6.4. Chuyển tiếp và hiệu ứng động')
BL([
 'Hiệu ứng chuyển trang cơ bản: mờ dần, đẩy, quét, tách, che, hiện ra, thu phóng; tùy chọn hướng và thời lượng.',
 'Hiệu ứng đối tượng: xuất hiện, mờ dần, bay vào, thu phóng, nhấn mạnh (phóng to, đổi màu, nhấp nháy), biến mất; hiệu ứng theo từng đoạn văn.',
 'Bắt đầu khi bấm, cùng hiệu ứng trước, sau hiệu ứng trước; thời lượng; độ trễ; ngăn hiệu ứng để sắp xếp thứ tự và phát thử.',
 'Đường chuyển động – P2; kích hoạt hiệu ứng khi bấm vào đối tượng – P3.',
])
H2('6.5. Trình chiếu và thuyết trình')
BL([
 'Ghi chú thuyết trình; trình chiếu toàn màn hình; điều khiển bằng bàn phím, chuột và bút trình chiếu (clicker).',
 'Màn hình đen/trắng (B/W), nhảy đến slide bằng số + Enter, thanh điều khiển khi trình chiếu.',
 'Chế độ người thuyết trình trên màn hình thứ hai: slide hiện tại, slide kế tiếp, ghi chú, đồng hồ và thời gian đã trình bày – P1.',
 'Con trỏ laser, bút và bút tô sáng để ghi chú trên slide – P2; diễn tập và ghi thời gian – P2; trình chiếu lặp tự động – P3.',
])
H2('6.6. Lưu và xuất')
BL([
 'Mở/lưu PPTX, POTX; xuất PDF (slide, trang ghi chú, tài liệu phát tay nhiều slide/trang); xuất từng slide thành PNG/JPG.',
 'Kiểm thử bảo toàn bố cục và đối tượng khi trao đổi với Microsoft PowerPoint; xuất video – P3.',
])

H2('6.7. Slide Master và bố cục tùy chỉnh (P1)')
P('Slide Master là nơi đặt định dạng dùng chung cho cả bài; người dùng không phải sửa từng slide. Cách làm giữ đơn giản hơn PowerPoint: một Master cho mỗi bài (nhiều Master là P2), các bố cục con kế thừa Master.')
BL([
 'Xem > Slide Master mở chế độ sửa mẫu, có tab ngữ cảnh Slide Master; ngăn trái hiện Master ở trên cùng và các bố cục con thụt vào bên dưới, ghi số slide đang dùng mỗi bố cục.',
 'Sửa trên Master: màu nền, phông tiêu đề và phông nội dung, màu chữ, dải màu nhấn, logo, chân trang; thay đổi áp dụng ngay cho mọi bố cục và mọi slide.',
 'Bố cục dựng sẵn: Tiêu đề; Tiêu đề và nội dung; Đầu mục phần; Hai nội dung; So sánh; Chỉ tiêu đề; Trống; Ảnh có chú thích.',
 'Chỉ có ở bố cục con: ẩn đồ họa nền của Master, bật/tắt tiêu đề và chân trang, chèn chỗ giữ chỗ (nội dung, văn bản, ảnh, bảng, biểu đồ); thêm, nhân bản, đổi tên, xóa bố cục không dùng.',
 'Trên slide thường: đổi bố cục (Trang đầu > Bố cục) và Đặt lại để đưa chỗ giữ chỗ về vị trí, định dạng của bố cục; nội dung đã nhập được giữ.',
 'Lưu thành mẫu POTX; nhiều Master trong một bài, áp dụng Master của bài khác – P2.',
])
H2('6.8. Phần (Section) và sắp xếp slide (P1)')
BL([
 'Thêm phần tại slide đang chọn; đổi tên, thu gọn/mở rộng, xóa phần (giữ hoặc xóa slide trong phần); di chuyển cả phần lên/xuống.',
 'Kéo thả để sắp xếp slide ở ngăn hình thu nhỏ và chế độ Sắp xếp trang; chọn nhiều slide bằng Ctrl/Shift để di chuyển, xóa, ẩn, áp dụng chuyển tiếp cùng lúc.',
 'Ngăn hình thu nhỏ đánh số slide, hiện ký hiệu có hiệu ứng (★) và slide ẩn (mờ, số gạch chéo).',
])
H2('6.9. Chuyển tiếp có tùy chọn (P1)')
BL([
 'Bộ chuyển tiếp P1: Không, Mờ dần, Đẩy, Quét, Tách, Che, Hiện ra, Thu phóng; xem trước ngay khi chọn.',
 'Tùy chọn hiệu ứng theo hướng (từ phải, trái, trên, dưới); thời lượng (giây, bước 0,25).',
 'Chuyển trang: khi bấm chuột và/hoặc tự động sau thời gian đặt sẵn; Áp dụng cho tất cả.',
 'Âm thanh khi chuyển trang và chuyển tiếp 3D (Morph, Cube) – P3.',
])
H2('6.10. Hiệu ứng động và ngăn hiệu ứng (P1)')
BL([
 'Ba nhóm hiệu ứng: Xuất hiện (Xuất hiện, Mờ dần, Bay vào, Thu phóng, Nảy lên), Nhấn mạnh (Phóng to/thu nhỏ, Nhấp nháy, Đổi màu chữ), Biến mất (Biến mất, Mờ dần ra, Bay ra); mỗi nhóm có màu riêng trong ngăn hiệu ứng (xanh, vàng, đỏ).',
 'Một đối tượng có nhiều hiệu ứng (nút Thêm hiệu ứng); hiệu ứng cho tiêu đề, nội dung, hình, ảnh, bảng, biểu đồ; nội dung danh sách có thể xuất hiện lần lượt theo từng đoạn.',
 'Thời điểm bắt đầu: Khi bấm, Cùng với hiệu ứng trước, Sau hiệu ứng trước; thời lượng; độ trễ; tùy chọn hướng (bay từ trái, phải, trên, dưới).',
 'Ngăn hiệu ứng: danh sách đánh số theo lần bấm, kéo hoặc mũi tên lên/xuống để đổi thứ tự, sửa thời điểm/thời lượng/độ trễ ngay trên từng dòng, Phát từ dòng đang chọn, Phát tất cả.',
 'Trên slide, đối tượng có hiệu ứng hiện thẻ số thứ tự khi đang ở tab Hiệu ứng.',
 'Chép hiệu ứng (Animation Painter): chép toàn bộ hiệu ứng của đối tượng nguồn sang đối tượng khác.',
 'Đường chuyển động – P2; kích hoạt khi bấm vào đối tượng (Trigger) – P3.',
])
H2('6.11. Trình chiếu và công cụ khi trình chiếu (P1)')
BL([
 'Thanh điều khiển mờ ở góc dưới bên trái: Trước, Tiếp, Bút, Xem mọi slide, Thu phóng (P2), Thêm (màn hình đen/trắng, kết thúc).',
 'Bút vẽ và bút tô sáng trên slide trong lúc trình chiếu, chọn màu, Tẩy, Xóa tất cả nét; hỏi giữ hay bỏ nét khi kết thúc (giữ nét là P2). Con trỏ laser (Ctrl + giữ chuột) – P1.',
 'Lưới “Xem mọi slide” (phím G hoặc dấu −) để nhảy nhanh đến slide bất kỳ; số + Enter; Home/End.',
 'Thiết lập trình chiếu: toàn màn hình hoặc cửa sổ; lặp liên tục đến khi nhấn Esc; bỏ qua slide ẩn; dùng hoặc bỏ thời gian tự chuyển; chọn màn hình trình chiếu.',
 'Chế độ người thuyết trình như Mục 6.5, có thêm bút/laser và lưới slide; kết thúc trình chiếu bằng màn hình đen “Kết thúc trình chiếu, bấm để thoát”.',
 'Diễn tập và ghi thời gian, trình chiếu tùy chỉnh (chọn một tập slide) – P2.',
])
H2('6.12. Đầu/chân trang, số slide và ngày (P1)')
BL([
 'Hộp thoại Đầu trang và chân trang: ngày giờ (tự cập nhật hoặc cố định), số slide, văn bản chân trang; Không hiện trên slide tiêu đề; Áp dụng cho slide này hoặc tất cả.',
 'Vị trí và định dạng chân trang lấy từ Slide Master.',
])
H2('6.13. Phạm vi giao diện bản dựng 0.5')
P('Bản dựng giao diện 0.5 (đi kèm dự thảo này) minh họa phần Slide ở mức tương đương Writer và Sheet: chế độ Slide Master có tab ngữ cảnh và các bố cục, Phần (Section), chuyển tiếp có hướng/thời lượng/tự chuyển, hiệu ứng nhiều nhóm có Bắt đầu/Thời lượng/Độ trễ và ngăn hiệu ứng sắp xếp được, Chép hiệu ứng, bút/tô sáng/laser và lưới slide khi trình chiếu, Thiết lập trình chiếu và đầu/chân trang. Đọc/ghi PPTX thật chưa có trong bản dựng này.')

H2('6.14. Đọc/ghi PPTX (đã làm – dự thảo 3.6)')
P('Slide dùng bộ đọc/ghi PPTX riêng (JSZip + XML), cùng nền với Writer và Sheet. Khi mở tệp: kích thước slide (16:9, 4:3, tùy ý) được quy đổi về khung 960×540 có căn giữa; chủ đề (bảng màu, phông tiêu đề/nội dung) và Slide Master (nền, màu chữ, cỡ chữ) đọc từ tệp; mỗi bố cục của tệp thành một bố cục P.Office (nhận dạng loại: tiêu đề, tiêu đề và nội dung, đầu mục phần, hai nội dung, so sánh, chỉ tiêu đề, trống, ảnh có chú thích) với vị trí chỗ giữ chỗ kế thừa từ Master; từng slide đọc tiêu đề, nội dung một/hai cột theo cấp đoạn (cấp con thụt vào), hình khối cơ bản (chữ nhật, bo góc, elip, tam giác, mũi tên, sao, đường thẳng) với màu tô, màu viền, chữ bên trong (màu, cỡ, phông, đậm, nghiêng, căn), hộp văn bản tự do, ảnh (PNG/JPEG/GIF/SVG), xoay; ghi chú người thuyết trình; slide ẩn; Phần (sectionLst); chân trang (ngày, chữ, số trang) theo khung thật có trên slide; chuyển tiếp (mờ dần, đẩy, quét, tách, che, hiện ra, thu phóng với hướng, thời lượng, tự chuyển sau n giây) và hiệu ứng (xuất hiện, mờ dần, bay vào, thu phóng, phóng to, nhấp nháy, biến mất, bay ra… với thời điểm bắt đầu, thời lượng, độ trễ, theo đoạn).')
P('Thành phần chưa chỉnh sửa được (bảng, biểu đồ, SmartArt, nhóm hình, hình dạng phức tạp, đối tượng nhúng; video/âm thanh sửa được từ dự thảo 3.14) hiển thị bằng ô nét đứt có nhãn (bảng hiện cả nội dung chữ), có thanh thông tin màu vàng liệt kê; người dùng vẫn di chuyển hoặc đổi kích thước được; khi lưu, XML gốc của đối tượng được ghi nguyên vẹn với vị trí mới. Khi lưu lại tệp đã mở: giữ nguyên Slide Master, bố cục, chủ đề, media và các phần khác của gói; sinh lại từng slide (chỗ giữ chỗ ghi theo chỉ số của bố cục gốc để PowerPoint định vị đúng), giữ nguyên XML chuyển tiếp/hiệu ứng gốc nếu người dùng không sửa, ghi lại ghi chú, slide ẩn, Phần, tiêu đề tài liệu; slide bị xóa được gỡ khỏi gói. Tệp mới tạo từ P.Office ghi đầy đủ chủ đề, Master, bố cục, chân trang, chuyển tiếp và hiệu ứng. Tiêu chí: tệp ghi ra mở được bằng python-pptx và LibreOffice (chuyển PDF không lỗi); kiểm thử đơn vị và kịch bản giao diện ở Mục 11.')

# ---------------- 7 CENTER ----------------H2('6.15. Đợt 4c – các mục P1 còn lại của Slide (đã làm – dự thảo 3.9)')
P('Bảng: Chèn › Bảng (hộp thoại số hàng/cột hoặc chèn nhanh 2×3 … 6×5) tạo bảng có hàng tiêu đề tô màu nhấn; bấm vào ô để gõ, kéo thanh trên bảng để di chuyển, kéo góc để đổi cỡ. Tab ngữ cảnh Thiết kế bảng (hàng tiêu đề, kiểu bảng, màu tiêu đề, màu viền, cỡ chữ, xóa bảng) và Bố cục bảng (chèn hàng trên/dưới, cột trái/phải, xóa hàng/cột). Bảng trong tệp PPTX mở ra được đọc thành bảng sửa được (giữ XML gốc để ghi lại nguyên vẹn nếu không sửa); khi sửa, ghi lại thành a:tbl thật mà PowerPoint/LibreOffice/python-pptx đều đọc.')
P('Biểu đồ: Chèn › Biểu đồ mở hộp thoại biểu đồ dùng chung với Writer (cột, cột chồng, thanh, đường, vùng, tròn, vành khuyên, phân tán; bảng dữ liệu sửa trực tiếp; chú giải, nhãn, lưới, bảng màu). Tab ngữ cảnh Thiết kế biểu đồ đổi loại, bật/tắt chú giải – nhãn – lưới, Sửa dữ liệu (bấm đúp cũng mở). Biểu đồ Excel trong tệp PPTX mở ra được đọc thành biểu đồ P.Office (loại, tiêu đề, danh mục, chuỗi, chú giải, nhãn, lưới); giữ nguyên phần biểu đồ gốc nếu không sửa, khi sửa ghi phần biểu đồ c:chartSpace mới với dữ liệu ghi trực tiếp (strLit/numLit).')
P('Kích thước trang chiếu (Thiết kế): Màn hình rộng 16:9 (mặc định), Chuẩn 4:3, 16:10, Khổ A4 ngang hoặc tùy chỉnh theo cm; chọn co giãn nội dung cho vừa trang mới hoặc giữ nguyên. Canvas P.Office rộng 960 điểm, cao theo tỷ lệ; tệp PPTX mở ra hiển thị đúng tỷ lệ thật (không còn viền đen) và khi đổi kích thước thì sldSz được ghi lại.')
P('Trang đầu: Cắt, Sao chép, Dán (Ctrl+X/C/V) cho đối tượng đang chọn hoặc cho các trang chiếu đang chọn (dán sau trang hiện hành, đổi mã nhận dạng); Chép định dạng (màu tô, viền, chữ) từ hình này sang hình khác; Dấu đầu dòng/Đánh số bật tắt cho khung nội dung (tự đánh số lại); Sắp xếp (đưa lên trên cùng/một lớp, xuống một lớp/dưới cùng); Kiểu nhanh 8 bộ màu tô–viền–chữ; Tìm và thay thế (Ctrl+F/H) trong tiêu đề, nội dung, hộp văn bản, ô bảng, ghi chú của mọi trang, có Tìm tiếp, Thay thế, Thay tất cả; Ngăn Chọn liệt kê đối tượng theo lớp, đổi tên, ẩn/hiện (ẩn vẫn lưu vào PPTX với hidden="1").')
P('Chèn › Liên kết và hành động (Ctrl+K) cho hình/ảnh: URL, trang chiếu trong bài, hành động (trang kế tiếp/trước/đầu/cuối); khi trình chiếu bấm vào đối tượng để đi theo liên kết; ghi PPTX thành a:hlinkClick (hyperlink ngoài, ppaction://hlinksldjump, ppaction://hlinkshowjump) và đọc lại được. Xem lại › Nhận xét: ngăn nhận xét theo trang, nhận xét mới (Ctrl+Enter), trả lời, xóa, dấu số trên trang chiếu; ghi PPTX kiểu p:cmLst + commentAuthors (PowerPoint, LibreOffice đọc được; nhận xét kiểu mới của PowerPoint 365 được đọc và giữ nguyên nếu không sửa). Xem › Đường lưới, Đường căn, Ngăn Chọn.')
P('Chưa làm trong 4c (giữ ưu tiên): Diễn tập thời gian (P2), Video/Âm thanh (P2), Sơ đồ SmartArt (P2), đường chuyển động (P2), so sánh bản trình bày (P3); in và xuất PDF thật, tài liệu phát tay chuyển sang Đợt 4d (dùng chung ba ứng dụng).')

H1('7. P.Office Center và dịch vụ dùng chung')
BL([
 'Trang chủ khởi chạy Writer, Sheet, Slide; tạo nhanh tài liệu mới; mở tệp bằng kéo thả.',
 'Tài liệu gần đây: ghim, yêu thích; xóa từng mục khỏi danh sách (nút × hoặc menu chuột phải) và xóa toàn bộ danh sách, chỉ bỏ khỏi danh sách chứ không xóa tệp trên đĩa; danh sách được lưu lại giữa các lần mở; tìm kiếm tài liệu theo tên và nội dung (P2); quản lý mẫu.',
 'Thư viện mẫu tiếng Việt: văn bản hành chính theo thể thức Nghị định 30/2020/NĐ-CP (công văn, tờ trình, quyết định, báo cáo), biên bản, hợp đồng, bảng dự toán, bảng lương, kế hoạch, mẫu trình chiếu.',
 'Thiết lập thư mục mặc định, ngôn ngữ, giao diện sáng/tối, màu nhấn, tự động lưu.',
 'Dùng chung hộp thoại mở/lưu, in ấn, xuất PDF, clipboard, kiểm tra chính tả, bộ máy biểu đồ và hình khối, thư viện biểu tượng.',
 'Tự lưu và phục hồi: bản nháp khi sự cố, danh sách tệp phục hồi khi mở lại, lịch sử phiên bản cục bộ trong một khoảng thời gian cấu hình được.',
 'Tích hợp font hệ thống: nhận diện font Windows/macOS; làm mới danh sách font; cảnh báo và thay thế có kiểm soát khi thiếu font.',
 'Cập nhật phần mềm có thông báo, cho phép tắt; không gửi dữ liệu tài liệu ra ngoài.',
])
H2('7.1. Kiểm tra chính tả tiếng Việt dùng chung (đã làm – dự thảo 3.8)')
P('Bộ kiểm tra riêng, không cần từ điển ngoài: tách âm tiết theo khoảng trắng, chuẩn hóa Unicode, tách dấu thanh rồi đối chiếu phụ âm đầu + vần với bảng vần tiếng Việt (khoảng 150 vần) và các luật chính tả: c/k/q, g/gh, ng/ngh trước i, e, ê; vần tắc (-c, -ch, -p, -t) chỉ đi với sắc hoặc nặng; không cho hai dấu thanh; dấu thanh đặt theo quy tắc mới (ưu tiên ê, ơ, â, ă, ô; nguyên âm giữa trong vần ba nguyên âm; nguyên âm thứ hai khi có âm cuối).')
P('Không báo lỗi: từ dưới 2 ký tự, số và mã, từ VIẾT HOA toàn bộ, từ viết Hoa đầu không dấu (tên riêng, tiếng nước ngoài), từ chứa f, j, w, z, từ trong từ điển người dùng (lưu tại máy, dùng chung ba ứng dụng). Gợi ý sửa: đổi dấu thanh, đổi dấu phụ (a/ă/â, o/ô/ơ, u/ư, e/ê, i/y), phụ âm hay lẫn (d/đ/gi/r, s/x, l/n, ch/tr, n/ng/nh, c/t/ch), xóa, chèn hoặc đảo một ký tự; chỉ giữ gợi ý là âm tiết hợp lệ, xếp từ thông dụng lên trước, giữ chữ hoa đầu.')
P('Giới hạn: kiểm tra theo âm tiết nên không phát hiện từ ghép sai nghĩa (“bảo chì”) hay lỗi ngữ pháp; những trường hợp này để P2 cùng từ điển từ ghép. Tiếng Anh: P2 (Hunspell).')


H2('7.2. In và xuất PDF thật từ bố cục trang (đã làm – dự thảo 3.10)')
P('Lõi in dùng chung (shell/print.ts): mỗi ứng dụng dựng danh sách trang HTML đúng khổ giấy (mm), lõi in ghép thành một tài liệu in kèm toàn bộ CSS của ứng dụng và quy tắc @page đúng kích thước, nạp vào khung ẩn rồi gọi bộ máy in của trình duyệt/WebView. Bản xem trước ở Tệp › In dựng từ chính các trang này (xem trước = bản in). Xuất PDF đi cùng đường in: hộp thoại in của hệ thống mở ra, người dùng chọn “Lưu thành PDF”; bản cài đặt mở cửa sổ in riêng rồi gọi bộ máy in của WebView và chọn PDF trong hộp thoại in hệ điều hành (3.12); từ 3.13 bản cài đặt xuất PDF một bước (hỏi nơi lưu rồi dựng tệp, không qua hộp thoại in) và in thẳng tới máy in đã chọn ở bảng In (Mục 7.8). Kiểm thử tự động dựng PDF từ tài liệu in và đối chiếu số trang, khổ giấy, nội dung.')
P('Writer: in theo đúng các trang đã chia trên màn hình (trang bìa + từng trang nội dung, kể cả đầu/chân trang, số trang, viền trang, số dòng); nhãn section, ô cắt và khung hướng dẫn không in. Sheet: chia trang theo độ rộng cột và chiều cao hàng thật (không còn ước lượng cột/hàng cố định), tôn trọng vùng in, hàng tiêu đề lặp lại, ngắt trang thủ công, cột/hàng ẩn và hàng bị lọc, co giãn (vừa 1 trang / vừa chiều rộng / vừa chiều cao), căn giữa ngang/dọc, đường lưới và tiêu đề hàng cột, ô gộp (rowspan/colspan cắt theo trang), chữ tràn sang ô trống bên phải, biểu đồ và ảnh nổi đúng vị trí; đầu/chân trang hiểu mã &[Page] &[Pages] &[Tab] &[Date] &[Time] &[File] và mã Excel &P &N &A &D &T &F, chia ba vùng &L &C &R; in nhóm trang tính đang chọn hoặc cả sổ, trang tính có khổ khác được co vào khổ trang đầu. Slide: Trang chiếu toàn trang (A4 ngang, tỷ lệ thật), Trang ghi chú (ảnh trang chiếu + ghi chú người nói), Dàn ý, Tài liệu phát tay 1/2/3 (có dòng kẻ)/4/6/9 trang một tờ; tùy chọn đóng khung trang chiếu và in cả trang ẩn; đầu trang ghi ngày và tên bài, chân trang số tờ.')
P('Chưa làm (để Đợt 6/P2): in phạm vi trang tùy chỉnh và nhiều trang một tờ ở Writer (dùng tùy chọn của hộp thoại in hệ thống), dấu trang PDF theo đề mục, PDF/A.')
H2('7.3. Bộ máy biểu đồ dùng chung và ghi vào tệp (đã làm – dự thảo 3.10)')
P('Mô-đun ooxml/chart-xml.ts dùng chung cho ba ứng dụng: ghi ChartSpec của P.Office thành phần biểu đồ DrawingML (c:chartSpace: cột, cột chồng, thanh, đường, vùng, phân tán, tròn, vành khuyên; tiêu đề, chú giải, nhãn, lưới, bảng màu) và đọc ngược lại. Sheet: biểu đồ chèn từ vùng chọn ghi vào XLSX kèm công thức vùng nguồn (strRef/numRef có bộ đệm) nên Excel/LibreOffice liên kết số liệu và tính lại được; biểu đồ trong tệp Excel mở ra là biểu đồ P.Office sửa được (bấm đúp), số liệu lấy lại từ ô nguồn khi tệp không có bộ đệm (openpyxl); chưa sửa thì giữ nguyên phần biểu đồ và neo gốc khi lưu lại (kể cả khi chỉ di chuyển), sửa số liệu/loại thì ghi phần mới và bỏ phần cũ; nội dung ô liên kết thay đổi thì bỏ liên kết. Writer: biểu đồ P.Office ghi thành phần chart trong DOCX (trước đây chỉ ghi chữ “[Biểu đồ]”), biểu đồ Word mở ra sửa được, không sửa thì giữ XML gốc. Slide đã có từ 3.9. Chưa làm: biểu đồ kết hợp, trục phụ, kiểu biểu đồ 3D (đọc về dạng 2D tương ứng).')
H2('7.4. Mẫu văn bản hành chính theo Nghị định 30/2020 (đã làm – dự thảo 3.10)')
P('8 mẫu: Công văn, Tờ trình, Báo cáo, Biên bản, Quyết định, Thông báo, Kế hoạch, Giấy mời. Thể thức: Quốc hiệu – Tiêu ngữ, tên cơ quan chủ quản và cơ quan ban hành, số/ký hiệu, địa danh – ngày tháng, tên loại – trích yếu (công văn: trích yếu dưới số/ký hiệu), nội dung có căn cứ, điều khoản, kết thúc “./.”, chức vụ – chữ ký – họ tên, nơi nhận; phông Times New Roman 13–14, lề trên/dưới 20 mm, trái 30 mm, phải 15 mm, số trang ở đầu trang giữa. Mở từ Center › Mẫu tiếng Việt hoặc Tệp › Mới trong Writer; tài liệu mới không có trang bìa, tên tệp theo mẫu (Cong_van_1.docx…). Ghi DOCX giữ đúng lề và bố cục (bảng không viền cho khối thể thức), mở lại trong Word/LibreOffice đúng. Nội dung mẫu là khung gợi ý để sửa; P2: mẫu theo đơn vị (điền sẵn tên cơ quan, chữ ký số), mẫu bảng tính và trình chiếu có dữ liệu mẫu.')
H2('7.5. Tự lưu phục hồi sau sự cố (đã làm – dự thảo 3.10)')
P('Khác với Tự lưu (AutoSave ghi đè lên tệp đã lưu), Tự lưu phục hồi chụp tài liệu đang có thay đổi chưa lưu (dạng DOCX/XLSX/PPTX) vào kho cục bộ IndexedDB mỗi 20 giây, kèm mã phiên làm việc; mỗi phiên phát nhịp tim định kỳ. Khi mở lại P.Office, bản chụp của các phiên không còn nhịp tim (đóng đột ngột, mất điện, trình duyệt/ứng dụng sập) hiện ở Center › Phục hồi tài liệu với tên tệp, giờ chụp, nút Mở (mở như tệp vừa đọc, giữ nguyên phần chưa hỗ trợ) và Bỏ. Lưu thành công thì xóa bản chụp; bản chụp quá 30 ngày tự dọn. Dùng chung ba ứng dụng qua một hook (shell/recovery.ts). Chưa làm (P2): lịch sử phiên bản cục bộ nhiều mốc, phục hồi theo từng mốc thời gian.')

H2('7.6. Kiểm thử toàn bộ – kết quả Đợt 5 (đã làm – dự thảo 3.11)')
P('Đợt 5 không thêm chức năng mới mà kiểm chứng toàn bộ phạm vi bản 1.0 bằng ba bộ kiểm thử tự động chạy cùng `npm test`, và sửa ngay các lỗi phát hiện được.')
P('Duyệt lệnh tự động (tests/e2e/sweep.spec.cjs): với mỗi ứng dụng mở tệp mẫu thật, kịch bản lần lượt bấm từng nút trên từng tab Ribbon (nút lớn, nút nhỏ, nút tách, thư viện, nút mở hộp thoại), mở từng menu thả xuống và bấm từng mục, rồi bấm chuột phải lên đoạn văn/ô bảng/ảnh (Writer), ô/thẻ trang tính/tiêu đề cột (Sheet), hình thu nhỏ/vùng trang chiếu (Slide) và bấm từng mục menu. Sau mỗi lệnh kịch bản đóng hộp thoại/menu bằng Esc và ghi nhận: thông báo “sẽ có trong bản dựng sau”, hộp thoại hoặc menu không đóng được, lỗi JavaScript, nút không bấm được. Kết quả: 1.686 lượt bấm (Writer 812, Sheet 594, Slide 280), 0 lỗi, 0 kẹt; 27 lệnh còn báo “bản dựng sau” đều có nhãn (P2)/(P3) hoặc cần bản cài đặt (chụp màn hình) – đúng phạm vi đã chốt. Báo cáo: tests/out/e2e/sweep-report.md.')
P('Bộ tệp tương thích (tests/fixtures/compat, 42 tệp): 12 XLSX (kiểu dữ liệu, định dạng, nhiều trang tính có ẩn/rất ẩn, bảng và lọc, định dạng có điều kiện và kiểm tra dữ liệu, biểu đồ, ảnh/ghi chú/liên kết, 2.000 dòng công thức, thiết lập in, bảo vệ và nhóm, tiếng Việt/100 cột, trang trống và dữ liệu xa gốc), 10 DOCX (định dạng cơ bản, bảng gộp ô và lồng nhau, ảnh và chú thích, nhiều section dọc/ngang/hai cột với đầu chân trang, mục lục và liên kết, kiểu và đánh số nhiều cấp, 60 trang, công văn NĐ 30, nhận xét và hộp văn bản, theo dõi thay đổi), 8 PPTX (bố cục chuẩn, hình khối và nhóm, ảnh, bảng và biểu đồ, ghi chú và trang ẩn, 4:3 60 trang, tiếng Việt và liên kết, sơ đồ bằng hình nối) và 12 tệp trong số đó được LibreOffice lưu lại (hương vị LibreOffice). Với mỗi tệp: P.Office đọc → ghi → đọc lại; tệp ghi ra được openpyxl/python-docx/python-pptx mở và so sánh với tệp gốc (giá trị và công thức từng ô, gộp ô, ẩn hàng/cột, bảng, định dạng có điều kiện, kiểm tra dữ liệu, bảo vệ, vùng in; đoạn văn, bảng, ảnh, section, nhận xét, đầu trang; chữ, ảnh, biểu đồ, bảng, ghi chú, trang ẩn, kích thước trang chiếu) rồi LibreOffice chuyển sang PDF. Kết quả 42/42 sau khi sửa 7 lỗi: trạng thái rất ẩn của trang tính bị hạ thành ẩn; ô chữ trông như số (“0123”, “TRUE”) bị đổi thành số/logic khi ghi; số có định dạng @ bị đổi thành chữ; mọi trang tính bị ghi thêm hàng tiêu đề in $1:$1; section cuối không có đầu trang riêng bị tạo đầu trang mới; kích thước trang chiếu 13,333 inch bị làm tròn lệch 172 EMU; khi lưu lại tệp do LibreOffice tạo, khai báo xmlns của phần giữ nguyên bị bỏ làm XML không hợp lệ. Lưu ý: chưa có tệp do Excel/Word/PowerPoint hoặc Google tạo thật (môi trường kiểm thử không có); bộ này cần bổ sung tệp thật của người dùng khi chạy thử Đợt 6.')
P('Hiệu năng (tests/e2e/perf.spec.cjs, Chromium headless, máy 4 nhân không GPU; Mục 9 là mục tiêu trên cấu hình tham chiếu):')
T(['Phép đo','Kết quả','Mục tiêu Mục 9'],[
 ['Mở sample1.docx / .xlsx / .pptx','0,44 / 0,32 / 0,15 giây','≤ 2 giây'],
 ['Văn bản 100 trang: hiện trang đầu / chia trang xong','0,15 / 1,0 giây','mở được, không khóa giao diện'],
 ['Gõ phím ở cuối văn bản 100 trang (gồm chia trang lại)','0,13 giây trung vị, 0,33 giây tối đa (trước Đợt 5: ~10 giây)','không trễ nhận thấy'],
 ['Bảng 100.000 ô (1.000 × 100, 10.000 công thức): mở / cuộn tới hàng 1000 / sửa ô có công thức phụ thuộc / lưu','0,30 / 0,29 / 1,0 / 2,9 giây','mở được; lưu không khóa giao diện'],
 ['Bài 100 trang chiếu: mở / chuyển tới trang 100','0,13 / 0,03 giây','mở được'],
 ['Chuyển tab Ribbon (trung vị) Writer / Sheet / Slide','34 / 38 / 35 ms','≤ 100 ms'],
],[3600,3600,2592])
P('Việc sửa lớn nhất của Đợt 5 là thuật toán chia trang Writer (writer/layout.ts): bản cũ chèn từng khoảng trống rồi đo lại ngay, mỗi lần đo buộc trình duyệt bố cục lại toàn bộ tài liệu nên với 100 trang mất ~10 giây cho mỗi lần gõ. Bản mới chia ba pha: đo một lượt và lập kế hoạch bằng tọa độ ảo (tọa độ đo cộng tổng độ dời đã lên kế hoạch phía trên), ghi toàn bộ khoảng trống/độ đẩy một lượt, rồi đo lại một lượt và hiệu chỉnh sai số dưới điểm ảnh cộng dồn theo thứ tự. Kết quả chia trang giống hệt bản cũ (kịch bản writer-pagination vẫn đạt: không dòng nào nằm trong lề dưới) nhưng nhanh hơn ~80 lần. Việc còn để sau (P2): sửa ô trên sổ 100.000 ô còn mất ~1,0 giây (đã dùng lại bộ định dạng số Intl.NumberFormat, giảm từ 1,7 giây; phần còn lại là vẽ lại ~2.400 ô đang hiện – sẽ ghi nhớ theo hàng và làm đồ thị phụ thuộc công thức), gõ phím trên 100 trang có thể giảm tiếp bằng chia trang tăng dần từ đoạn thay đổi.')
P('Bổ sung lệnh P1 trong Đợt 5: Writer Xem › Cửa sổ mới (mở cửa sổ thứ hai của cùng tài liệu, đồng bộ hai chiều qua BroadcastChannel, chờ mất tiêu điểm mới áp dụng để không mất con trỏ) và Chia đôi (ngăn thứ hai của cùng tài liệu ngay dưới ngăn chính, cuộn độc lập); Slide có menu chuột phải trên hình thu nhỏ (cắt, sao chép, dán, trang mới, nhân bản, xóa, thêm phần, ẩn/hiện) và trên vùng trang chiếu (sắp xếp lớp, ẩn/hiện/xóa hình, lưới, đường căn); nút + trên thanh tab tệp có Mở tệp… thật.')

H2('7.7. Đóng gói máy tính và bàn giao – Đợt 6 (đã làm – dự thảo 3.12)')
P('Vỏ ứng dụng (ui/src-tauri, Rust + Tauri 2.13): một tiến trình gốc nhỏ mở cửa sổ WebView của hệ điều hành (WebKit trên macOS, WebView2 trên Windows, WebKitGTK trên Linux) nạp đúng bản giao diện đã kiểm thử ở Đợt 5; không có máy chủ, không cần mạng. Lớp tệp dùng chung (files.ts) nhận ra môi trường cài đặt và chuyển sang hộp thoại mở/lưu của hệ điều hành, đọc/ghi thẳng tệp theo đường dẫn (plugin dialog + fs), nên Lưu ghi đè đúng tệp đang mở và Gần đây mở lại được theo đường dẫn thật. Mô-đun shell/desktop.ts gom mọi điểm nối với vỏ: mở cửa sổ mới (thay window.open), đặt tiêu đề cửa sổ, nhận tệp từ hệ điều hành, menu, in, chụp màn hình.')
BL([
 'Liên kết đuôi tệp: gói cài đăng ký .docx, .xlsx, .pptx cho P.Office (vai trò Editor; Finder/Explorer vẫn cho chọn “Mở bằng” ứng dụng khác). Bấm đúp tệp hoặc kéo tệp vào biểu tượng ứng dụng: trên Windows/Linux đường dẫn đến qua tham số dòng lệnh, trên macOS qua sự kiện Opened; vỏ giữ danh sách chờ cho đến khi giao diện sẵn sàng rồi giao cho cửa sổ đang có tiêu điểm. Giao diện mở theo tùy chọn Mục 3.7: thêm tab trong cửa sổ hiện tại hoặc mỗi tệp một cửa sổ riêng.',
 'Kéo thả: dùng sự kiện kéo thả của vỏ (có đường dẫn thật) thay cho kéo thả HTML (chỉ có nội dung), nhờ đó tệp thả vào lưu lại đúng chỗ mà không hỏi Lưu thành.',
 'Nhiều cửa sổ: “Mở trong cửa sổ riêng” ở thanh tab, Cửa sổ mới của Sheet/Writer và tách tab đều tạo cửa sổ hệ điều hành thật (WebviewWindow) cùng địa chỉ #ung_dung:Ten_tep như bản web; đồng bộ hai chiều qua BroadcastChannel giữ nguyên vì các cửa sổ cùng một tiến trình. Mở tệp thứ hai từ Explorer khi ứng dụng đang chạy tạo thêm cửa sổ của tiến trình mới (giống phần mềm sửa PDF).',
 'Menu ứng dụng tiếng Việt (Tệp, Sửa, Xem, Cửa sổ, Trợ giúp) do vỏ dựng: Mới (Writer/Sheet/Slide), Mở…, Lưu, Lưu thành…, In…, Đóng cửa sổ, Thoát; Hoàn tác/Làm lại/Cắt/Sao chép/Dán/Chọn tất cả là mục chuẩn của hệ điều hành để làm việc được với WebView; Phóng to/Thu nhỏ/Cỡ thật và Toàn màn hình; Hướng dẫn sử dụng, Phím tắt (mở trang tài liệu trên GitHub), Giới thiệu. Mục menu gửi lệnh về giao diện, giao diện thực hiện như phím tắt tương ứng (Ctrl/Cmd+N/O/S/Shift+S/P), nên hành vi giống hệt bản web đã kiểm thử.',
 'Đóng cửa sổ: vỏ hỏi “có thay đổi chưa lưu” bằng hộp thoại hệ điều hành trước khi đóng, thay cho beforeunload của trình duyệt (WebView không hỗ trợ).',
 'In và xuất PDF: ở bản cài đặt tài liệu in được mở trong cửa sổ in riêng (thanh công cụ In lại/Đóng) rồi gọi bộ máy in của WebView; hộp thoại in của hệ điều hành có sẵn Lưu thành PDF (macOS), Microsoft Print to PDF (Windows), In ra tệp (Linux). Bản 1.0.0 chưa có in-ra-PDF không hộp thoại vì Tauri 2 không cung cấp API chung cho ba nền tảng; dự thảo 3.13 đã làm bằng API in riêng của WebView trên từng hệ điều hành, kèm in thẳng tới máy in đã chọn (Mục 7.8).',
 'Chụp màn hình (Writer › Chèn › Chụp màn hình): lệnh Rust dùng thư viện xcap chụp màn hình chính rồi chèn ảnh PNG vào văn bản; trên macOS hệ thống hỏi quyền Ghi màn hình lần đầu; Linux chưa hỗ trợ (báo rõ, không lỗi).',
 'Tự lưu và phục hồi, Gần đây, từ điển riêng, tùy chọn giao diện dùng IndexedDB/localStorage của WebView như bản web, nằm trong thư mục dữ liệu ứng dụng của người dùng.',
])
P('Quy trình dựng gói (.github/workflows/release.yml, tauri-action): khi đẩy nhãn v* hoặc chạy tay, GitHub Actions dựng song song trên macOS (universal Apple Silicon + Intel, .dmg và .app), Windows (.msi WiX và .exe NSIS) và Ubuntu 22.04 (.AppImage và .deb), chạy kiểm tra TypeScript và bản dựng giao diện trước, rồi tải các gói lên GitHub Release (bản phát hành trước – pre-release) để người dùng tải về chạy thử. Workflow build.yml hiện có vẫn chạy toàn bộ kiểm thử đơn vị và Playwright mỗi lần đẩy mã. Kiểm chứng trên máy làm việc (Linux, màn hình ảo): dựng được .deb (2,4 MB) và .AppImage (77 MB); mở tệp tên tiếng Việt truyền từ dòng lệnh, sửa rồi Ctrl+S ghi đè đúng tệp (python-docx đọc lại thấy chữ mới, không còn tệp tạm); menu Cửa sổ › Cửa sổ mới mở cửa sổ hệ điều hành thứ hai; In mở cửa sổ in và hộp thoại in GTK, In ra tệp cho PDF A4 đúng 3/3 trang (lỗi thêm trang trắng sau mỗi trang do WebKit làm tròn mm → px đã sửa bằng cách bớt 1 mm chiều cao trang khi in); Đóng cửa sổ khi còn thay đổi chưa lưu hiện hộp thoại hệ điều hành, Quay lại giữ cửa sổ, Đóng không lưu thoát ứng dụng. Mã Rust kiểm tra biên dịch được cho Windows (cargo check); macOS kiểm chứng qua kết quả workflow. Giới hạn đã biết: WebKit (macOS, Linux) in mọi trang theo một hướng giấy chọn trong hộp thoại in, tài liệu có trang ngang xen trang dọc nên in từ Windows hoặc chọn Hướng ngang khi in riêng phần đó.')
P('Chữ ký số: gói chạy thử chưa ký bằng chứng chỉ nhà phát triển. macOS: ứng dụng được ký tạm (ad-hoc) để chạy được trên Apple Silicon nhưng Gatekeeper vẫn cảnh báo “không xác minh được nhà phát triển” – mở bằng Cài đặt hệ thống › Quyền riêng tư & Bảo mật › Vẫn mở (Open Anyway), hoặc chạy lệnh xattr -cr trên tệp ứng dụng; Windows SmartScreen cảnh báo “ứng dụng không nhận dạng” – chọn Thông tin thêm › Vẫn chạy. Khi chốt bản cuối sẽ ký và công chứng (Apple notarization, chứng chỉ ký mã Windows) cùng lúc với cấp phép bản quyền.')
P('Tài liệu bàn giao: docs/HUONG_DAN_SU_DUNG.md (cài đặt từng hệ điều hành, mở/lưu tệp, ba ứng dụng theo tab Ribbon, in và xuất PDF, tự lưu và phục hồi, mở nhiều tệp, xử lý sự cố) và bảng phím tắt đầy đủ của ba ứng dụng; cả hai mở được từ menu Trợ giúp. Số bản 1.0.0 (gói chạy thử); cấp phép bản quyền, ký số và kênh cập nhật tự động làm khi chốt bản cuối theo quyết định 15/12/2026.')

H2('7.8. Sửa lỗi và bổ sung sau chạy thử bản 1.0.0 (dự thảo 3.13)')
P('Người dùng chạy thử bản 1.0.0 trên macOS với hồ sơ thật (trang bìa và thuyết minh báo cáo kinh tế – kỹ thuật soạn bằng Word) và báo năm điểm khác Word. Nguyên tắc sửa: mở tệp Word phải ra đúng bố cục như Word (viền, vị trí từng dòng), các công cụ hiển thị (lưới, ranh giới, nhận xét) hành xử như Word; giá trị trong tệp không đổi khi lưu lại.')
P('Đợt 1 – mở tệp Word thật ra đúng bố cục như Word.')
BL([
 'Viền trang (w:pgBorders): đọc bốn cạnh với mọi kiểu đường của Word (đơn, đôi, ba, đậm–mảnh, mảnh–đậm, chấm, gạch, sóng, nổi/chìm 3-D) và viền họa tiết (w:val dạng art như basicWideInline, basicThinLines, basicBlackDots… ánh xạ về kiểu đường gần nhất để vẽ); độ dày w:sz (1/8 pt với đường, pt với họa tiết), màu, khoảng cách w:space đo từ chữ (mặc định) hoặc từ mép giấy (w:offsetFrom="page"), phạm vi áp dụng w:display (mọi trang, chỉ trang đầu, trừ trang đầu), w:shadow. Hiển thị bằng khung viền trang sẵn có (Thiết kế › Viền trang). Khi lưu: nếu không sửa viền thì ghi lại nguyên văn khối gốc (giữ đúng mã họa tiết), nếu sửa thì ghi kiểu mới.',
 'Giãn dòng khớp Word: “dòng đơn” của Word bằng chiều cao tự nhiên của phông (khoảng trên + khoảng dưới + khoảng cách dòng của phông), không bằng cỡ chữ: Times New Roman và Arial ≈ 1,15 lần cỡ chữ, Calibri ≈ 1,22, Cambria ≈ 1,17. Bản 1.0.0 coi “đơn” = 1,0 lần cỡ chữ nên mỗi dòng thấp hơn Word ~13%, trang bìa nhiều dòng trống bị dồn lên (“HÀ NỘI, NĂM 2026” cao hơn bản gốc ~90 px). Sửa: giãn dòng bội số N/240 hiển thị bằng N/240 × hệ số phông của tài liệu; khi lưu chia ngược lại nên giá trị trong tệp giữ nguyên; tài liệu tạo mới trong P.Office cũng lưu theo cách này nên mở bằng Word thấy đúng như trong P.Office.',
 'Đường lưới (Xem › Đường lưới): chế độ “Theo dòng chữ” kẻ một đường ngay dưới từng dòng chữ thật của văn bản (đo từ bố cục, theo cả khoảng cách đoạn), phần trống còn lại của trang kẻ tiếp theo chiều cao dòng chuẩn; bản 1.0.0 kẻ đều theo một khoảng cố định nên lệch dòng. Các chế độ 5 mm, 1 cm và lưới ô vuông giữ nguyên.',
 'Ranh giới văn bản (Xem › Ranh giới văn bản): vẽ khung chấm bao vùng soạn thảo của từng trang (theo lề trang, cả trang bìa) và vùng đầu trang/chân trang như Word; tùy chọn phụ “Khung từng đoạn văn” cho kiểu Word 2013 trở đi. Mặc định bật và ghi nhớ lựa chọn; không in ra.',
 'Ngăn Nhận xét theo chế độ Hiển thị đánh dấu (Xem lại › Theo dõi) như Word: Tất cả đánh dấu – hiện ngăn Nhận xét đầy đủ; Đánh dấu đơn giản – ẩn ngăn, lề phải trang hiện biểu tượng nhận xét cạnh dòng có nhận xét, bấm biểu tượng hoặc nút Hiện nhận xét để mở ngăn; Không đánh dấu và Bản gốc – ẩn ngăn và tô sáng nhận xét. Hiện đánh dấu › Nhận xét tắt cũng ẩn ngăn.',
 'Kiểm thử bổ sung: tệp mẫu có viền họa tiết và viền đôi (đọc–ghi–đọc lại giữ nguyên), giãn dòng 240/360/276 khứ hồi không đổi, đối chiếu vị trí dòng trang bìa thật với LibreOffice (sai lệch dưới 1 dòng), lưới trùng dòng chữ, ngăn Nhận xét theo bốn chế độ đánh dấu.',
])
P('Đợt 2 – Writer soạn thảo như Word (góp ý 16/12, sáng). Nguyên tắc người dùng đặt ra: TÍNH NĂNG tương đương Word nhưng TRÌNH BÀY đơn giản, dễ hiểu hơn Word; mọi mục menu có biểu tượng minh họa trước chữ, nét vẽ mảnh; tên lệnh nói rõ lệnh tác động lên đối tượng nào.')
BL([
 'Chép định dạng: chép được mọi định dạng như Word – chữ (phông, cỡ, màu, đậm/nghiêng, tô sáng), đoạn (căn lề, thụt lề, giãn dòng, khoảng cách đoạn, tab), Kiểu, đánh số/đề mục, định dạng ô bảng và ảnh. Bấm một lần: chép cho một lần áp dụng; bấm đúp: chép hàng loạt – bôi đen hoặc bấm vào đâu áp dụng ngay chỗ đó. Tắt bằng bấm lại nút, phím Esc hoặc phím bất kỳ; thanh trạng thái báo đang chép.',
 'Đánh số đề mục tự động 9 cấp: mỗi cấp chọn kiểu số (1, I, A, a, i, 01…) và mẫu hiển thị tùy ý (I.1.1, 1.1.1, A.1.1, Chương 1, Điều 1…), số tự sinh và liên tục, đổi kiểu là cập nhật cả tài liệu. Dấu đầu dòng và đánh số danh sách cho chọn ký hiệu bất kỳ (+, -, *, •, ✓, ➢…) theo từng cấp.',
 'Kiểu (Style): thêm, sửa, xóa, đổi tên, tạo từ đoạn đang chọn; một hộp thoại có thẻ rõ ràng (Phông, Đoạn, Thụt lề và giãn cách, Tab, Đánh số) và xem trước ngay; kiểu đoạn, kiểu ký tự, kiểu liên kết như Word; Heading 1–9 tạo thêm khi cần, sửa định dạng tùy ý; lưu vào tài liệu hoặc làm mặc định cho tài liệu mới; đọc/ghi styles.xml của DOCX.',
 'Mục lục: “Hiện đến cấp” chọn tự do từ 1 đến số cấp đề mục có trong tài liệu (tối đa 9).',
 'Bảng: nút chọn cả bảng (mũi tên bốn hướng nằm giữa ô vuông), rê lên mép trên cột/mép trái hàng để chọn cả cột/hàng (không còn chọn nhầm cả bảng), dấu + ở đầu đường kẻ dọc để chèn cột như chèn hàng, chuột phải có Chèn cột trái/phải.',
 'Khác: tắt/bật kiểm tra chính tả khi gõ; đổi tên người nhận xét (một nhận xét, hàng loạt theo tên, toàn bộ); Bố cục nhiều cột không để chữ trang này chồng lên trang khác; đóng tệp chưa lưu hỏi Lưu / Không lưu / Hủy bằng hộp thoại trong ứng dụng (luôn bấm được); Tệp › Mới tạo trang trắng (mẫu chọn riêng ở mục Mẫu); Ribbon ở chế độ ẩn tự thu lại sau khi chọn lệnh; Thông tin tệp chi tiết, sửa và xóa được từng thuộc tính; đổi “Lưu thành” thành “Lưu thành tệp mới”; biểu tượng góc nhóm vẽ lại rõ nét.',
 'Biểu tượng và tên lệnh: mọi menu thả xuống của Writer có biểu tượng trước chữ (menu Viền như Word: trên, dưới, trái, phải, tất cả, ngoài, trong…; Bố cục; Sắp xếp; Tham chiếu; Xem lại); hộp thoại có hình mẫu; nét biểu tượng mảnh (lucide 1,25–1,6; hình tự vẽ ≤ 0,8); nhóm Sắp xếp đổi tên “Vị trí ảnh, hình”, “Chữ bao quanh ảnh”, “Đưa ảnh lên trên/xuống dưới”, “Danh sách ảnh, hình”, “Căn ảnh, hình”, “Nhóm ảnh, hình”, “Xoay, lật ảnh”.',
])
P('Đợt 3 – đầu/chân trang, số trang và in hai mặt như Word.')
BL([
 'Đầu/chân trang theo section: “Liên kết với trước” cho toàn bộ, riêng đầu trang, riêng chân trang hoặc từng ô; Section trước/sau; Trang đầu khác và Trang chẵn lẻ khác theo section; số trang tiếp nối hoặc bắt đầu lại, kiểu số riêng từng section (1, i, I, a, A). Đọc/ghi DOCX theo từng w:sectPr, giữ nguyên phần gốc của section không sửa.',
 'Vị trí số trang tùy chỉnh để in hai mặt và đóng quyển: đầu trang, chân trang hoặc cạnh bên (trang ngang); trái/giữa/phải hoặc trong/ngoài theo trang chẵn lẻ; cách mép giấy tính bằng mm (tránh bị lẹm khi đóng quyển); mẫu chữ và cỡ chữ. Ghi DOCX bằng khung số trang (framePr) hoặc hộp văn bản xoay, mở lại được.',
 'Thiết kế đầu/chân trang tự do: chữ định dạng, nhiều dòng, ảnh/logo, đường kẻ hoặc dải màu; Lưu thành mẫu và mục Mẫu của tôi. Ghi DOCX: ô nhiều dòng/có ảnh thành bảng ba cột không viền.',
 'In hai mặt ngay trong bảng In (trước đây chỉ có ở hộp thoại in của hệ điều hành): lật cạnh dài, lật cạnh ngắn, in tay (lượt mặt trước, hỏi lật giấy, lượt mặt sau). Trang đánh số 1 luôn là mặt trước của một tờ mới: có trang bìa thì tự chèn trang trắng sau bìa; lề trong/ngoài và đầu/chân trang đổi theo trang chẵn lẻ. Kèm phạm vi trang (1-3, 5, p2s3, s4, lẻ, chẵn), số bản theo bộ, 1/2/4/6/9/16 trang mỗi tờ; xem trước theo tờ.',
 'Tách tab tệp ra cửa sổ riêng mang theo cả nội dung chưa lưu và đường dẫn tệp (trước đây cửa sổ mới trống và cửa sổ cũ bị che hộp thoại hỏi lưu, trông như treo).',
])
P('Đợt 4 – phím tắt, Sheet, máy in, phông chữ, chọn nhiều vùng.')
BL([
 'Phím tắt: mọi phím tắt ghi trên Ribbon và menu chạy được ở cả Writer, Sheet, Slide; trên macOS Ctrl = ⌘ và hiển thị ⌘ ⌥ ⇧; lệnh chạy ngay trong sự kiện phím (Ctrl+B rồi gõ ngay thì chữ đã đậm). Nút tách trên Ribbon: mũi tên thả xuống nằm trong khung nút.',
 'Sheet: kéo độ rộng cột mượt (ô co giãn theo chuột, vùng chọn không nhảy, không bôi đen chữ kiểu trình duyệt); bấm đúp đường chia cột/hàng tự vừa khít nội dung như Excel – với vùng chọn hoặc cả trang tính thì mọi cột/hàng đã chọn cùng tự vừa, đo chữ thật theo phông/cỡ/đậm; Ctrl (⌘) + bấm/kéo chọn nhiều vùng rời nhau, định dạng – viền – xóa – thống kê áp cho tất cả; Chép định dạng như Word (một lần/hàng loạt, cả cột/hàng, ô gộp, độ rộng cột, chiều cao hàng; Esc, phím bất kỳ hoặc bấm lại để dừng).',
 'Sheet – hiển thị: viền trên/trái không bị đường lưới ô kề che; tab trang tính đang mở nền màu Sheet chữ đậm trắng, Màu tab tô kín cả tab; nhóm Số có nút phân cách hàng nghìn (biểu tượng “,000”) bật/tắt và menu 1.000 / 1.000,00 / 1.000,0 / triệu, menu tiền tệ ₫ $ € ¥ £; đổi định dạng số thì cột tự giãn nếu số dài hơn; biểu tượng Gộp & căn giữa vẽ lại (hàng giữa gộp, mũi tên hai chiều).',
 'Máy in của máy tính: bảng In liệt kê máy in đã cài (macOS/Linux qua CUPS, Windows qua danh sách máy in), mặc định chọn máy in mặc định như Word, bấm In là gửi thẳng tới máy in đó kèm chế độ hai mặt (không mở hộp thoại); vẫn có lựa chọn “Hộp thoại in của hệ thống…” cho tùy chọn riêng của máy in.',
 'Xuất PDF một bước (sửa lỗi “xuất PDF treo, hiện bảng không tắt được”): hỏi nơi lưu rồi dựng PDF từ chính bố cục trang (macOS NSPrintOperation lưu ra tệp, Windows WebView2 PrintToPdf, Linux WebKitGTK in ra tệp), đúng khổ giấy, lề 0; cửa sổ in tự đóng khi xong; lỗi hoặc WebView quá cũ thì cửa sổ in ở lại với nút “In…” dùng hộp thoại của hệ điều hành; đóng cửa sổ giữa chừng là hủy. Số bản chỉ áp dụng khi in ra giấy. Đã chạy thử bản cài đặt Linux: tài liệu mẫu ra PDF A4 đúng 4/4 trang, có viền trang và đầu/chân trang.',
 'Phông chữ như Word: ô chọn phông của Writer, Sheet, Slide (Ribbon, hộp thoại Phông, Kiểu, Mục lục, Hình mờ, Định dạng ô, phông chủ đề) liệt kê mọi phông đã cài trên máy (macOS NSFontManager, Windows danh sách phông hệ thống, Linux fontconfig), cộng thêm phông có trong tài liệu dù máy chưa cài; bản web dò các phông thông dụng.',
 'Writer chọn nhiều vùng như Word: giữ Ctrl (⌘ trên macOS) rồi bôi đen thêm; các vùng trước vẫn tô màu chọn, thanh trạng thái báo số vùng; đậm, nghiêng, gạch, màu, tô sáng, phông, cỡ chữ, căn lề và áp Kiểu chạy cho mọi vùng; bấm chuột không giữ phím, gõ chữ hoặc Esc để bỏ.',
 'Chia trang: danh sách hoặc đoạn dài bắt đầu ở lề dưới trang được đẩy sang trang sau rồi vẫn chia tiếp theo dòng (trước đây có dòng lọt vào lề/khoảng giữa hai trang).',
 'Hiệu năng gõ phím: trên văn bản 100 trang có đầu/chân trang, gõ ở cuối tài liệu (gồm chia trang lại) trung vị 0,15 → 0,05 giây, tối đa 0,24 → 0,07 giây – nhanh gấp đôi bản 1.0.0, đạt mục tiêu “không trễ nhận thấy (≤ 100 ms)” của Mục 9. Nguyên nhân cũ: mã trường {DATE} ở mọi ô đầu/chân trang của mọi trang tạo lại bộ định dạng ngày ở mỗi lần vẽ; nay dùng chung một bộ.',
 'Kiểm thử bổ sung: e2e shortcuts, sheet-gopy, writer-multisel, print-native (giả lập vỏ ứng dụng), writer-sections, writer-pnpos, writer-hfdesign, print-duplex, doc-detach; Rust kiểm tra biên dịch cho macOS (aarch64), Windows (x86_64 MSVC) và Linux.',
])
P('Số bản sau đợt sửa: 1.0.1 (gói chạy thử dựng lại trên GitHub Actions cho ba hệ điều hành khi người dùng báo “build”).')
P('Sau khi dựng gói 1.0.1 (dự thảo 3.14): Sheet › Ẩn hàng trước đây chỉ làm hàng co lại khoảng 17 px chứ không ẩn (hàng bảng không co được dưới chiều cao chữ) – nay hàng ẩn được bỏ hẳn khỏi lưới như Lọc, số hàng hai bên chỗ ẩn có đường kép như Excel, phím mũi tên nhảy qua hàng ẩn, in bỏ qua hàng ẩn; Hiện hàng trả lại. Ghi/đọc XLSX vẫn là hidden="1". Đưa chuột vào tiêu đề cột hiện mũi tên đen chỉ xuống, vào số hàng hiện mũi tên chỉ sang phải như Excel (bấm để chọn cả cột/hàng). Số bản: 1.0.2.')
P('Sau gói 1.0.2: Writer – thước lệch khỏi trang khi bật Xem › Đường lưới bảng (mặc định bật): lớp hiển thị lưới bảng trùng tên với bảng chọn kích thước bảng nên vùng tài liệu bị dàn thành lưới 10 cột, trang dạt sang phải; đã đổi tên lớp. Thước và trang nay cùng rộng theo vùng cuộn và cùng căn giữa ở mọi mức thu phóng; cửa sổ hẹp hơn trang thì cuộn ngang được tới mép trái trang (trước đây trang tràn mất mép trái).')
P('Writer – bộ Kiểu và ngăn Kiểu vẽ dấu đầu dòng hoặc số của kiểu ngay trước tên kiểu (ví dụ “– Kiểu 1”, “a) Mục con”); khi bật Đánh số đề mục, Heading 1/2/3 hiện số mẫu (I., 1.1…) – nhìn là biết kiểu có gạch/số. Tạo kiểu mới từ đoạn đang chọn thì bộ Kiểu tô ngay kiểu vừa tạo.')
P('Writer – vị trí dấu/số và chữ chỉnh tự do cho mọi ký hiệu (gạch, chấm, số, chữ cái…): hộp thoại Kiểu › thẻ Đánh số có hai ô “Từ lề đến dấu” và “Từ dấu đến chữ” (cm) kèm hình minh họa; với từng đoạn, chuột phải › “Vị trí dấu và chữ…” chỉnh riêng đoạn đang chọn hoặc áp cho cả kiểu, có sẵn Cấp 1–4 (dấu lùi 0 / 0,63 / 1,27 / 1,9 cm, giữ khoảng dấu–chữ) để phân cấp dòng cha – con. Đánh số đề mục: mỗi cấp có “Từ lề đến số” và “Từ số đến chữ” (bỏ trống = một khoảng trắng như trước). Thụt lề đoạn lưu theo đúng nghĩa DOCX (lề trái = vị trí chữ, treo = khoảng dấu–chữ), hộp thoại Đoạn văn hiển thị như Word; ghi DOCX ra w:ind left/hanging và điểm dừng tab nên Word/LibreOffice mở ra đúng vị trí, đọc lại giữ nguyên.')
P('Giao diện – cửa sổ thu nhỏ: nhóm lệnh trên Ribbon giữ chiều cao cố định, thanh cuộn ngang nằm dưới nhóm nên tên nhóm không còn đè lên nút. Sheet – bấm đúp vào ô để sửa rồi bấm tiếp trong ô chỉ đặt con trỏ (bấm đúp chọn từ) như Excel, không thoát sửa; bấm sang ô khác mới lưu. Xem ngắt trang: ô giữ màu như chế độ thường (bỏ lớp nền xám), chỉ thêm khung trang xanh, đường ngắt nét đứt trong vùng in và chữ “Trang n” mờ; khung trang tính theo độ rộng cột/chiều cao hàng thật nên khớp đúng cạnh ô.')
P('Sheet – trang in như Excel: ở Xem ngắt trang, chuột phải có Chèn ngắt trang tại ô/trên hàng/bên trái cột đang bấm, Bỏ ngắt trang tại đây, Đặt lại tất cả ngắt trang, Đặt vùng in, Bỏ vùng in, Thiết lập trang in (Bố cục trang › Ngắt trang và Vùng in cũng có các lệnh này). Thiết lập trang › Trang tính: Vùng in, Hàng lặp lại ở đầu và Cột lặp lại bên trái mỗi trang (mới; ghi/đọc XLSX Print_Titles) đều có nút chọn trên trang tính – hộp thoại thu thành thanh nhỏ, bấm/kéo trên số hàng, tên cột hay ô rồi Enter để quay về; Thứ tự trang (Xuống rồi sang / Sang rồi xuống) có hình minh họa và có tác dụng thật khi in (pageOrder); Ô lỗi in thành (như hiển thị / trống / -- / #N/A).')
P('Sheet – thao tác như Excel: Ctrl/⌘ + bấm tab để chọn thêm/bỏ từng trang tính, Shift + bấm chọn liền dải (trên Mac, Ctrl + bấm vốn thành chuột phải nay vẫn chọn nhóm); tab trong nhóm có gạch chân/viền màu. Ô có màu nền (tô màu, định dạng có điều kiện) khi được chọn được phủ lớp tối để thấy rõ. Định dạng có điều kiện: màu đúng kiểu có sẵn của Excel và trùng màu ghi ra XLSX, thang 3 màu lấy trung vị làm màu vàng, thanh dữ liệu 10–90 %, Xóa quy tắc của vùng chọn xóa mọi quy tắc giao với vùng chọn. Chèn hàng/cột lấy định dạng hàng trên/cột trái (viền, màu, kiểu số, cỡ), chèn ngay dưới hàng tiêu đề bảng thì lấy định dạng hàng dữ liệu và tô lại dải màu; chèn/xóa hàng, cột làm vùng gộp ô, định dạng có điều kiện, xác thực, bảng, lọc giãn/co/dời theo. Chuột phải lên ô, số hàng, tên cột hay tab nằm ngoài vùng đang chọn thì lệnh tác động đúng chỗ vừa bấm (trước đây còn tác động lên vùng chọn cũ).')
P('Rà soát cả ba ứng dụng theo nguyên tắc “tạo được thì gỡ được” như Office: Sheet – Bỏ kiểu bảng (bỏ màu), Chuyển bảng về vùng thường, Bỏ bảng chỉ giữ dữ liệu (tab Thiết kế bảng và chuột phải › Bảng); Bỏ liên kết; Xóa ghi chú ở chuột phải; Bỏ hộp kiểm; chuột phải biểu đồ/ảnh có Sửa/Xóa. Writer – Bỏ liên kết (chuột phải lên liên kết, Chèn › Liên kết ▾); xóa chú thích cuối trang (chuột phải, hoặc xóa số chú thích trong bài thì nội dung chú thích xóa theo và các số đánh lại như Word); Xóa ngắt trang/cột/section và đường kẻ ngang bằng chuột phải; Xóa danh mục hình, bảng (Xóa mục lục không còn xóa nhầm danh mục); kiểu bảng “Lưới thường (bỏ màu)”; chèn hàng/cột bảng lấy định dạng hàng/cột hiện tại như Word. Slide – chuột phải lên một trang chiếu chưa chọn thì Xóa/Nhân bản/Cắt tác động đúng trang đó. Các mục khác đã có lệnh gỡ tương ứng (bỏ gộp ô, bỏ cố định ngăn, bỏ nhóm, tắt lọc, xóa quy tắc, hình mờ, màu trang, viền trang, số trang, đầu/chân trang, trang bìa, mục lục, nhận xét, kiểu, hiệu ứng, chuyển tiếp, phần, gỡ liên kết hình…).')

P('Góp ý sau gói 1.0.2 – đợt 2 (chỉ sửa mã, chưa dựng gói): Menu thả xuống và menu chuột phải ở cả ba ứng dụng tự đóng khi bấm ra ngoài, cuộn, đổi cửa sổ (trước đây phải nhấn Esc vì lớp vẽ lại làm mất bộ lắng nghe); bấm lại nút mở menu thì menu đóng. Sheet – Alt+Enter (Mac: Option+Enter) xuống dòng trong ô và trên thanh công thức, tự bật Xuống dòng; ô đang sửa giãn theo nội dung như Excel; thanh công thức mở rộng nhiều dòng (Ctrl+Shift+U). Phông mặc định của sổ lấy theo tệp (kiểu Normal của XLSX, ví dụ Calibri 11), cỡ 11 hiện đúng 11 pt; sổ mới dùng Arial 11.')
P('Mở tệp cũ giữ nguyên định dạng gốc (cùng một tệp mở ở Office và P.Office hiển thị như nhau): Writer không tô màu Heading theo giao diện P.Office mà dựng kiểu từ docDefaults → Normal → kiểu của tệp (màu tự động hiện đen, phông, cỡ, khoảng cách đúng tệp); mọi kiểu đoạn/ký tự đang dùng hoặc hiện trong bộ Kiểu của tệp tự nạp vào ngăn Kiểu; số trang Word chèn bằng Chèn › Số trang (nằm trong khối w:sdt) hiện ở đầu/chân trang; bảng không viền hiện lưới mờ đứt nét như Word (Xem › Đường lưới bảng), không in; Ranh giới văn bản theo từng đoạn như Word.')
P('Sheet – sổ hàng trăm nghìn công thức liên kết chéo không còn treo. Nguyên nhân: (1) danh sách Gần đây ở Center bị ghi lặp vô tận sau mỗi lần mở/lưu tệp (~5.500 lần/giây) làm cả ứng dụng chậm; (2) bộ tính công thức không nhớ kết quả – mỗi lần vẽ ô tính lại cả chuỗi phụ thuộc; (3) mỗi lần sửa một ô sao sâu cả sổ; (4) VLOOKUP/SUMIF/COUNTIF dò tuần tự; (5) so sánh chữ tạo bộ so sánh tiếng Việt mới mỗi lần. Đã làm: nhớ kết quả từng ô và từng vùng theo phiên bản sổ; đồ thị phụ thuộc ngược – sửa một ô chỉ tính lại các ô bị ảnh hưởng (như Excel), hàm biến động NOW/TODAY/RAND luôn tính lại; sao chép khi ghi (chỉ sao ô bị sửa); chỉ mục băm cho VLOOKUP/HLOOKUP/MATCH/XMATCH/XLOOKUP chính xác và SUMIF/SUMIFS/COUNTIF/COUNTIFS/AVERAGEIF(S) điều kiện “bằng”; chuỗi cộng dồn 20.000 hàng không tràn ngăn xếp (tính trước theo hàng); phép toán trên vùng theo từng phần tử như Excel (SUMPRODUCT((vùng=x)*vùng2), SUM(vùng*2), giao ngầm định). Đo trên sổ 125.000 công thức (3 trang, VLOOKUP, SUMIF, SUMPRODUCT, cộng dồn 20.000 hàng): mở 3–4 giây (trước: không mở xong sau 2 phút), sửa một ô 0,3–0,45 giây, chuyển trang 0,2–0,3 giây, Ctrl+End tính cả trang 120.000 công thức 1,5 giây (trước: 146 giây), trang Tổng hợp 50 × SUMPRODUCT 20.000 hàng 0,2–0,3 giây (trước: 174 giây). Kiểm thử hiệu năng e2e có thêm sổ này.')
P('Sheet – gõ công thức như Excel: bấm chuột vào ô/kéo vùng (hoặc dùng phím mũi tên, Shift mở rộng) để đưa tham chiếu vào công thức – chế độ Trỏ; bấm tab trang khác rồi bấm ô để lấy tham chiếu \'Tháng 2\'!E3, Enter quay về trang gốc; mỗi tham chiếu tô một màu trong ô sửa và thanh công thức, ô được tham chiếu có khung cùng màu (Range Finder); gõ chữ đầu tên hàm hiện danh sách hàm và tên vùng kèm mô tả, Tab để chọn; trong ngoặc của hàm hiện chú thích cú pháp, tham số đang nhập in đậm; thanh trạng thái báo Nhập/Sửa/Trỏ, F2 chuyển Nhập ↔ Sửa (Nhập: mũi tên kết thúc nhập và sang ô bên; Sửa: mũi tên dời con trỏ chữ). Nhập xong công thức tự viết hoa tên hàm và tham chiếu (=i9+i10 → =I9+I10); ô Chung nhận định dạng ngày/giờ, tiền tệ, phần trăm của ô tham chiếu (=I9+I10 với I9 là 14/10/2026 ra 18/12/2026, không ra 46374), hàm đếm/năm/tháng/độ dài không kế thừa.')
P('Sheet – di chuyển như Excel: Ctrl+Home về ô đầu, Ctrl+End tới ô cuối vùng đã dùng, Home về cột đầu, PageUp/PageDown một màn hình, Alt+PageUp/PageDown sang trái/phải; ô hiện hành luôn được cuộn vào tầm nhìn khi di chuyển bằng bàn phím, Đi tới, Tìm, ô Tên (bấm tiêu đề cột/hàng thì không cuộn). Mỗi trang tính nhớ vị trí cuộn và ô chọn riêng (trước đây Ctrl+End ở trang 20.000 hàng rồi sang trang 50 hàng thấy trang trắng). Sắp xếp và danh sách lọc dùng chung bộ so sánh tiếng Việt (sắp xếp 20.000 hàng không còn mất nhiều giây).')
P('Sheet – Thiết lập trang như Excel: Bố cục trang có Lề, Hướng, Khổ giấy, Vùng in, Ngắt trang, In tiêu đề dạng nút lớn có menu (Lề: Thông thường/Rộng/Hẹp + Lề tùy chỉnh…); nhóm Co giãn vừa trang (Chiều rộng, Chiều cao, Tỉ lệ); hộp thoại bốn thẻ Trang (tỉ lệ % hoặc vừa n × m trang, khổ giấy, số trang đầu), Lề (sơ đồ tô lề đang nhập, lề đầu/chân trang, căn giữa trang), Đầu trang/Chân trang (mẫu có sẵn, tùy chỉnh trái/giữa/phải có định dạng chữ, trang chẵn lẻ khác nhau, trang đầu khác), Trang tính (vùng in, hàng/cột lặp lại chọn trên trang tính, đường lưới, đen trắng, chất lượng nháp, tiêu đề hàng và cột, ghi chú, ô lỗi, thứ tự trang). Chèn › Đầu trang & Chân trang sửa ngay trên trang ở dạng xem Bố cục trang với tab ngữ cảnh. Đọc/ghi XLSX đủ các thuộc tính.')
P('Sheet – Xem ngắt trang như Excel: vùng in mặc định là vùng có dữ liệu, khung vùng in kéo được bốn cạnh; ngắt trang tự động nét đứt, thủ công nét liền; kéo ngắt tự động thành thủ công, kéo ra ngoài vùng in để bỏ; trang to hơn giấy thì tự giảm tỉ lệ; ô ngoài vùng in tô xám.')
P('Sheet – Định dạng có điều kiện như Excel: menu Quy tắc tô sáng ô (Lớn hơn, Nhỏ hơn, Nằm giữa, Bằng, Văn bản có chứa, Ngày xảy ra, Giá trị trùng lặp), Quy tắc trên/dưới (10 mục/10% đầu, cuối, trên/dưới trung bình), Thanh dữ liệu (tô chuyển sắc, tô đặc), Thang màu (12 mẫu), Bộ biểu tượng (chỉ hướng, hình, chỉ báo, xếp hạng), Quy tắc mới, Xóa quy tắc (khỏi ô đã chọn, toàn trang tính, bảng này), Quản lý quy tắc. Rê chuột lên mẫu thư viện thì vùng chọn hiện ngay kết quả; hộp thoại nhanh có giá trị gợi ý và xem trước khi gõ. Quy tắc định dạng mới/Sửa quy tắc đủ 6 kiểu với mốc thấp nhất, số, phần trăm, phân vị, công thức; Trình quản lý quy tắc sắp thứ tự ưu tiên, sửa Áp dụng cho, Dừng nếu đúng. Dán, Dán định dạng, Chép định dạng mang theo quy tắc; Xóa định dạng bỏ quy tắc của ô; bản in có định dạng có điều kiện. XLSX đọc/ghi đủ loại quy tắc (kể cả thanh dữ liệu Excel 2010+), quy tắc chưa hỗ trợ giữ nguyên.')
P('Sheet – Định dạng như bảng như Excel: thư viện đủ 60 kiểu bảng của Excel (Nhạt 21, Trung bình 28, Đậm 11) vẽ theo màu chủ đề của tệp; kiểu bảng là lớp hiển thị tính theo vị trí ô và tùy chọn (không tô màu cứng vào ô), định dạng trực tiếp của ô và định dạng có điều kiện nằm trên; một trang có nhiều bảng, mỗi bảng có tên riêng. Bấm kiểu khi đang ở ngoài bảng (hoặc Ctrl+T, Chèn › Bảng) mở hộp thoại Tạo bảng với vùng dữ liệu liền kề và tự nhận hàng tiêu đề (bỏ chọn thì chèn hàng Cột1, Cột2…); đang ở trong bảng thì đổi kiểu của bảng đó. Tab ngữ cảnh Thiết kế bảng: Tên bảng (kiểm tra hợp lệ, không trùng), Đổi kích thước bảng, Xóa trùng lặp (chọn cột, báo số giá trị đã xóa), Chuyển thành vùng dữ liệu (giữ dáng bảng thành định dạng ô), 7 tùy chọn kiểu (Hàng tiêu đề, Hàng tổng, Hàng dải màu, Cột đầu tiên, Cột cuối cùng, Cột dải màu, Nút lọc), thư viện kiểu có xem trước ngay trên bảng khi rê chuột và lệnh Xóa kiểu. Hàng tổng ghi “Tổng” và SUBTOTAL, ô hàng tổng có mũi tên chọn hàm (Trung bình, Đếm, Đếm số, Lớn nhất, Nhỏ nhất, Tổng, Độ lệch chuẩn, Phương sai). Gõ ngay dưới hoặc bên phải bảng thì bảng tự mở rộng. Tham chiếu có cấu trúc như Excel: Bang[Cột], Bang[[Cột1]:[Cột2]], Bang[#All|#Data|#Headers|#Totals], [@Cột], [@[Tên có dấu cách]]; đổi tên cột hoặc tên bảng thì công thức đổi theo. Menu chuột phải trong bảng có Chọn ▸ (dữ liệu cột, cả cột, hàng bảng, cả bảng) và Bảng ▸ (hàng tổng, hàng tiêu đề, đổi kích thước, xóa kiểu, chuyển thành vùng, bỏ bảng). XLSX đọc/ghi mọi bảng với tableStyleInfo, headerRowCount, totalsRowCount, nút lọc kèm điều kiện; sổ mới có theme1.xml. Kèm theo cách gõ như Excel: Enter sau chuỗi Tab về cột bắt đầu ở hàng dưới, Shift+Tab sang trái, Shift+Enter lên trên; đóng hộp thoại hoặc đổi tab Ribbon không làm mất tiêu điểm của trang tính (Ctrl+Z dùng được ngay). Kiểu bảng mới, kiểu PivotTable mới, Slicer để P2.')
P('Chèn và Xóa như Excel (S18, S19): nút Chèn/Xóa ở Trang đầu › Ô là nút tách – bấm phần chính thì chèn/xóa theo vùng chọn (cả hàng, cả cột, hàng của bảng, hoặc ô dịch theo hình vùng chọn), mũi tên mở menu: Chèn ô… / Xóa ô… (Ctrl++ / Ctrl+-, hộp thoại Dịch ô sang phải, xuống dưới, lên trên, sang trái, Cả hàng, Cả cột; mặc định theo hình vùng chọn), Chèn/Xóa hàng trang tính, Chèn/Xóa cột trang tính, trong bảng thêm Chèn hàng bảng phía trên/phía dưới, Chèn cột bảng bên trái/bên phải, Xóa hàng bảng, Xóa cột bảng, và Chèn/Xóa trang tính. Mọi tham chiếu của sổ tự điều chỉnh như Excel: công thức ở cùng trang và ở trang khác (Trang!A1), tên vùng, quy tắc định dạng có điều kiện, xác thực dữ liệu, vùng nguồn biểu đồ, vùng in và hàng/cột in lặp lại; chèn giữa vùng thì vùng dài thêm, xóa một phần thì vùng co lại, xóa ô được tham chiếu thì thành #REF!. Dịch một phần (chèn/xóa ô) chỉ dời các ô trong dải cột hoặc hàng của vùng chọn và chỉ đổi tham chiếu nằm trọn trong dải đó; không cho dịch cắt ngang ô gộp, bảng hoặc vùng lọc, không đẩy ô có dữ liệu ra ngoài trang tính (báo như Excel). Hàng/cột mới lấy định dạng của hàng trên/cột trái; hàng bảng mới tự điền công thức của cột tính toán, cột bảng mới có tên Cột1, Cột2…; xóa hết hàng dữ liệu thì bảng giữ một hàng trống. Menu chuột phải trong bảng có Chèn ▸ và Xóa ▸ hàng, cột của bảng; menu tiêu đề hàng/cột ghi rõ số hàng/cột sẽ chèn hoặc xóa. Ngắt trang thủ công, nhóm hàng/cột dời theo; Ctrl+Z hoàn tác cả tên vùng.')
P('Menu Định dạng như Excel (S20): Trang đầu › Ô › Định dạng chia bốn phần như Excel. Kích thước ô: Chiều cao hàng… (đơn vị điểm, 0–409), Tự vừa chiều cao hàng, Độ rộng cột… (đơn vị số ký tự, 0–255, như Excel: 8,43 = 64 điểm ảnh), Tự vừa độ rộng cột, Độ rộng mặc định… (hộp Độ rộng chuẩn cho mọi cột chưa đặt riêng) và tùy chọn riêng của P.Office Tự vừa kích thước khi kéo; khi kéo mép cột/hàng thanh trạng thái hiện số theo đơn vị Excel kèm điểm ảnh. Hiển thị: Ẩn & Hiện ▸ (Ẩn hàng Ctrl+9, Ẩn cột Ctrl+0, Ẩn trang tính, Hiện hàng Ctrl+Shift+9, Hiện cột Ctrl+Shift+0, Hiện trang tính…). Sắp xếp trang tính: Đổi tên trang tính, Di chuyển hoặc sao chép trang tính…, Màu tab ▸ (bảng màu, Không màu). Bảo vệ: Bảo vệ trang tính… / Bỏ bảo vệ trang tính…, Khóa ô (bật/tắt, có dấu kiểm theo ô hiện hành), Định dạng ô… (Ctrl+1). Bảo vệ trang tính như Excel: hộp thoại có mật khẩu (nhập lại trong cùng hộp), 15 thao tác cho phép (chọn ô đã khóa/không khóa, định dạng ô/cột/hàng, chèn cột/hàng/liên kết, xóa cột/hàng, sắp xếp, lọc tự động, PivotTable, sửa đối tượng, sửa kịch bản); ô đã khóa không vào được chế độ sửa và báo như Excel, ô bỏ khóa nhập được; lệnh không được phép làm mờ trên Ribbon; xóa hàng/cột chỉ khi ô trong đó không khóa; không cho chọn ô đã khóa thì Tab/Enter/mũi tên chỉ đi qua ô không khóa; ô Ẩn công thức không hiện công thức trên thanh công thức. Mật khẩu băm như Excel 2013 trở lên (SHA-512, muối 16 byte, lặp 100.000 lần), đọc được cả mật khẩu kiểu cũ; bật/tắt bảo vệ xóa lịch sử Hoàn tác như Excel. XLSX đọc/ghi đủ thuộc tính sheetProtection và protection locked/hidden của định dạng ô. Xem lại › Bảo vệ thêm Bảo vệ sổ làm việc (P2), Cho phép sửa vùng (P2). Menu chuột phải chuyển sang menu con thật (Dán đặc biệt, Chèn, Xóa, Lọc, Sắp xếp, Chọn, Bảng, Màu tab); thanh trạng thái chỉ báo Đang lọc khi có điều kiện lọc.')
P('Kiểu ô như Excel (S21): Trang đầu › Kiểu › Kiểu ô mở thư viện 47 kiểu dựng sẵn theo đúng nhóm của Excel – Tốt, xấu và trung tính (Bình thường, Xấu, Tốt, Trung tính); Dữ liệu và mô hình (Tính toán, Ô kiểm tra, Chú giải, Nhập liệu, Ô liên kết, Ghi chú, Kết quả, Cảnh báo); Tiêu đề và đề mục (Đề mục 1–4, Tiêu đề, Tổng); Kiểu ô theo màu chủ đề (20%, 40%, 60% và màu Nhấn 1–6, theo màu chủ đề của tệp); Định dạng số (Phân cách nghìn, Phân cách nghìn [0], Tiền tệ, Tiền tệ [0], Phần trăm) – cùng nhóm Tùy chỉnh ở đầu khi sổ có kiểu riêng. Mỗi ô mẫu hiện tên kiểu đúng định dạng của kiểu; rê chuột xem trước ngay trên vùng chọn, bấm để áp dụng; ô hiện hành đánh dấu kiểu đang dùng. Mỗi kiểu chỉ gồm một số nhóm định dạng (Số, Căn chỉnh, Phông, Viền, Tô màu, Bảo vệ): áp kiểu thì thay các nhóm đó, giữ nguyên nhóm khác như Excel. Chuột phải trên kiểu: Áp dụng, Áp dụng và xóa định dạng, Sửa kiểu… (mọi ô đang dùng kiểu đổi theo; sửa Bình thường = đổi phông mặc định của sổ), Nhân bản kiểu…, Xóa kiểu (kiểu tùy chỉnh; ô đang dùng trở về Bình thường). Hộp thoại Kiểu: tên kiểu, nút Định dạng… mở hộp Định dạng ô cho riêng kiểu, Kiểu bao gồm (theo ví dụ) có sáu hộp chọn kèm dòng mô tả; Kiểu ô mới… lấy theo ví dụ ô hiện hành, Alt+\' mở hộp Kiểu và áp luôn kiểu cho vùng chọn. Viền ô có màu từng cạnh (hiển thị, in, XLSX). XLSX ghi cellStyleXfs/cellStyles kèm builtinId để Excel hiện đúng tên kiểu theo ngôn ngữ của Excel, mỗi ô trỏ xfId tới kiểu của nó; đọc lại tên kiểu của ô và kiểu tùy chỉnh của tệp; mở tệp có sẵn thì giữ kiểu gốc, bỏ kiểu đã xóa và đánh lại chỉ số. Gộp kiểu từ sổ khác (P2). Kiểm thử: Vitest cell-styles (áp kiểu, tên trùng, XLSX đọc lại bằng openpyxl), e2e sheet-cell-styles.')
P('Tìm và chọn như Excel (S22): Trang đầu › Chỉnh sửa › Tìm & Chọn gồm Tìm… (Ctrl+F, Shift+F5), Thay thế… (Ctrl+H), Đi tới… (Ctrl+G, F5), Đi tới đặc biệt…, các lệnh chọn nhanh Công thức, Ghi chú, Định dạng có điều kiện, Hằng số, Xác thực dữ liệu, rồi Chọn đối tượng và Ngăn Chọn… (Alt+F10). Hộp Tìm và Thay thế không chặn (vẫn bấm, gõ trên trang tính; kéo tiêu đề để dời), hai thẻ Tìm/Thay thế, Tùy chọn >> mở thêm Trong (Trang tính/Sổ làm việc), Tìm theo (Theo hàng/Theo cột), Tìm trong (Công thức/Giá trị/Ghi chú; thẻ Thay thế chỉ Công thức), Khớp chữ hoa/thường, Khớp toàn bộ nội dung ô, Định dạng… cho chuỗi tìm và chuỗi thay (đặt định dạng, lấy từ ô hiện hành, xóa). Ký tự đại diện như Excel: * chuỗi bất kỳ, ? một ký tự, ~ để tìm chính dấu * ? ~. Chọn nhiều ô thì chỉ tìm trong vùng chọn; tìm theo Giá trị bỏ qua ô ẩn. Tìm tiếp quay vòng, Shift+Tìm tiếp tìm ngược; Shift+F4/Ctrl+Shift+F4 lặp lần tìm trước khi đã đóng hộp. Tìm tất cả liệt kê Trang tính, Ô, Giá trị, Công thức – bấm dòng để tới ô, Ctrl+A trong danh sách chọn mọi ô tìm thấy. Thay thế thay ô hiện hành rồi tìm tiếp; Thay tất cả báo số ô đã thay, một lần Hoàn tác; bỏ qua ô đã khóa trên trang được bảo vệ. Đi tới: danh sách tên vùng và chỗ vừa rời (F5 rồi Enter để quay lại), tham chiếu ô, vùng, cả cột C:C, cả hàng 5:5, nhiều vùng cách nhau dấu phẩy, tên trang, tên vùng, tên bảng; nút Đặc biệt…. Đi tới đặc biệt hai cột như Excel: Ghi chú, Hằng số và Công thức (lọc Số/Chữ/Logic/Lỗi), Ô trống, Vùng hiện hành, Mảng hiện hành (P2), Đối tượng, Khác biệt theo hàng/cột, Ô tiền lệ/Ô phụ thuộc (Chỉ trực tiếp/Mọi cấp), Ô cuối cùng, Chỉ ô đang hiện, Định dạng có điều kiện và Xác thực dữ liệu (Tất cả/Giống ô hiện hành); kết quả là vùng chọn rời nhiều ô, gõ rồi Ctrl+Enter để điền cả loạt. Chọn đối tượng: kéo khung chọn ảnh, biểu đồ, hình; Ctrl/Shift+bấm thêm bớt; Delete xóa cả nhóm; Esc thoát. Ngăn Chọn ở bên phải: liệt kê đối tượng theo lớp, đổi tên, ẩn/hiện từng cái hoặc tất cả, đưa lên/xuống một lớp; đối tượng ẩn không in, lưu vào XLSX (cNvPr hidden, name). Kiểm thử: Vitest find (ký tự đại diện, thay thế, thứ tự tìm, Đi tới, Đi tới đặc biệt, đối tượng ẩn trong XLSX), e2e sheet-find-select.')
P('Hộp Định dạng ô như Excel (S23): mở bằng Ctrl+1, menu chuột phải Định dạng ô…, nút mở hộp thoại ở góc nhóm Phông chữ/Căn chỉnh/Số, Định dạng số khác…, Viền ô › Thêm viền…; mở lại đúng thẻ dùng lần trước; chỉ áp phần người dùng đã đổi (ô khác định dạng vẫn giữ phần không đụng tới), một lần Hoàn tác. Sáu thẻ: Số – 12 nhóm Chung, Số (số chữ số lẻ, phân cách nghìn, 4 kiểu số âm có màu đỏ/ngoặc), Tiền tệ, Kế toán (ký hiệu và số căn hai đầu ô, số 0 hiện “-”), Ngày, Giờ, Phần trăm, Phân số, Khoa học, Văn bản, Đặc biệt (mã bưu chính, điện thoại, CCCD, mã số thuế), Tùy chỉnh (gõ mã, danh sách mã đã dùng, Xóa), có ô Mẫu xem trước theo ô hiện hành; bộ định dạng số viết lại theo đúng ngữ pháp mã Excel (đến 4 đoạn dương;âm;không;chữ, [Màu], [điều kiện], [h]:mm, SA/CH, phân số # ?/?, khoa học, dấu * lấp đầy, _ chừa chỗ, chia nghìn bằng dấu phẩy cuối). Căn chỉnh – ngang (Chung, Trái + thụt lề, Giữa, Phải, Lấp đầy, Căn đều, Căn giữa qua vùng chọn, Phân bố), dọc (Trên, Giữa, Dưới, Căn đều, Phân bố), xuống dòng/co cho vừa/gộp ô, hướng văn bản, hướng chữ bằng vòng kéo hoặc số độ −90…90 và chữ dọc. Phông – phông, kiểu, cỡ, gạch chân (đơn, kép, kế toán), màu, gạch ngang, chỉ số trên/dưới, Phông thường, xem trước. Viền – 13 kiểu đường của Excel + màu, nút Có sẵn (Không/Viền ngoài/Bên trong), 8 nút cạnh và đường chéo, bấm thẳng lên sơ đồ để bật/tắt cạnh. Tô màu – màu nền, Màu khác…, màu mẫu + 17 kiểu mẫu hoa văn của XLSX, Hiệu ứng tô (P2). Bảo vệ – Khóa, Ẩn công thức. Menu Viền ô là nút tách như Excel (bấm phần trái tô viền dưới): 13 lệnh viền (dưới, trên, trái, phải, không viền, tất cả, ngoài, ngoài đậm, dưới kép, dưới đậm, trên và dưới, trên và dưới đậm, trên và dưới kép) và nhóm Vẽ viền (Vẽ viền, Vẽ lưới viền, Xóa viền bằng cách kéo chuột trên lưới, Màu đường, Kiểu đường, Esc để thoát). Phím tắt như Excel: Ctrl+1, Ctrl+Shift+~ Chung, ! số, @ giờ, # ngày, $ tiền tệ, % phần trăm, ^ khoa học, & viền ngoài, _ bỏ viền, Ctrl+5 gạch ngang. Nhập số kiểu Việt Nam như Excel: 0,25 · 1.250 · 1.234,5 · 12,5% · 1.000 ₫ · (100) · 1,5E+3 đều thành số và tự gán định dạng tương ứng khi ô đang Chung; ô đã định dạng phần trăm gõ 10 thành 10%; thanh công thức hiện số với dấu phẩy thập phân. Đọc/ghi XLSX đủ các thuộc tính mới (kiểu đường viền, đường chéo, mẫu tô, gạch chân kép/kế toán, chỉ số trên/dưới, xoay chữ, chữ dọc, hướng đọc). Kiểm thử: Vitest format-cells (mã số, nhóm, CSS, ghi rồi đọc lại bằng openpyxl), entry (nhập số); e2e sheet-format-cells.')
P('Vận hành đủ ngữ cảnh như Excel (rà soát chung, đợt 1): ô hiện hành là ô NEO của vùng chọn (ô bắt đầu kéo hoặc bấm; ô trắng trong vùng tô), Ô tên hiện địa chỉ ô hiện hành; mọi lệnh theo “ô hiện hành” (thanh công thức, sửa ô, mẫu của hộp Định dạng ô, lọc theo giá trị ô, sắp xếp theo cột, cố định ngăn, chia cửa sổ, Đi tới đặc biệt) dùng ô này. Enter/Shift+Enter đi xuống/lên trong vùng chọn rồi sang cột kế, Tab/Shift+Tab đi ngang rồi xuống hàng, tới cuối vùng quay về đầu, vùng chọn giữ nguyên; mũi tên không giữ Shift đi từ ô hiện hành, Shift+mũi tên dời đầu kia của vùng. Delete xóa nội dung cả vùng, Backspace xóa ô hiện hành và vào chế độ nhập (Esc trả lại), Shift+Backspace thu vùng về ô hiện hành. Phím tắt thêm: Ctrl+A chọn vùng dữ liệu trước rồi mới cả trang, Ctrl+Shift+* vùng hiện hành, Ctrl+Shift+L bật/tắt Lọc, Ctrl+\' chép nguyên công thức ô trên, Ctrl+Shift+" chép giá trị ô trên, Ctrl+; ngày, Ctrl+Shift+; giờ, Shift+F2 ghi chú, Ctrl+F3 Quản lý tên. Nút Viền ô nhớ lệnh viền dùng lần cuối (biểu tượng và chú thích đổi theo). Gõ giờ (13:30, 1:30 CH) và ngày giờ (14/03/2012 13:30) lưu thành số sê-ri với định dạng giờ tương ứng. Kiểm thử: e2e sheet-context.')
P('Vận hành đủ ngữ cảnh như Excel (đợt 2): thanh trạng thái tính Trung bình, Đếm, Tổng trên TOÀN vùng chọn (cả cột, cả trang; bỏ ô ẩn và ô trống; ô chữ được đếm nhưng không tính trung bình); chuột phải thanh trạng thái mở menu Tùy chỉnh thanh trạng thái như Excel với hộp kiểm Trung bình, Đếm, Đếm số, Nhỏ nhất, Lớn nhất, Tổng kèm giá trị hiện tại, menu giữ mở khi bật/tắt, lựa chọn được nhớ. Tự hoàn tất khi gõ chữ (AutoComplete): gõ vài ký tự đầu, nếu trong cột liền kề có đúng một mục chữ bắt đầu như vậy thì phần còn lại hiện bôi đen, Enter nhận (theo chữ hoa/thường của mục có sẵn), gõ tiếp thì thay, Backspace bỏ phần gợi ý; không gợi ý cho số và khi có nhiều mục trùng đầu. Kiểm thử: e2e sheet-context.')
P('Slide – mở tệp PowerPoint giữ nguyên định dạng gốc (P2 góp ý sau 1.0.2): chữ đọc theo đúng chuỗi kế thừa của PowerPoint (kiểu chữ của Master: tiêu đề/nội dung/khác hoặc kiểu mặc định của bài → chỗ giữ chỗ của Master → bố cục → hình → đoạn → đoạn chữ) nên mỗi đoạn chữ giữ cỡ, màu, phông, đậm, nghiêng, gạch chân, chỉ số trên/dưới; mỗi đoạn giữ cấp, căn lề, lề trái, thụt dòng, giãn dòng, khoảng trước/sau, dấu đầu dòng (ký tự, phông Wingdings/Symbol quy đổi ra ký tự tương ứng, màu, cỡ) và đánh số tự động; khung chữ giữ neo trên/giữa/dưới, lề trong, xuống dòng, tự co chữ. Màu theo chủ đề và bản đồ màu với đủ biến đổi (độ sáng, tint/shade tính trong không gian RGB tuyến tính như PowerPoint, độ bão hòa, trong suốt). Hình vẽ đúng hình dạng có sẵn (khoảng 90 loại: bo góc, cắt góc, đa giác, mũi tên khối, chevron, sao, lưu đồ, chú thích, ngoặc, đường nối gấp/cong…) theo tham số điều chỉnh, hình tự vẽ (custGeom), lật, xoay; tô đặc/chuyển sắc/ảnh, viền nét đứt, đầu mũi tên, bóng đổ, cả khi lấy theo kiểu chủ đề (fillRef, lnRef, effectRef, fontRef); nhóm hình vẽ đủ từng hình con; ảnh giữ phần cắt; nền trang chiếu/bố cục/Master (màu, chuyển sắc, ảnh); hình trang trí của Master và bố cục (logo, dải màu, đường kẻ) hiện trên mọi trang; thứ tự lớp giữa chỗ giữ chỗ và hình như tệp gốc. Ghi lại: chỗ giữ chỗ và hình đọc từ tệp giữ nguyên XML gốc, chỉ vá phần người dùng sửa (vị trí chỉ đổi trục đã dời, màu tô, màu viền, chữ, ẩn); số hiệu hình giữ như cũ để hiệu ứng gốc vẫn đúng đích. Sửa như PowerPoint: gõ trong khung giữ định dạng đoạn chữ, Ctrl+B/I/U, Enter tạo đoạn mới cùng định dạng và dấu đầu dòng, nút Dấu đầu dòng/Đánh số bật tắt theo đoạn, căn lề, bấm đúp hình (hoặc bấm lần hai vào hộp văn bản đang chọn) để sửa chữ trong hình, Kiểu nhanh/Chép định dạng đổi màu chữ cả khung; Hoàn tác/Làm lại (Ctrl+Z, Ctrl+Y) cho mọi thao tác trên trang chiếu, kéo chuột gộp thành một bước. Kiểm thử: Vitest pptx-fidelity (đọc, ghi không sửa giữ nguyên, sửa chỉ vá phần đã sửa; python-pptx và LibreOffice đọc lại), e2e slide-pptx-fidelity; đối chiếu ảnh chụp với LibreOffice trùng khít.')
P('Writer vận hành như Word (góp ý chung 5–6): Hoàn tác/Làm lại riêng cho tài liệu – mọi lệnh (giãn dòng, thụt lề, kiểu, bảng, di chuyển đoạn, Thay tất cả…) đều Ctrl+Z được, mỗi lệnh một bước, gõ chữ gom theo từng từ như Word, nút trên thanh truy cập nhanh mờ khi hết bước. Phím tắt theo bảng phím tắt Word cho Windows: Ctrl+Shift+> / < (Tăng/Giảm cỡ chữ theo dãy 8–72), Ctrl+] / [ (±1 pt), Ctrl+Shift+A (chữ hoa), K (chữ hoa nhỏ), D (gạch đôi), W (gạch dưới từ), H (chữ ẩn), Ctrl+Space (bỏ định dạng ký tự), Ctrl+Q (bỏ định dạng đoạn), Ctrl+M / Ctrl+Shift+M (thụt lề theo điểm dừng 1,27 cm), Ctrl+T / Ctrl+Shift+T (thụt treo), Ctrl+1/2/5 (giãn dòng), Ctrl+Shift+L (dấu đầu dòng), Alt+Shift+↑/↓ (đổi chỗ đoạn, trong bảng đổi hàng), Alt+Shift+←/→ (nâng/hạ cấp đề mục), F4 (lặp lệnh), Ctrl+0 (thu phóng 100%), Ctrl+Alt+C/T/R/. (© ™ ® …), Ctrl+Shift+Space (dấu cách không ngắt), Alt+Shift+D/T (ngày, giờ), Ctrl+Shift+F (hộp Phông chữ), Ctrl+Shift+8 (¶). Con trỏ nằm trong một từ thì định dạng ký tự áp cho cả từ như Word. Ribbon: nút Tăng/Giảm cỡ chữ, Gạch chân là nút tách có 7 kiểu nét, Giãn dòng đánh dấu giá trị đang dùng và có Thêm/Bỏ khoảng cách trước, sau đoạn. Tìm và Thay thế như Word: Ctrl+F mở ô tìm ở ngăn Dẫn hướng (đếm kết quả, thẻ Đề mục/Kết quả, Enter đi tiếp, tô sáng mọi kết quả); Ctrl+H, Ctrl+G, F5 mở hộp thoại ba thẻ Tìm / Thay thế / Đi tới, nút Thêm >> với Phân biệt hoa/thường, Chỉ tìm cả từ, Khớp tiền tố/hậu tố, Dùng ký tự đại diện (? * [ ] [!] {n,m} @ < > và \\1 khi thay), Đặc biệt (^p ^t ^l ^? ^# ^& …), Tô sáng khi đọc; Thay thế giữ định dạng chữ, Thay tất cả là một bước Hoàn tác; Đi tới trang, section, dấu trang, chú thích, chú thích cuối trang, trường, bảng, đồ họa, đề mục (số hoặc +n/-n); Shift+F4 tìm tiếp. DOCX: chữ ẩn (w:vanish) hiện khi bật ¶, gạch chân đôi/theo từ/chấm/đứt/sóng/đậm, chữ hoa nhỏ đọc và ghi đúng. Sửa: Ctrl+Shift+W không còn đóng tài liệu. Kiểm thử: e2e writer-word-context, unit writer-find.')
P('Slide vận hành như PowerPoint (góp ý chung 5–6): nhóm Phông chữ và Đoạn văn chạy thật theo ngữ cảnh – đang sửa chữ thì áp cho phần bôi đen (con trỏ trong một từ thì cả từ, ngoài từ thì cho chữ gõ tiếp), bấm vào khung rồi Esc (chọn cả khung) hoặc chọn cả hình thì áp cho toàn bộ chữ; định dạng xong con trỏ trở lại đúng chỗ để gõ tiếp. Ô Phông và Cỡ phông hiện định dạng đang dùng (dãy cỡ 8–96 như PowerPoint), Tăng/Giảm cỡ phông (Ctrl+Shift+> / <, Ctrl+] / [), Đậm/Nghiêng/Gạch chân/Gạch ngang chữ, Màu phông, Xóa mọi định dạng (Ctrl+Space); Dấu đầu dòng/Đánh số thật (a:buChar, a:buAutoNum), Tăng/Giảm cấp danh sách (Alt+Shift+→/←, Tab/Shift+Tab ở đầu đoạn; Tab giữa đoạn chèn ký tự tab), Căn trái/giữa/phải/đều (Ctrl+L/E/R/J), Giãn dòng 1,0–3,0 (a:lnSpc), Căn văn bản Trên/Giữa/Dưới. Chữ của bản trình chiếu tạo trong P.Office chuyển sang chữ nhiều định dạng khi định dạng lần đầu, giữ nguyên hình dáng. Phím tắt đối tượng theo bảng phím tắt PowerPoint cho Windows: mũi tên dịch hình (Ctrl: từng điểm ảnh), Shift+mũi tên đổi cỡ, Alt+←/→ xoay 15°, Ctrl+Shift+] / [ đưa lên/xuống một lớp, Ctrl+D nhân bản hình, Ctrl+Shift+C/V chép/dán định dạng, Ctrl+K liên kết, Tab/Shift+Tab chọn lần lượt, Enter sửa chữ của hình (bôi đen hết), Esc thoát sửa chữ về chọn hình rồi bỏ chọn; PageUp/PageDown chuyển trang, ở ngăn hình thu nhỏ ↑/↓/Home/End, Shift mở rộng vùng chọn, Delete xóa trang, Ctrl+A chọn mọi trang. Ctrl+Z khi đang gõ hoàn tác phần gõ trước rồi tới thao tác trên trang; đối tượng đang chọn vẫn được chọn sau Hoàn tác; nút Hoàn tác/Làm lại mờ khi hết bước. Menu chuột phải theo PowerPoint (hình: Sửa văn bản, Đưa lên trước ▸, Đưa ra sau ▸, Liên kết…, Kiểu nhanh ▸, Ẩn/Xóa hình, Nhận xét mới; trang: Bố cục ▸, Đặt lại trang chiếu, Lưới và đường căn ▸, Định dạng nền ▸…), mục nào cũng có biểu tượng. Đặt lại trang chiếu chạy thật (chỗ giữ chỗ về định dạng của bố cục, giữ nội dung). Thanh trạng thái có Ghi chú và Nhận xét như PowerPoint. Kiểm thử: e2e slide-ppt-context (16 bước, lưu PPTX đọc lại bằng python-pptx), unit slide-textfmt.')
P('Lệnh P2 làm trước bản 1.0.3 (chọn 17/12/2026, theo cách vận hành của Office cho Windows, mỗi lệnh có lệnh gỡ tương ứng và kiểm thử theo ngữ cảnh): (1) Writer – Chuyển văn bản thành bảng (Chèn › Bảng; hộp thoại như Word: số cột tự dò, số hàng tự tính, Tự khớp: độ rộng cột cố định/theo nội dung/theo cửa sổ, Tách chữ tại: Đoạn văn/Dấu phẩy/Tab/Khác) và Chuyển bảng thành văn bản (Bố cục bảng › Dữ liệu; tách bằng Dấu đoạn/Tab/Dấu phẩy/Khác). (2) Sheet – Tổng phụ (Dữ liệu › Dàn ý: Tại mỗi thay đổi trong, Dùng hàm, Thêm tổng phụ vào, Thay tổng phụ hiện tại, Ngắt trang giữa nhóm, Tổng ở dưới dữ liệu, nút Xóa tất cả; hàm SUBTOTAL, dàn ý cấp 1-2-3). (3) Goal Seek (Dữ liệu › Phân tích Giả định: Đặt ô, Tới giá trị, Bằng cách đổi ô; hộp Trạng thái tìm với Đồng ý/Hủy bỏ trả lại giá trị cũ). (4) Bảo vệ sổ làm việc (cấu trúc: chặn chèn/xóa/đổi tên/ẩn/di chuyển trang, mật khẩu, workbookProtection) và Cho phép sửa vùng (protectedRanges). (5) Writer – Trộn thư (Thư tín: Bắt đầu Trộn Thư, Chọn Người nhận từ XLSX/CSV, Chèn Trường Trộn, Xem trước Kết quả, Hoàn tất & Trộn ra tài liệu mới). (6) PivotTable (Chèn › PivotTable, ngăn Trường PivotTable kéo vào Bộ lọc/Cột/Hàng/Giá trị, Tổng/Đếm/Trung bình/Lớn nhất/Nhỏ nhất, Làm mới, Tổng hợp bằng PivotTable từ bảng) và Slicer. (7) Sparkline Đường/Cột/Thắng-Thua (Chèn › Sparkline, tab ngữ cảnh Sparkline: điểm cao/thấp/đầu/cuối/âm, màu, Xóa). (8) Writer – Vẽ bảng bằng bút, Phương trình, Chèn trích dẫn, Tài liệu tham khảo. (9) Writer – So sánh hai phiên bản, Kết hợp bản rà soát, Xem song song. (10) Sheet – Dạng xem tùy chỉnh, Ảnh nền trang tính, Nhận xét luồng. (11) Slide – chèn Video, Âm thanh. Để P3: Mô hình 3D, Từ đồng nghĩa, PivotChart. Xong loạt này dựng bản chạy thử 1.0.3.')
P('Kết quả loạt lệnh P2 (17/12/2026, bản 1.0.3): cả 11 mục đã làm và chạy thử theo ngữ cảnh Office – mỗi lệnh có tab ngữ cảnh, menu chuột phải, phím tắt, hộp thoại và lệnh gỡ tương ứng; tệp ghi ra được kiểm lại bằng thư viện đọc Office độc lập (python-docx, openpyxl, python-pptx) và LibreOffice, phần gốc chưa sửa được giữ nguyên khi lưu. Slide – Video và Âm thanh (mục 11) như PowerPoint: Chèn › Video/Âm thanh › … trên máy tính này (MP4, WebM, MOV, MP3, WAV, M4A…), ảnh bìa là khung đầu của video, âm thanh hiện biểu tượng loa; thanh điều khiển dưới hình đang chọn (Phát/Tạm dừng – Alt+P, tua, thời gian, tắt tiếng); tab ngữ cảnh Định dạng video/âm thanh (Ảnh bìa: khung hiện tại, ảnh từ tệp, đặt lại) và Phát lại (Cắt video/âm thanh có xem trước, Mờ dần vào/ra, Âm lượng, Bắt đầu: Theo trình tự bấm/Tự động/Khi bấm vào, Phát toàn màn hình, Ẩn khi không phát, Phát qua các trang chiếu, Lặp lại cho tới khi dừng, Tua lại sau khi phát, Kiểu âm thanh: Phát ở nền); menu chuột phải có Lưu phương tiện thành…; khi trình chiếu, video tự phát hoặc phát ở lần bấm kế tiếp, bấm vào hình để dừng/phát, âm thanh nền phát tiếp khi chuyển trang. PPTX ghi như PowerPoint (a:videoFile/a:audioFile, p14:media kèm cắt và mờ dần, p:timing với cMediaNode và playFrom). Kiểm thử trước khi dựng: Vitest 246/246 (40 tệp), Playwright 55/55 kịch bản (gồm kịch bản riêng cho từng lệnh mới và lượt quét mọi lệnh Ribbon/menu/chuột phải).')
P('Theo dõi góp ý: mọi yêu cầu sau 1.0.2 ghi trong danh sách gop-y-sau-1.0.2.md (trạng thái từng mục); còn lại theo thứ tự: Xem ngắt trang kéo vùng in, hộp Thiết lập trang như Excel, menu Định dạng có điều kiện, thư viện Định dạng như bảng, menu Chèn/Xóa/Định dạng, Kiểu ô, Tìm và chọn, hộp Định dạng ô, rà PowerPoint giữ định dạng gốc, rà các chức năng đã có chạy đủ ngữ cảnh như Excel. Kiểm thử thêm: Vitest formula-engine (phép toán mảng, tính lại từng phần, chỉ mục tra cứu so chéo với dò tuần tự, kế thừa định dạng), docx-fidelity (số trang trong w:sdt), docx-styles (giữ định dạng kiểu gốc); e2e sheet-formula-entry, perf (sổ 125.000 công thức).')

H2('7.9. Góp ý chạy thử bản 1.0.3 (dự thảo 3.15, 3.16, 3.17, 3.18)')
P('Ngày 17/12/2026 người dùng chạy thử bản 1.0.3 với hồ sơ thật soạn bằng Word (phụ lục hợp đồng, văn bản thể thức Nghị định 30/2020) và gửi 15 góp ý (W13–W23 cho Writer, S28–S30 cho Sheet). Nguyên tắc giữ nguyên: mẫu chuẩn là Office cho Windows, tệp Word mở ra phải giống Word và lưu lại không mất định dạng; mỗi góp ý có kịch bản kiểm thử tự động chạy trước mỗi lần dựng gói. Gói chỉ dựng khi người dùng báo “build”; bản kế tiếp là 1.0.4.')
P('Đã làm (17/12/2026, mã trên nhánh claude/gop-y-chay-thu-1.0.0, chưa đóng gói):')
BL([
 'W14 – bảng ký tên hai cột: ranh giới văn bản trong ô bảng như Word (không kẻ khung chấm từng đoạn), đoạn trống cao theo định dạng dấu đoạn; lưu lại không còn biến đoạn trống thành ngắt dòng (khoảng trống dưới GIÁM ĐỐC không còn dài gấp đôi khi mở trên Word).',
 'W15 – mọi hộp thoại của ba ứng dụng kéo được bằng thanh tiêu đề, không ra khỏi cửa sổ, mở lại trong phiên ở chỗ cũ.',
 'W16 – khoảng cách đầu/chân trang lớn hơn lề: chữ trong trang tự lùi xuống/lên để đầu trang, số trang không đè nội dung (lề thật theo mép đầu/chân trang đo được), cảnh báo khi vượt lề, chặn khi vượt mức tối đa.',
 'W17 – Thiết lập trang: đơn vị mm/cm chọn một lần áp cho cả thẻ Lề, Giấy, Bố cục và nhớ cho lần sau. W19 – hộp Đoạn văn đọc đúng giãn dòng thật của đoạn theo kiểu và mặc định tài liệu (1,15 như Word, không còn hiện 1,25).',
 'W20 – thước ngang có dấu thụt dòng đầu, thụt treo, thụt trái/phải theo đoạn đang có con trỏ (trong ô bảng tính theo ô), kéo bước 0,25 cm, Alt kéo mịn, đường gióng và nhãn số đo, bấm đúp mở hộp Đoạn văn, kéo mép lề để đổi lề trang; một lần Hoàn tác.',
 'W21 – bảng In có mục Màu: Theo cài đặt máy in (đọc chế độ màu/đen trắng của máy in đang chọn trên Windows, macOS, Linux), In màu, In đen trắng; in đen trắng thì chữ mọi màu in đen, chữ trắng trên nền sẫm giữ trắng, ảnh thang xám; xem trước theo đúng chế độ.',
 'W22 – Enter/Ctrl+Enter cuối tài liệu sang trang mới ngay, trang đang xem không nhảy (sửa lỗi đẩy đoạn hai lần); con trỏ luôn trong tầm nhìn.',
 'W23 – bộ kịch bản soạn thảo trên tệp thể thức hành chính: gõ, Enter, Backspace/Delete, Shift+Enter, Ctrl+Enter, dán trong tài liệu và từ Word, kéo thả, bảng dài nhiều trang, định dạng bằng phím tắt Word, chuỗi thao tác Hoàn tác/Làm lại, lưu → mở lại; sau mỗi bước kiểm không tràn trang, không khoảng trắng lạ, trang không nhảy; tệp lưu được đối chiếu từng đoạn bằng python-docx và đếm trang bằng LibreOffice. Bộ thử tìm ra và đã sửa 11 lỗi: con trỏ ra ngoài màn hình, trang nhảy khi Enter, Backspace sau ngắt trang không xóa ngắt, Ctrl+Enter để lại đoạn trống, Tab thêm hàng làm con trỏ nhảy, dán từ Word kèm mã rác, bảng dài không tách theo hàng qua trang, khung chấm trong ô bảng, thanh trạng thái luôn “Section 2”, thẻ nhận xét đè trang In, lưu tệp dựng lại đầu trang gốc của Word.',
 'S28 – Sheet cố định ngăn: viền ô và đường lưới của vùng cố định, tiêu đề hàng/cột không mất nét khi cuộn. S29 – Xuống dòng: chữ dài (kể cả một từ liền) ngắt trong ô, hàng tự giãn khi bật Xuống dòng hoặc gõ vào ô đã bật, bấm đúp đường kẻ tự vừa, kéo hàng cao hiện đủ chữ, kéo thấp không làm ẩn hàng, hàng đặt chiều cao thì cắt phần chữ thừa như Excel. S30 – nút Gộp & căn giữa sáng khi chọn ô đang gộp, bấm lại là bỏ gộp.',
])
P('W13 – Hình vẽ của Word (làm tiếp, P1). Hiện trạng: hình vẽ trong tệp Word (đường kẻ dưới Quốc hiệu – Tiêu ngữ, dưới tên gói thầu, hộp văn bản, nhóm hình) chỉ hiện ô “Đối tượng” giữ chỗ; hình chèn từ Writer là ảnh vẽ cố định, không sửa màu/viền được và chưa ghi vào DOCX. Mục tiêu: hình vẽ hiện đúng như Word, sửa được như Word, lưu lại mở trên Word đúng vị trí.')
BL([
 'Đọc hình: DrawingML (wps:wsp – hình, đường thẳng, đường nối, hộp văn bản; wpg:wgp – nhóm hình; khung vẽ) và VML của tệp cũ (v:line, v:rect, v:roundrect, v:oval, v:shape có đường path, v:textbox, v:group). Hình học dùng chung bộ hình dạng của Slide (khoảng 40 hình dạng sẵn có tham số điều chỉnh, hình tự do custGeom); viền: màu, độ dày, nét đứt, đầu/cuối mũi tên; tô: màu đặc, không tô, chuyển sắc; xoay, lật; hộp văn bản giữ chữ có định dạng và lề trong.',
 'Vị trí neo như Word: chiều ngang theo cột, lề, trang, ký tự, lề trái/phải (căn trái/giữa/phải/trong/ngoài hoặc khoảng cách); chiều dọc theo đoạn, dòng, lề, trang (khoảng cách hoặc căn); hình trong ô bảng tính theo ô (layoutInCell). Hình đi theo đoạn neo khi chữ phía trên thay đổi hoặc đoạn sang trang khác; vị trí tính lại mỗi lần chia trang.',
 'Ngắt chữ: Sau chữ, Trước chữ (mặc định của đường kẻ), Bao quanh hình vuông, Trên và dưới; thứ tự lớp theo relativeHeight; ảnh con dấu đặt sau chữ ký hiện đè đúng như Word.',
 'Sửa như Word: bấm chọn hình (cả đường thẳng mảnh), kéo di chuyển (cập nhật khoảng cách so với đoạn neo), tay cầm đổi cỡ và xoay, Delete xóa, Hoàn tác; tab ngữ cảnh Định dạng hình: Tô hình, Viền hình (màu, độ dày, kiểu nét, mũi tên), Ngắt chữ, Vị trí, Kích thước (cm); Chèn › Hình dạng tạo hình thật (kéo chuột để vẽ, Shift giữ đường ngang/dọc, giữ tỉ lệ).',
 'Lưu: hình không sửa ghi nguyên XML gốc (cả VML); hình đã sửa hoặc mới ghi wps:wsp trong wp:anchor (vị trí theo cột và đoạn neo, kiểu ngắt chữ, thứ tự lớp), mở lại trên Word và LibreOffice đúng vị trí.',
 'Rà soát chức năng Word hay dùng khi trình bày thể thức Nghị định 30/2020: đường kẻ dưới Tiêu ngữ/tên cơ quan bằng hình hoặc viền đoạn, bảng không viền cho khối thể thức, tab có dấu dẫn, số trang đầu trang từ trang 2, chú thích cuối trang, hộp văn bản “Dự thảo”/độ mật, ảnh con dấu sau chữ ký – mỗi mục có tệp mẫu và kịch bản kiểm thử so vị trí với LibreOffice.',
 'Kiểm thử: tệp mẫu thể thức có đường kẻ DrawingML và VML, hộp văn bản, nhóm hình, hình trong ô bảng, con dấu sau chữ; so vị trí hiển thị với bản dựng của LibreOffice (sai lệch dưới 2 px); đọc – ghi – đọc lại giữ nguyên XML hình chưa sửa; sửa vị trí/màu rồi lưu, mở lại bằng python-docx/LibreOffice đúng thông số.',
])
P('W18 – Nhiều trang trên một màn hình (làm sau W13): như Word, khi thu nhỏ (dưới khoảng 60%) hoặc cửa sổ đủ rộng, các trang xếp cạnh nhau thành hàng, số trang mỗi hàng tự tính theo độ rộng khung nhìn; Xem › Thu phóng có Một trang, Nhiều trang, Độ rộng trang; con trỏ, chọn, sửa, thước và cuộn chạy bình thường ở chế độ nhiều trang.')
P('Kết quả dự thảo 3.16 (17/12/2026, mã trên nhánh claude/gop-y-chay-thu-1.0.0, chưa đóng gói – chờ lệnh dựng bản 1.0.4):')
BL([
 'W13 – đã làm: hình vẽ của Word (DrawingML và VML: đường thẳng, hình khối, hộp văn bản, nhóm hình) hiện đúng vị trí neo, chọn – kéo – đổi cỡ – xoay – xóa như Word; hình không sửa lưu nguyên XML gốc, hình đã sửa vá lại vị trí và kích thước; tệp Nghị định 30 có đường kẻ dưới Quốc hiệu, Tiêu ngữ hiện và lưu đúng. Còn để sau: hình trong đầu/chân trang.',
 'W25 – phông của tệp gốc: tệp Word mở ra đúng phông như Word (phông chủ đề chọn theo ngôn ngữ của tài liệu, ví dụ tiếng Việt dùng Times New Roman; cấp kiểu chỉ ghi phông chữ Á không ghi đè phông chữ Việt; không ghi gì thì Times New Roman 10). Nguyên tắc: tệp gốc phông gì, P.Office giữ đúng phông đó.',
 'W26 – chọn cả tài liệu rồi đổi phông, cỡ chữ, màu, đậm/nghiêng làm một lượt thay cho lệnh định dạng sẵn của trình duyệt: tài liệu 44 trang đổi phông từ 10 giây còn 0,5 giây, cỡ chữ từ 23 giây còn 0,4 giây; Đậm/Nghiêng bật tắt theo quy tắc của Word; Ctrl+A chọn được cả khi đầu tài liệu có hộp văn bản.',
 'W24 – bảng dài nhiều trang: hàng ngắt theo dòng chữ trong từng ô ở cuối trang, phần còn lại sang đầu trang sau; kẻ viền tại chỗ ngắt; hàng tiêu đề chỉ lặp lại ở đầu mỗi trang khi đã bật Lặp lại hàng tiêu đề (Repeat Header Rows của Word, w:tblHeader) – như Word; hàng không cho ngắt qua trang (w:cantSplit) và hàng có ô gộp dọc sang trang nguyên hàng; hàng cao hơn cả trang vẫn ngắt; chữ trong ô căn trên như Word. Tab Bố cục bảng có Lặp lại hàng tiêu đề và Cho phép hàng ngắt qua trang (bật/tắt, lưu vào DOCX).',
 'W27 – kéo bảng như Word: kéo cạnh trái/phải bảng ra ngoài lề (tới mép giấy); kéo đường kẻ cột đổi hai cột kề nhau, giữ Shift chỉ đổi cột bên trái; kéo đường kẻ hàng đổi chiều cao hàng; kéo nút bốn mũi tên dời bảng, bấm để chọn cả bảng; thước có dấu Di chuyển cột bảng ở mỗi mép cột, kéo có nhãn số đo (cm). Lưu w:tblInd (cả số âm), lưới cột, chiều cao hàng; tệp chế độ tương thích Word 2010 đặt viền bảng như Word (đối chiếu LibreOffice lệch dưới 0,5 px).',
 'W18 – xem nhiều trang: khi thu nhỏ hoặc cửa sổ đủ rộng, các trang tự xếp cạnh nhau (số trang mỗi hàng theo bề ngang khung nhìn); Xem › Thu phóng có Một trang, Nhiều trang, Độ rộng trang. Vẫn soạn thảo bình thường: chia trang, đầu/chân trang, hàng tiêu đề lặp, số trang ở thanh trạng thái, thước đặt trên trang có con trỏ; Backspace/Delete sát chỗ chia trang xóa đúng ký tự hoặc gộp đoạn như Word. Tài liệu rất dài (khoảng 40 trang trở lên) gõ chậm hơn khi xem nhiều trang (khoảng 0,1–0,2 giây mỗi lần chia trang lại).',
 'Kiểm thử bổ sung: bài e2e writer-shapes, writer-format-fast, writer-table-pages, writer-table-drag, writer-multipage; bộ đơn vị docx-fonts; toàn bộ bộ kiểm thử đạt trước khi dựng bản 1.0.4.',
])
P('Kết quả dự thảo 3.17 (17/12/2026) – chạy thử trên tài liệu lớn đủ ngữ cảnh rồi dựng bản 1.0.4 theo yêu cầu của người dùng (“chạy thử xong build”):')
BL([
 'W28 – Writer, tài liệu 293 trang dựng từ các tính năng đã có: mục lục tự động, đề mục nhiều cấp, chữ nhiều cỡ và màu, danh sách, 40 bảng dài ngắn (bảng cố định độ rộng, lề ô, hàng tiêu đề lặp, bảng qua nhiều trang), ảnh, hình vẽ, ngắt trang, đầu/chân trang có số trang. Kịch bản 11 bước: mở, đối chiếu trang của từng đề mục với LibreOffice, Đi tới trang, gõ và Enter giữa tài liệu, Thay tất cả, chọn cả tài liệu đổi cỡ chữ, Hoàn tác, cập nhật mục lục, lưu rồi mở lại và so cấu trúc. Đạt: mở 5 giây, gõ phím chậm nhất 0,2 giây, Thay tất cả 0,9 giây.',
 'Lỗi tìm ra và đã sửa (W28): chia trang lại từng phần (chỉ từ chỗ sửa tới khi các trang sau trùng lại như cũ) thay cho chia lại cả tài liệu; giãn dòng như Word (dòng cao theo chữ lớn nhất trên dòng, dấu đoạn có cỡ riêng); bỏ khoảng cách giữa hai đoạn liền nhau cùng kiểu khi bật “Không thêm khoảng cách giữa các đoạn cùng kiểu”; danh sách không còn lề thừa; bảng cố định độ rộng và lề ô đúng như Word; đề mục ngắt trang trước giữ khoảng cách trước đoạn ở đầu trang; Đi tới trang đặt con trỏ đúng trang; Thay tất cả hoàn tác một lần; lưu giữ kiểu đoạn của danh sách, viền ô gốc và mục lục có liên kết, số trang (PAGEREF).',
 'S31 – Sheet, sổ 4 trang tính (Danh mục 200 sản phẩm; Giao dịch 5.000 hàng trong Bảng Excel có cột tính toán, tham chiếu có cấu trúc, VLOOKUP, INDEX/MATCH; Tổng hợp COUNTIFS/SUMIFS/AVERAGEIFS/SUMPRODUCT/SUBTOTAL, gộp ô, liên kết, nhóm hàng, biểu đồ, thiết lập in; Theo tháng SUMIFS theo EOMONTH), giá trị mong đợi tính độc lập và kiểm chéo bằng LibreOffice. Kịch bản 12 bước: mở, giá trị hiển thị, phím di chuyển, sửa → tính lại, lọc + SUBTOTAL, sắp xếp, Thay tất cả, chèn hàng, gõ dưới bảng, lưu (LibreOffice tính lại tệp lưu khớp), mở lại. Đạt: mở 1,5 giây, sửa một đơn giá tính lại 5.000 hàng 0,5 giây.',
 'Lỗi tìm ra và đã sửa (S31): công thức tham chiếu cả cột/cả hàng (VLOOKUP(B2,\'Danh mục\'!$A:$D,4,FALSE), SUM(B:B), SUM(2:3)) báo #REF! – nay tính như Excel, chỉ duyệt tới ô cuối có dữ liệu, nhập thêm hàng cuối vẫn tự tính lại, điền/sao chép dời A:A, 1:1 như Excel; Ô tên/Đi tới một tên vùng ở trang khác chọn đúng ô đích; lọc ở một trang thì SUBTOTAL ở trang khác tính lại ngay; gõ ngay dưới Bảng thì bảng tự giãn và các cột tính toán tự điền công thức.',
 'Bản chạy thử 1.0.4 dựng cho Windows, macOS, Linux sau khi toàn bộ kiểm thử đạt (Vitest 253/253, Playwright 70/70).',
])
P('W29 – Trang ngang xen trang dọc theo section (làm sau bản 1.0.4). Hiện trạng: tệp Word có section trang ngang (thường để đặt bảng rộng) nằm giữa các trang dọc; P.Office hiện mọi trang theo khổ, hướng và lề của section cuối. Cách làm như Word:')
BL([
 'Đọc: mỗi section giữ khổ giấy, hướng, lề và khoảng cách đầu/chân trang riêng (w:pgSz, w:pgMar trong sectPr của dấu ngắt section); section cuối theo sectPr của thân tài liệu.',
 'Hiển thị và chia trang: trang của mỗi section đúng khổ và hướng của section đó (trang ngang rộng và thấp hơn), các trang canh giữa theo chiều ngang của khung nhìn; chữ, bảng trong section ngang dàn theo bề rộng vùng chữ của section; chiều cao trang và lề trên/dưới khi chia trang lấy theo section của trang; dấu ngắt section “Trang mới” luôn sang trang mới với khổ mới.',
 'Đầu/chân trang, số trang, viền trang, thước ngang/dọc, Đi tới trang, mục lục và xem nhiều trang cạnh nhau tính theo khổ riêng từng trang.',
 'Sửa như Word: Bố cục › Hướng, Khổ giấy, Lề và hộp Thiết lập trang có mục Áp dụng cho: Toàn bộ tài liệu, Phần này (section có con trỏ), Từ điểm này trở đi (tự chèn dấu ngắt section Trang mới); chọn một đoạn rồi đổi hướng thì đoạn đó thành section riêng như Word.',
 'In và xuất PDF: mỗi trang in đúng khổ và hướng của nó trong cùng một lệnh in.',
 'Lưu: ghi pgSz/pgMar riêng cho từng sectPr; section không sửa giữ nguyên sectPr gốc.',
 'Kiểm thử: tệp mẫu dọc – ngang (bảng rộng 12 cột) – dọc, có đầu/chân trang và số trang; so vị trí dòng từng trang với LibreOffice; đổi hướng một section, Từ điểm này trở đi, Hoàn tác; in PDF đúng khổ từng trang; lưu mở lại bằng Word/LibreOffice đúng hướng.',
])
P('Kết quả dự thảo 3.18 (17/12/2026, mã đã đẩy nhánh, chờ người dùng báo “build” để dựng bản 1.0.5):')
BL([
 'W29 – đã làm theo thiết kế trên: thiết lập chung = section cuối như Word, section trước khác khổ giữ khổ/hướng/lề riêng trên dấu ngắt section; chia trang theo chiều cao và lề của từng trang; chữ, bảng của trang ngang dàn theo vùng chữ trang ngang; đầu/chân trang, số trang, thước, mục lục, tham chiếu chéo, hình vẽ neo theo trang, xem nhiều trang cạnh nhau đều theo khổ riêng từng trang.',
 'Bố cục › Lề, Hướng, Khổ giấy và thước tác động section chứa con trỏ (tài liệu một section: cả tài liệu); Hướng có thêm Trang ngang từ đây trở đi / Trang dọc từ đây trở đi (tự chèn dấu ngắt section Trang kế tiếp); đổi hướng thì lề xoay theo trang như Word.',
 'W30 (góp ý 16:03 17/12/2026: “cài đặt trang cho toàn bộ trang dọc hoặc trang ngang trong 1 file giống nhau cho nhanh… có thể chọn riêng”) – Thiết lập trang › Áp dụng cho gồm: Toàn bộ tài liệu, Section này, Từ điểm này trở đi, Mọi trang dọc, Mọi trang ngang. Chọn Mọi trang dọc (ngang) thì hộp nạp khổ, lề đang có của nhóm trang đó; bấm OK áp cùng khổ, lề, khoảng cách đầu/chân trang cho mọi section cùng hướng, nhóm trang kia giữ nguyên. Đây là chức năng riêng của P.Office (Word không có).',
 'In và xuất PDF: mỗi trang in đúng khổ, hướng của nó trong cùng một lệnh in (trang có tên @page); xem trước khi in cùng tỷ lệ.',
 'Lưu DOCX: chỉ thay w:pgSz/w:pgMar của section có khổ, lề khác sectPr gốc; phần còn lại của sectPr (đầu/chân trang, cột, viền trang) giữ nguyên.',
 'Sửa kèm (giống Word hơn cho mọi tài liệu): đoạn trong ô bảng nhận giãn dòng, khoảng cách của kiểu bảng (Table Grid: dòng đơn) trước kiểu đoạn; khối sau dấu ngắt trang/section không còn lệch vài điểm ảnh do lề gộp; hàng tiêu đề lặp đặt đúng chỗ trên trang ngang.',
 'Kiểm thử: kịch bản e2e writer-orient-sections 10 bước – mở tệp dọc/ngang/dọc đối chiếu LibreOffice (7 trang: 2 dọc, 3 ngang, 2 dọc, dòng đầu từng trang trùng), thước trang ngang, in PDF đúng khổ từng trang, gõ và Hoàn tác, lưu (LibreOffice mở ra đúng 7 trang), Mọi trang dọc, Mọi trang ngang, Hướng của một section và Hoàn tác, Từ điểm này trở đi, mở lại tệp đã lưu. Còn lệch nhỏ: hàng bảng cao hơn LibreOffice khoảng 2 pt vì P.Office tính cỡ dấu đoạn ở dòng cuối ô như Word.',
])

H2('7.10. Bản di động Android và iOS (dự thảo 3.19)')
P('Yêu cầu 17/12/2026: phát triển thêm bản P.Office trên thiết bị di động. Người dùng chốt (thẻ quyết định 13:43 UTC): làm cả Android và iOS từ cùng một mã, Android dựng chạy thử trước (gói .apk tải từ GitHub cài thẳng), iOS phát hành qua TestFlight khi có tài khoản Apple Developer. Phạm vi đợt đầu tạm theo đề xuất: mở, xem và sửa ở mức vừa phải như Office di động; người dùng có thể thêm, bớt.')
P('Kiến trúc: dùng lại nguyên lõi của bản máy tính (đọc/ghi DOCX/XLSX/PPTX, bộ tính công thức, chia trang, chính tả, biểu đồ) và vỏ Tauri 2.13 – Tauri 2 dựng được Android (Kotlin + WebView hệ thống) và iOS (Swift + WKWebView). Mã riêng của máy tính (in qua NSPrintOperation/WebView2/WebKitGTK, danh sách phông, xcap, nhiều cửa sổ) được tách theo cfg(desktop); bản di động có lớp shell/mobile.ts riêng.')
T(['Hạng mục','Cách làm trên di động (theo Office cho Android/iOS)','Đợt'],[
 ['Bố cục điện thoại (máy dạng thanh và màn ngoài máy gập, yêu cầu 20:44 17/12/2026)','Áp dụng cho điện thoại dạng thanh thông thường (iPhone, Galaxy S/A…, dọc và ngang) và màn ngoài máy gập. Thanh tiêu đề gọn (Quay lại, tên tệp, Hoàn tác, Lưu/Chia sẻ, Thêm); chế độ Xem mặc định, nút bút chì để sửa; thanh lệnh dưới đáy (biểu tượng A định dạng, danh sách chèn) mở ra bảng lệnh trượt lên theo tab Trang đầu, Chèn, Bố cục… thay cho Ribbon','Đợt đầu'],
 ['Máy gập (yêu cầu 20:44 17/12/2026)','Giao diện theo Galaxy Z Fold 6, 7, 8 và iPhone Duo (iPhone gập): màn hình ngoài dùng bố cục điện thoại; mở máy ra màn hình trong (7,6–8 inch, gần vuông) tự chuyển sang bố cục máy tính bảng – Ribbon gọn, ngăn bên, Slide có ngăn hình thu nhỏ dọc, Writer thêm ngăn Dẫn hướng; gập/mở giữa chừng giữ nguyên tệp, con trỏ, vùng chọn, vị trí cuộn và trạng thái chưa lưu (không tải lại trang); tư thế gập nửa (Flex Mode) thì nửa trên là tài liệu, nửa dưới là thanh lệnh/bàn phím, Slide trình chiếu nửa trên; nội dung tránh đường bản lề','Đợt đầu'],
 ['Bố cục máy tính bảng','Ribbon thu gọn một hàng biểu tượng lớn (≥ 44 pt), menu thả xuống; ngăn bên đóng mở được','Đợt đầu'],
 ['Cảm ứng','Chạm để đặt con trỏ, chạm đúp chọn từ, tay cầm kéo vùng chọn; chạm giữ = menu ngữ cảnh (Cắt, Sao chép, Dán, Xóa, Định dạng…); chụm hai ngón thu phóng; kéo hai ngón cuộn','Đợt đầu'],
 ['Bàn phím ảo','Vùng soạn thảo tự cuộn để con trỏ không bị bàn phím che; Sheet có thanh công thức nổi trên bàn phím, phím Enter/Tab sang ô kế','Đợt đầu'],
 ['Tệp','Mở/lưu qua trình chọn tệp của hệ điều hành (Tệp/iCloud Drive, Storage Access Framework, Google Drive); Mở bằng P.Office từ ứng dụng khác; Chia sẻ tệp hoặc PDF; danh sách Gần đây và tự lưu, phục hồi như bản máy tính','Đợt đầu'],
 ['Writer','Đọc chế độ Xem trên thiết bị di động (dàn lại chữ theo bề rộng màn hình) và Bố cục in; sửa chữ, phông, cỡ, đậm/nghiêng/gạch chân, màu, căn lề, danh sách, kiểu đề mục; chèn ảnh, bảng; tìm/thay thế; nhận xét','Đợt đầu'],
 ['Sheet','Chạm chọn ô, kéo tay cầm chọn vùng; nhập số, chữ, công thức (bàn phím công thức, gợi ý hàm); định dạng số, ô; sắp xếp, lọc; cố định ngăn; chèn/xóa hàng cột; biểu đồ xem được','Đợt đầu'],
 ['Slide','Ngăn hình thu nhỏ ngang (điện thoại) hoặc dọc (máy tính bảng); sửa chữ trong hộp, di chuyển/co giãn hình bằng tay cầm; thêm, nhân bản, xóa, sắp xếp trang chiếu; trình chiếu toàn màn hình, vuốt chuyển trang','Đợt đầu'],
 ['In, PDF','Xuất PDF rồi Chia sẻ; In qua hộp in của hệ điều hành (UIPrintInteractionController, Android PrintManager)','Đợt đầu'],
 ['Để đợt sau','Các hộp thoại nâng cao (PivotTable, Trộn thư, Slide Master, Định dạng có điều kiện đầy đủ, So sánh tài liệu…) hiện ở dạng xem được, giữ nguyên khi lưu; bản máy tính bảng mở dần đủ Ribbon','P2'],
],[2000,6292,1500])
P('Kích thước màn hình máy gập tham chiếu (theo nhà sản xuất, tra 17/12/2026): Galaxy Z Fold8 – ngoài 5,5 inch tỷ lệ 10:16, trong 7,6 inch tỷ lệ 4:3; Galaxy Z Fold7 – ngoài 6,5 inch dài hẹp, trong 8,0 inch; Galaxy Z Fold6 – ngoài 6,3 inch hẹp, trong 7,6 inch; iPhone Duo (iPhone gập, bán từ 23/10/2026) – ngoài 5,4 inch 1398×2034, trong 7,6 inch 1878×2670 ngang hơn dọc. Giao diện không viết riêng cho từng máy mà chia theo bề rộng cửa sổ như hướng dẫn Android/iOS: hẹp dưới 600 điểm (màn ngoài, điện thoại) dùng bố cục điện thoại; vừa 600–840 và rộng từ 840 điểm (màn trong, máy tính bảng, xoay ngang) dùng bố cục máy tính bảng; nhờ vậy đời máy gập sau vẫn đúng. Android khai báo tự xử lý đổi kích thước (configChanges) để gập/mở không khởi động lại ứng dụng; tư thế gập nửa và vị trí bản lề lấy từ Jetpack WindowManager (Android) và API đoạn khung nhìn của WebView khi có.')
P('Phát hành: thêm vào release.yml job Android (ubuntu, Android SDK/NDK, ký bằng khóa riêng lưu ở GitHub Secrets, ra .apk và .aab) và job iOS (macOS, cần chứng chỉ Apple Developer; khi chưa có tài khoản chỉ kiểm tra biên dịch). Vẫn chỉ dựng gói khi người dùng báo “build”; số bản di động đi cùng số bản máy tính (1.0.6 trở đi).')
P('Kiểm thử: chạy toàn bộ Vitest và Playwright như bản máy tính, thêm kịch bản e2e khung nhìn điện thoại (390×844, chạm) và máy tính bảng (820×1180) cho ba ứng dụng: mở tệp mẫu, sửa, lưu, mở lại đối chiếu; khung nhìn điện thoại dạng thanh (iPhone 390×844, Android 412×915, dọc và ngang); khung nhìn máy gập – màn ngoài Fold6/Fold7/Fold8/iPhone Duo, màn trong dọc và ngang, đổi kích thước giữa chừng (gập ↔ mở) giữ nguyên nội dung và con trỏ, gập nửa; chạy thử .apk trên trình giả lập Android trước khi giao.')
P('Thứ tự làm: (1) kế hoạch dự thảo 3.19; (2) thêm Android/iOS vào vỏ Tauri, tách mã máy tính, dựng thử Android; (3) giao diện cảm ứng điện thoại và máy tính bảng cho Center, Writer, Sheet, Slide; (4) kiểm thử; (5) job phát hành, chờ người dùng báo “build”.')
P('Thiết kế lại giao diện màn trong (dự thảo 3.20)',b=True)
P('Góp ý bản APK 1.0.5 (18/12/2026 05:26): màn trong máy gập và máy tính bảng đang hiện nguyên giao diện máy tính nên chữ, nút nhỏ và nhiều lệnh không hiện đủ; các sửa của bản máy tính hôm trước (đường chia trang, thu phóng chỉ nội dung) chưa có ở bản di động; chụm hai ngón đang phóng cả giao diện app. Người dùng duyệt bản thiết kế mới lúc 05:39 18/12/2026.')
T(['Thành phần','Thiết kế màn trong (bề rộng từ 600 điểm)'],[
 ['Thanh tiêu đề','Một dòng cao 52 điểm màu nhấn của ứng dụng: Quay lại, tên tệp, Hoàn tác, Làm lại, Tìm, Chia sẻ, nút ba chấm (Lưu, Lưu thành, In, Xuất PDF). Bỏ thanh truy cập nhanh, ô tìm lệnh, nút cửa sổ của bản máy tính.'],
 ['Thẻ và hàng lệnh','Một hàng thẻ (Trang đầu, Chèn, Bố cục, Xem lại, Xem…) và DƯỚI ĐÓ CHỈ MỘT hàng lệnh lớn (nút 44 điểm, biểu tượng kèm chữ) gồm các lệnh dùng nhiều nhất của thẻ; cuối hàng có nút Thêm mở bảng đủ lệnh của thẻ (các nhóm Ribbon xếp dọc, cuộn được). Hàng lệnh vuốt ngang được khi màn hẹp.'],
 ['Thu phóng nội dung','Nút nổi góc dưới phải “Tài liệu − 100% +” (Sheet: Trang tính, Slide: Trang chiếu) và chụm hai ngón CHỈ thu phóng nội dung; giao diện app đứng yên.'],
 ['Cỡ giao diện','Nút A− / A+ riêng ở thanh dưới cùng (90–150%), lưu theo máy; không đổi bằng thao tác chạm.'],
 ['Writer','Trang giữa màn, trang sau cách trang trước một khoảng xám như Word (đường chia trang); thước, ngăn Dẫn hướng, Nhận xét ẩn mặc định, mở bằng thẻ Xem.'],
 ['Sheet','Thanh công thức lớn, hàng/ô cao hơn để chạm; thẻ trang tính ở đáy; chạm giữ ô = menu ngữ cảnh.'],
 ['Slide','Dải hình thu nhỏ dọc bên trái, trang chiếu giữa màn, ghi chú thu gọn ở đáy, nút Trình chiếu trên thanh tiêu đề.'],
 ['Màn hình ngoài (Samsung DeX, dự thảo 3.21)','Cắm điện thoại/máy tính bảng vào màn hình rời qua Type-C ở chế độ DeX hoặc chế độ máy tính của Android: dùng NGUYÊN giao diện bản Windows/Mac (Ribbon, Tệp, thanh trạng thái, thu phóng, cỡ giao diện, ngăn Dẫn hướng/Nhận xét, chuột phải, phím tắt). Nhận biết bằng cấu hình DeX của Samsung, chế độ bàn (UI_MODE_TYPE_DESK) hoặc màn hình không phải màn chính; dự phòng: con trỏ chính là chuột và cửa sổ rộng từ 1024 điểm. Rút màn hình ngoài tự về giao diện cảm ứng, tài liệu giữ nguyên.'],
 ['Gập nửa máy (Flex Mode)','Nửa trên là tài liệu, nửa dưới là bảng lệnh của thẻ đang chọn (phông, cỡ chữ, lưới nút lớn, kiểu, thu phóng và cỡ giao diện).'],
],[2400,7392])
P('Bản thiết kế đã duyệt: https://claude.ai/artifact/A54nTiNb25ZZrsbVBiZi8G. Màn ngoài và máy dạng thanh giữ bố cục điện thoại (thanh thẻ dưới đáy, bảng lệnh trượt lên). Chỉ sửa mã và đẩy nhánh; dựng gói di động 1.0.6 khi người dùng báo build bản di động.')
P('Danh sách, đánh số, thụt lề và chọn chữ bằng chạm (dự thảo 3.22)',b=True)
P('Góp ý 19/12/2026: chạm đúp chỉ chọn đúng một chỗ, không có điểm đầu/cuối để kéo; chạm giữ hiện lệnh không đúng ngữ cảnh; sau khi chuyển tệp vuốt thanh lệnh lại thành phóng cả giao diện; đầu dòng, đánh số, kéo thụt lề khó và rối. Người dùng yêu cầu thao tác đơn giản, rõ ràng và GIỐNG NHAU giữa bản máy tính và bản di động.')
T(['Thành phần','Cách làm'],[
 ['Chọn chữ bằng chạm','Chạm đúp chọn một từ, chạm ba lần chọn cả đoạn, kèm HAI tay cầm đầu/cuối (giọt nước màu nhấn) để kéo mở rộng/thu hẹp vùng chọn; chạm nhẹ lên vùng đang bôi đen không mở menu.'],
 ['Chạm giữ','Giữ trên vùng đang bôi đen: giữ nguyên vùng và mở lệnh cho vùng đó; giữ trên từ khác: chọn từ đó rồi mới mở lệnh; giữ ở chỗ trống: đặt con trỏ tại đó.'],
 ['Khóa phóng giao diện','Hai ngón ở bất kỳ đâu (kể cả trang chủ, lúc chuyển tệp) không bao giờ phóng cả giao diện; WebView tắt thu phóng riêng, cỡ chữ hệ thống không làm tài liệu khác bản máy tính.'],
 ['Thẻ Danh sách','Thẻ ngữ cảnh (như thẻ Bảng) hiện khi con trỏ trong danh sách, ở cả Ribbon máy tính lẫn hàng lệnh di động, cùng lệnh, cùng thứ tự: Kiểu dấu (• ◦ ▪ – ✓ ➤), Kiểu số (1. 1) a. a) i. I.), Lên cấp/Xuống cấp (Tab/Shift+Tab), Đánh số lại từ 1, Tiếp tục số phía trên, Bắt đầu từ − n +, Vị trí dấu và Chữ cách dấu − / + bước 0,25 cm (áp dụng cho cả danh sách), Bỏ danh sách.'],
 ['Tay nắm kéo cấp','Tay nắm ⋮⋮ trước dấu đầu dòng của mục đang đứng; kéo ngang mỗi nấc 1,27 cm = một cấp, có vạch và chữ “Cấp n” báo trước; nhiều mục bôi đen thì đổi cấp cả nhóm. Dùng chung chuột và ngón tay.'],
 ['Điện thoại','Hàng lệnh dưới đáy giữ 4 lệnh hay dùng (Đầu dòng, Đánh số, Lên cấp, Xuống cấp) và nút Thêm mở bảng trượt đủ lệnh của thẻ Danh sách.'],
],[2400,7392])
P('Bản thiết kế đã duyệt (19/12/2026 12:01): https://claude.ai/artifact/NYVMnCDQAGPD8iRxQByUvS.')
P('Bôi đen nhiều ô bằng ngón tay trong Sheet (dự thảo 3.24)',b=True)
P('Yêu cầu 26/12/2026: bản di động chỉ chọn được từng ô; cần chọn nhiều ô như Excel trên điện thoại – đặt ngón vào góc dưới phải của ô đang chọn rồi kéo. Mức ưu tiên: P1.')
T(['Thành phần','Cách làm'],[
 ['Hai chấm tròn','Chạm một ô: chấm tròn hiện ở góc trên trái và góc dưới phải của vùng chọn. Kéo một chấm thì góc đối diện đứng yên, vùng nới hoặc thu theo ngón; chạm vào ô gộp thì lấy trọn ô gộp. Cỡ chấm không đổi theo mức thu phóng trang tính.'],
 ['Tự cuộn','Kéo chấm tới sát mép lưới thì lưới tự cuộn, càng sát mép càng nhanh; thả ngón thì ô cuối hiện trọn. Kéo ngón ở chỗ khác vẫn là cuộn trang như cũ.'],
 ['Cả cột, cả hàng','Chạm tiêu đề cột hoặc số hàng: hai chấm nằm trên tiêu đề, kéo để chọn thêm cột/hàng liền kề.'],
 ['Trong công thức','Đang gõ công thức: chạm ô rồi kéo chấm để đưa cả vùng vào công thức, ví dụ =SUM(C2:C6).'],
 ['Thao tác khác giữ nguyên','Chạm giữ trong vùng mở menu cho cả vùng; chạm hai lần vào ô để sửa. Ô vuông điền chuỗi của bản máy tính không hiện trên màn cảm ứng, dùng lệnh Điền trên thẻ Trang đầu.'],
],[2400,7392])

P('Thao tác kéo bằng ngón tay trong cả ba ứng dụng (dự thảo 3.25)',b=True)
P('Yêu cầu 26/12/2026: vận hành thử các thao tác trên bản di động, có lỗi thì rà lại cả bản máy tính. Mức ưu tiên: P1.')
T(['Thành phần','Cách làm'],[
 ['Writer','Kéo để dời, đổi cỡ, xoay ảnh và hình; kéo vạch cột của bảng. Vạch hàng cần giữ ngón khoảng 0,3 giây rồi kéo để không lẫn với cuộn trang. Kéo xong màn hình đứng yên.'],
 ['Sheet','Chọn cột hoặc hàng thì có thêm vạch đôi trên tiêu đề: kéo để đổi rộng cột, cao hàng; chạm hai lần để tự vừa nội dung. Biểu đồ, ảnh, bộ lọc trực quan kéo dời được.'],
 ['Slide','Trang chiếu vừa màn hình khi có dải trang thu nhỏ. Khi trình chiếu, vuốt ngang để chuyển trang. Menu của trang thu nhỏ có Dời lên trước, Dời ra sau.'],
 ['Hộp thoại','Kéo thanh tiêu đề để dời hộp. Trên màn hẹp, hộp nhiều cột dàn lại thành một cột, không phải cuộn ngang.'],
 ['Cắt, Sao chép, Dán (cả bản máy tính)','Đang chọn chữ thì lệnh trên thanh lệnh và menu tác động lên chữ, giống Ctrl+X, Ctrl+C, Ctrl+V; không cắt cả trang chiếu, không sinh khung mới.'],
],[2400,7392])
P('Bỏ thanh màu phía trên, hai nút chỉnh cỡ ở thanh dưới (dự thảo 3.26)',b=True)
P('Yêu cầu 26/12/2026: nút chỉnh cỡ trang che ô ghi chú của Slide; thanh màu phía trên có nhiều nút trùng chức năng. Mức ưu tiên: P1.')
T(['Thành phần','Cách làm'],[
 ['Hàng thẻ tệp','Hoàn tác, Làm lại, Tìm nằm bên phải, luôn đứng yên khi vuốt các thẻ tệp. Màn ngoài có thêm nút Lưu, nút Trang chủ chỉ còn biểu tượng.'],
 ['Nút đã bỏ','Ba chấm và Chia sẻ (có trong Tệp), mũi tên quay về (có Trang chủ), dòng Đã lưu. Tệp chưa lưu có dấu chấm cạnh tên trên thẻ tệp.'],
 ['Nút cỡ trang','Ghi phần trăm hiện tại ở thanh dưới. Chạm vào mở bảng: trừ, cộng, Vừa màn hình, 100%, 150%. Chụm hai ngón vẫn phóng trang như cũ.'],
 ['Nút cỡ giao diện','Ghi Aa và phần trăm, cạnh nút cỡ trang. Bảng có A−, A+, Mặc định, 110%, 125%; cỡ vượt màn hình bị khóa. Màn ngoài nay cũng chỉnh được cỡ giao diện.'],
 ['Đóng bảng','Chạm ra ngoài hoặc chạm lại nút. Khi đóng không nút nào nằm đè lên trang, ghi chú, thẻ trang tính.'],
],[2400,7392])
P('Bản thiết kế đã duyệt (26/12/2026 19:03): https://claude.ai/artifact/WVZM4aSKhQvcdZWmQ5nzTq.')
P('Nút khóa bàn phím trên trang (dự thảo 3.27)',b=True)
P('Yêu cầu 27/12/2026: trên điện thoại chủ yếu để xem tệp, nhưng chạm vào chữ là bàn phím hiện lên. Cần khóa bàn phím, lúc nào gõ mới mở. Mức ưu tiên: P1. Áp dụng cho Writer, Sheet, Slide ở điện thoại, màn trong máy gập và máy tính bảng; cắm màn hình ngoài (DeX) dùng bàn phím rời nên không có nút này.')
T(['Thành phần','Cách làm'],[
 ['Nút nổi','Nút tròn ở góc dưới bên phải trang, biểu tượng bàn phím kèm ổ khóa. Ở Sheet nằm trên hàng thẻ trang tính; ở Slide nằm trên ô ghi chú và dải trang thu nhỏ.'],
 ['Đang khóa','Nền trắng, ổ khóa đóng. Chạm vào chữ chỉ đặt con trỏ, bàn phím không hiện. Vẫn cuộn, bôi đen, sao chép, dùng lệnh trên thanh lệnh. Vài lần chạm đầu có dòng nhắc “Chạm nút này để gõ chữ”.'],
 ['Đang mở','Nền tô màu ứng dụng, ổ khóa mở. Bàn phím hiện ngay tại con trỏ, nút nằm ngay phía trên bàn phím. Ở Sheet mở luôn ô đang chọn để sửa. Chạm lần nữa thì bàn phím ẩn và khóa lại.'],
 ['Trạng thái ban đầu','Mở tệp có sẵn: khóa. Tạo tệp mới: mở, gõ được ngay. Mỗi tệp đang mở giữ trạng thái riêng.'],
 ['Không bị khóa','Ô tìm kiếm, hộp tên ô, hộp thoại, ngăn nhận xét vẫn hiện bàn phím như thường. Bàn phím rời (Bluetooth) vẫn gõ được khi đang khóa.'],
],[2400,7392])
P('Bản thiết kế đã duyệt (27/12/2026 17:05): https://claude.ai/artifact/1aR2gEWwGSbnSCXsCVxjhC.')
P('Chế độ tập trung chỉ để đọc (dự thảo 3.30)',b=True)
P('Yêu cầu 29/12/2026: chế độ tập trung về bản chất chỉ để đọc nên nhường hết màn hình cho nội dung, không cần các thanh chức năng. Mức ưu tiên: P1. Áp dụng cho Writer trên mọi màn hình cảm ứng: màn ngoài dọc và ngang, màn trong máy gập, máy tính bảng. Cắm màn hình ngoài (DeX) giữ như bản máy tính. Thay cho cách thu thành hai nút ở dự thảo 3.29.')
T(['Thành phần','Cách làm'],[
 ['Màn hình','Chỉ có trang tài liệu và nút Thoát ở góc trên bên phải. Không có hàng thẻ tệp, thanh lệnh, thanh trạng thái, nút bàn phím.'],
 ['Thao tác được phép','Vuốt để cuộn; chụm hai ngón để phóng to, thu nhỏ trang.'],
 ['Chạm vào trang','Không đặt con trỏ, không bôi đen, không mở menu, không gọi bàn phím.'],
 ['Vùng giờ, pin','Trong suốt, văn bản cuộn qua phía sau. Chữ giờ, pin tự đổi màu tối khi nền trang sáng. Đầu trang đầu tiên vẫn chừa chỗ để không bị che khi chưa cuộn.'],
 ['Thoát','Chỉ chạm Thoát mới ra khỏi chế độ tập trung; các thanh trở lại như trước.'],
],[2400,7392])
H2('7.11. Mật khẩu mở tệp và mật khẩu sửa như Office (dự thảo 3.23)')
P('Yêu cầu 19/12/2026: P.Office chưa mở được tệp có đặt mật khẩu; cần đọc được tệp có mật khẩu và đặt được mật khẩu bảo vệ tệp tương tự Microsoft Office. Mức ưu tiên: P1 (làm ngay, đưa vào bản chạy thử kế tiếp khi người dùng báo build). Áp dụng chung cho Writer, Sheet, Slide; lõi mã hóa dùng chung ở bản máy tính và bản di động.')
T(['Thành phần','Cách vận hành (theo Microsoft 365 bản Windows)'],[
 ['Mở tệp có mật khẩu','Tệp .docx/.xlsx/.pptx có mật khẩu là tệp ghép chứa EncryptionInfo và EncryptedPackage. Khi mở hiện hộp “Mật khẩu” (“Nhập mật khẩu để mở tệp ‹tên›”, ô mật khẩu che ký tự, OK/Hủy); sai mật khẩu báo “Mật khẩu bạn cung cấp không đúng” và hỏi lại; Hủy thì không mở. Đọc được cả ba kiểu mã hóa của Office: Agile (Office 2010 trở đi, AES-256, SHA-512 lặp 100.000 lần), Standard (Office 2007, AES-128) và RC4 CryptoAPI; kiểm tra tính toàn vẹn (HMAC) như Office.'],
 ['Tệp 97–2003 có mật khẩu','.doc (RC4, RC4 CryptoAPI), .xls (RC4, RC4 CryptoAPI – kể cả mật khẩu mặc định VelvetSweatshop của sổ chỉ bảo vệ cấu trúc), .ppt (RC4 CryptoAPI): giải mã rồi mở như tệp 97–2003 thường; khi lưu ghi ra tệp mới .docx/.xlsx/.pptx giữ mật khẩu mở.'],
 ['Mã hóa bằng mật khẩu','Tệp › Thông tin › Bảo vệ tài liệu (Writer) / Bảo vệ sổ làm việc (Sheet) / Bảo vệ bản trình bày (Slide) › Mã hóa bằng mật khẩu: hộp “Mã hóa tài liệu” – nhập mật khẩu, rồi “Xác nhận mật khẩu” nhập lại; lời nhắc mất mật khẩu thì không khôi phục được. Thẻ Bảo vệ ở trang Thông tin tô vàng “Cần có mật khẩu để mở tài liệu này”. Ghi theo mã hóa Agile như Office 2016–365 (AES-256-CBC, SHA-512, muối ngẫu nhiên, khối 4096 byte, HMAC toàn vẹn) – Office, LibreOffice và P.Office đều mở được.'],
 ['Gỡ mật khẩu','Như Office: mở lại hộp Mã hóa bằng mật khẩu, xóa trống ô mật khẩu, OK rồi Lưu – tệp trở lại thành tệp thường. Lưu thành › Tùy chọn chung xóa trống cũng gỡ.'],
 ['Tùy chọn chung khi Lưu thành','Trang Lưu thành tệp mới có nút “Công cụ › Tùy chọn chung…”: Mật khẩu để mở, Mật khẩu để sửa, ô “Khuyên mở ở chế độ chỉ đọc”; OK hỏi xác nhận lại từng mật khẩu như Office. Mật khẩu sửa không mã hóa tệp: Writer ghi w:writeProtection (băm SHA-512 theo cách của Word), Sheet ghi fileSharing (SHA-512, 100.000 lần), Slide ghi p:modifyVerifier.'],
 ['Mở tệp có mật khẩu sửa','Hộp “Mật khẩu” thứ hai: “‹tên› được ‹tác giả› bảo vệ. Nhập mật khẩu để có quyền ghi, hoặc mở chỉ đọc” – nút Chỉ đọc, OK, Hủy. Chỉ đọc: thanh tiêu đề ghi “(Chỉ đọc)”, vẫn sửa được nhưng Lưu buộc lưu thành tệp mới (không ghi đè) như Word/Excel. Tệp “Khuyên mở chỉ đọc” thì hỏi Có (mở chỉ đọc) / Không.'],
 ['Giữ nguyên khi lưu','Tệp mở bằng mật khẩu thì Lưu ghi lại đúng mật khẩu đó (mã hóa lại); mật khẩu sửa và khuyên chỉ đọc của tệp gốc được giữ. Tự lưu phục hồi không ghi bản rõ ra đĩa khi tài liệu có mật khẩu mở.'],
 ['Kiểm thử','Tệp mã hóa bởi công cụ chuẩn (msoffcrypto-tool) và tệp mẫu Office thật (Apache POI test-data) cho cả Agile, Standard, RC4; tệp do P.Office mã hóa được công cụ ngoài giải mã ra đúng nội dung; kịch bản giao diện: mở có mật khẩu, sai mật khẩu, Hủy, đặt – lưu – mở lại, gỡ mật khẩu, mật khẩu sửa và chế độ Chỉ đọc ở cả ba ứng dụng.'],
],[2400,7392])

H2('7.12. Cấp phép dùng thử bằng mã kích hoạt trực tuyến (dự thảo 3.28)')
P('Yêu cầu 27/12/2026: phát hành bản thử nghiệm cho nhân viên, không để phát tán rộng; có giấy phép thì được sửa tệp, chưa có thì vẫn mở và đọc được. Người dùng chọn cách cấp mã cá nhân kích hoạt trực tuyến.')
P('Quy tắc cấp phép',b=True)
BL([
 'Mã cá nhân: mỗi nhân viên một mã, gắn với họ tên; mỗi mã dùng trên tối đa 2 thiết bị.',
 'Thời hạn: 30 ngày kể từ ngày cấp, gia hạn được; người quản lý thu hồi mã hoặc gỡ một thiết bị bất cứ lúc nào.',
 'Kiểm tra lại: ứng dụng hỏi máy chủ mỗi ngày một lần khi có mạng, nên thu hồi có hiệu lực trong một ngày; ngoại tuyến tối đa 14 ngày, quá hạn thì chuyển về chế độ xem cho tới khi có mạng.',
 'Đang sửa dở mà giấy phép hết hạn: vẫn sửa và lưu được cho tới khi đóng ứng dụng, tối đa 24 giờ. Bị thu hồi thì cũng theo quy tắc này để không mất nội dung.',
])
P('Hai chế độ của ứng dụng',b=True)
T(['Việc','Có giấy phép','Chế độ xem (chưa có, hết hạn, bị thu hồi)'],[
 ['Mở tệp, cuộn, thu phóng, tìm, dẫn hướng','Được','Được'],
 ['Trình chiếu, in, xuất PDF, sao chép chữ','Được','Được'],
 ['Gõ, dán, định dạng, chèn, xóa','Được','Khóa; lệnh trên thanh lệnh mờ đi'],
 ['Tạo tệp mới, dùng mẫu','Được','Khóa; hiện hộp nhập mã'],
 ['Lưu, Lưu thành, Tự lưu','Được','Khóa'],
],[4592,2100,3100])
BL([
 'Dải thông báo: dưới thanh lệnh có dòng "Chế độ xem" và nút Nhập mã kích hoạt.',
 'Hộp nhập mã: nhập mã, bấm Kích hoạt; hiện tên người được cấp, ngày hết hạn, số thiết bị đã dùng. Lỗi ghi rõ: mã sai, hết hạn, đủ thiết bị, không có mạng.',
 'Tên người được cấp: hiện ở Trang chủ và hộp Giới thiệu, dạng "Bản thử nghiệm cấp cho …".',
])
P('Cách kiểm tra',b=True)
BL([
 'Máy chủ cấp phép: chạy trên Cloudflare, có trang quản lý để tạo, gia hạn, thu hồi mã. Chỉ lưu tên, email (nếu nhập), mã băm thiết bị và lần dùng gần nhất; không nhận nội dung hay tên tệp.',
 'Giấy phép ký số: máy chủ ký bằng khóa riêng Ed25519; ứng dụng chỉ giữ khóa công khai nên không tự tạo được giấy phép. Giấy phép gắn với thiết bị, chép sang máy khác không dùng được.',
 'Ba lớp khóa: giao diện khóa thao tác sửa; lớp lưu tệp từ chối; phần lõi Rust từ chối ghi tệp. Bản di động khóa thêm đường ghi tệp qua hệ thống Android.',
 'Đồng hồ máy: vặn lùi giờ quá 1 ngày so với lần dùng trước thì phải kiểm tra lại qua mạng.',
 'Giới hạn: người có chuyên môn và mã nguồn vẫn có thể dựng bản bỏ kiểm tra, nên kho mã phải để riêng tư. Các bản đã phát hành trước đó không có phần cấp phép.',
])

# ---------------- 8 KIẾN TRÚC ----------------
H1('8. Kiến trúc và công nghệ định hướng')
IMG('rId9','personal_office_architecture.png',3188880)
CAP('Hình 6. Sơ đồ kiến trúc logic')
T(['Lớp','Công nghệ/giải pháp định hướng','Ghi chú'],[
 ['Desktop','Tauri 2.13 (Rust) + WebView hệ điều hành; plugin dialog, fs, opener; xcap chụp màn hình','Đã làm (3.12): Mục 7.7 – cửa sổ thật, menu, liên kết đuôi tệp, kéo thả, nhiều cửa sổ, hỏi khi đóng; gói .dmg/.msi/.exe/.AppImage/.deb. 3.13: danh sách máy in và phông của hệ điều hành, in thẳng, xuất PDF một bước (Mục 7.8).'],
 ['Dựng và phát hành','GitHub Actions: build.yml (kiểm thử toàn bộ mỗi lần đẩy mã), release.yml (tauri-action dựng ba hệ điều hành, tải lên GitHub Release khi đẩy nhãn v*)','Đã làm (3.12); ký số và công chứng khi chốt bản cuối.'],
 ['UI','React + TypeScript','Giao diện Ribbon và các vùng biên tập.'],
 ['Khung Ribbon dùng chung','Thư viện thành phần riêng; khai báo tab/nhóm/lệnh bằng cấu hình','Một nguồn lệnh cho Ribbon, menu, phím tắt, KeyTips và ô tìm lệnh.'],
 ['Biểu tượng, thiết kế','Hệ thống thiết kế (design system) + bộ biểu tượng SVG riêng','Kiểm tra giấy phép nếu dùng bộ biểu tượng mã nguồn mở.'],
 ['Native/System','Rust','File system, font, clipboard, in ấn, mã hóa tệp và tác vụ hệ thống.'],
 ['Writer','Bộ máy soạn thảo riêng (React) + bộ đọc/ghi DOCX riêng (JSZip + XML)','Đã chọn (3.4): không dùng TipTap/ProseMirror để chủ động bảng, phân trang, theo dõi thay đổi và giữ nguyên phần DOCX chưa hỗ trợ. Làm ở Đợt 2.'],
 ['Sheet','Bộ máy lưới riêng (lưới ảo, kích thước động) + bộ đọc/ghi XLSX riêng (JSZip + XML)','Đã chọn và chạy thử ở Đợt 1 (3.4): không dùng Univer (giấy phép, kích thước); đọc/ghi theo bảng ánh xạ Mục 5.16; phần chưa hỗ trợ giữ nguyên khi lưu.'],
 ['Slide','React + SVG/Canvas + bộ đọc/ghi PPTX riêng (JSZip + XML)','Đã làm (3.6): Mục 6.14.'],
 ['Lớp tệp dùng chung','files.ts: hộp thoại mở/lưu của hệ điều hành (Tauri dialog + fs khi đóng gói; File System Access API hoặc tải xuống khi chạy trên trình duyệt), danh sách Gần đây, kéo thả tệp','Đã làm ở Đợt 1 (3.4); Writer/Slide nối vào ở Đợt 2–3.'],
 ['Kiểm thử tự động','Vitest (đơn vị, jsdom) + Playwright (giao diện, Chromium); kiểm tra tệp ghi ra bằng openpyxl/python-docx/python-pptx và LibreOffice; chạy trong GitHub Actions mỗi lần đẩy mã','Đã làm ở Đợt 1 (3.4); mọi đợt sau phải kèm kiểm thử trước khi đánh dấu xong.'],
 ['Di động','Tauri 2 mobile (Android: Kotlin + WebView; iOS: Swift + WKWebView) dùng chung lõi ui/','Dự thảo 3.20: đang làm – Mục 7.10, giao diện màn trong thiết kế lại; Android chạy thử trước, iOS qua TestFlight.'],
 ['Biểu đồ dùng chung','Bộ máy biểu đồ chung cho ba ứng dụng (writer/chart + ooxml/chart-xml)','Đã làm (3.10): đọc/ghi DrawingML Chart trong XLSX (liên kết vùng nguồn), DOCX, PPTX; giữ nguyên phần gốc khi không sửa (Mục 7.3).'],
 ['Chính tả','Đã chọn (3.8): bộ kiểm tra riêng theo luật cấu tạo âm tiết tiếng Việt + từ điển người dùng (Mục 7.1); Hunspell cho tiếng Anh để P2.','Không phụ thuộc từ điển ngoài, không vướng giấy phép.'],
 ['PDF','Lõi in dùng chung (shell/print.ts) + bộ máy in của WebView','Đã làm (3.10): trang in dựng từ bố cục thật, @page đúng khổ; trên web chọn “Lưu thành PDF” trong hộp thoại in, bản cài đặt xuất PDF một bước không qua hộp thoại in (3.13, Mục 7.8); dấu trang PDF theo đề mục để P2 (Mục 7.2, 7.7).'],
 ['Kiểm thử toàn bộ (Đợt 5)','sweep.spec (duyệt mọi lệnh), compat-suite.test (42 tệp mở – lưu – mở lại), perf.spec (đo hiệu năng theo Mục 9); chạy cùng npm test và trên GitHub Actions','Đã làm (3.11): Mục 7.6; mọi lệnh P1 chạy không lỗi, 42/42 tệp đạt, hiệu năng đạt Mục 9 trên máy kiểm thử.'],
],[1900,3800,4092])
P('Tình trạng lựa chọn công nghệ (dự thảo 3.4): các dòng ghi "Đã chọn" đã được thử nghiệm bằng mã thật trong Đợt 1 (Mục 10) với tệp XLSX mẫu nhiều thành phần (kiểu, công thức, gộp ô, cố định ngăn, lọc, định dạng có điều kiện, xác thực, ghi chú, liên kết, bảo vệ, bảng, biểu đồ, thiết lập in) và vòng tròn mở – sửa – lưu – mở lại bằng openpyxl và LibreOffice không lỗi. Tauri 2 vẫn là phương án đóng gói, chỉ thực hiện ở Đợt 6 sau khi kiểm thử toàn bộ theo quyết định 15/12/2026. Các dòng còn lại (biểu đồ, chính tả, PDF) giữ nguyên là định hướng, chốt khi làm đến.')

# ---------------- 9 PHI CHỨC NĂNG ----------------
H1('9. Yêu cầu phi chức năng và tiêu chí chất lượng')
T(['Tiêu chí','Mục tiêu sơ bộ/điều kiện kiểm thử'],[
 ['Khởi động','Mục tiêu ≤ 3 giây trên cấu hình tham chiếu; đo từ lúc mở đến khi sẵn sàng.'],
 ['Mở tài liệu','Mục tiêu ≤ 2 giây với tài liệu chuẩn kích thước vừa phải; quy định rõ bộ dữ liệu kiểm thử.'],
 ['Phản hồi giao diện','Chuyển tab Ribbon, mở menu, hộp thoại ≤ 100 ms; gõ phím không trễ nhận thấy trên tài liệu 100 trang.'],
 ['Lưu và tự lưu','Không khóa giao diện; mặc định tự lưu mỗi 30 giây, cho phép cấu hình.'],
 ['Phục hồi','Có bản nháp/khôi phục sau sự cố; không ghi đè âm thầm lên bản gốc.'],
 ['Offline','Các chức năng tạo, sửa, lưu, in cơ bản không cần Internet.'],
 ['Font','Dùng font hệ thống; giữ tên font và thuộc tính; cảnh báo nếu thiếu font.'],
 ['Gõ tiếng Việt','Không lỗi mất dấu, lặp ký tự với Telex/VNI qua các bộ gõ phổ biến trong mọi vùng nhập.'],
 ['Khả năng truy cập','Thao tác đầy đủ bằng bàn phím (KeyTips, Tab), tương phản đủ, hỗ trợ trình đọc màn hình ở mức cơ bản.'],
 ['Hiển thị','Ribbon thích ứng từ 1024 px; tỷ lệ hiển thị 100–200%; giao diện sáng/tối.'],
 ['Bảo mật','Mã hóa tệp tương thích chuẩn OOXML; không thực thi macro VBA (giữ nguyên trong tệp nếu có thể và cảnh báo người dùng).'],
 ['Tương thích','Đối chiếu mở–sửa–lưu qua lại với Microsoft Office; ghi nhận sai lệch bố cục.'],
 ['Ổn định','Kiểm thử tài liệu dài, bảng nhiều trang, workbook nhiều sheet và slide nhiều đối tượng.'],
],[2400,7392])
P('Các con số hiệu năng là mục tiêu ban đầu, cần xác nhận bằng kiểm thử trên cấu hình máy tham chiếu và bộ tài liệu chuẩn; không áp dụng tuyệt đối cho mọi máy.')

P('Kết quả đo thực tế ở Đợt 5 (dự thảo 3.11) ghi ở Mục 7.6: mở tài liệu vừa phải 0,15–0,45 giây; chuyển tab Ribbon 33–38 ms; gõ phím trên văn bản 100 trang 0,13 giây (dự thảo 3.13: 0,05 giây, Mục 7.8); bảng 100.000 ô mở 0,3 giây, lưu 3 giây không khóa giao diện; bài 100 trang chiếu mở 0,13 giây. Đo lại trên cấu hình tham chiếu khi có bản cài đặt Tauri (Đợt 6).')

# ---------------- 10 LỘ TRÌNH ----------------
H1('10. Lộ trình triển khai')
T(['Giai đoạn','Công việc chính','Ước tính'],[
 ['1. Khảo sát & thiết kế','Chốt SRS và danh sách P1/P2/P3; thiết kế UI/UX Ribbon, hệ thống thiết kế, bộ biểu tượng; kiến trúc; thử nghiệm đọc/ghi DOCX, XLSX, PPTX.','4–6 tuần'],
 ['2. Nền tảng dùng chung','Khung Ribbon, trang Tệp, thanh truy cập nhanh, ô tìm lệnh, phím tắt, hộp thoại chung; Office Center lõi; font, clipboard, tự lưu, chính tả; bộ máy biểu đồ.','6–8 tuần'],
 ['3. P.Office Writer (P1)','Soạn thảo; Paragraph; Styles; bảng; bố cục trang, viền trang; tham chiếu; vẽ hình; chế độ xem, xem trước và in; nhận xét và theo dõi thay đổi; DOCX/PDF; kiểm thử.','16–18 tuần'],
 ['4. P.Office Sheet (P1)','Lưới bảng tính; công thức và thư viện hàm P1; định dạng; dữ liệu; biểu đồ; chế độ xem trang in, thiết lập trang, in nhiều trang tính, nhóm trang tính; cố định ngăn; bảo vệ; XLSX/PDF.','12–14 tuần'],
 ['5. P.Office Slide (P1)','Slide; Slide Master và bố cục; Phần; đối tượng; theme; chuyển tiếp có tùy chọn; hiệu ứng và ngăn hiệu ứng; trình chiếu, công cụ khi trình chiếu, người thuyết trình; đầu/chân trang; PPTX/PDF (Mục 6.7–6.12).','10–12 tuần'],
 ['6. Tích hợp & phát hành 1.0','Office Center; mẫu; hiệu năng; bảo mật; kiểm thử tương thích; cài đặt; nghiệm thu.','4–6 tuần'],
 ['7. Các bản 1.x (P2)','Trộn thư, so sánh tài liệu; PivotTable, mảng động, sparkline; sơ đồ, đường chuyển động, âm thanh/video; tùy biến Ribbon.','12–16 tuần'],
],[2300,5992,1500])
P('Tổng tiến độ sơ bộ: khoảng 12–15 tháng cho bản 1.0 (phạm vi P1) với nhóm phát triển nhỏ có kinh nghiệm, trong đó giai đoạn 3, 4, 5 chạy song song một phần sau khi hoàn thành nền tảng dùng chung; thêm khoảng 3–4 tháng cho các chức năng P2. Dự thảo 2.9 tăng giai đoạn 5 (Slide) thêm khoảng 2 tuần do chi tiết hóa Slide Master, hiệu ứng và công cụ trình chiếu; phần tăng này nằm trong khoảng chạy song song nên tổng tiến độ giữ nguyên. So với dự thảo 1.0 (7–10 tháng), thời gian tăng do phạm vi chức năng và khung giao diện được mở rộng. Thời gian có thể tăng nếu yêu cầu tương thích DOCX/XLSX/PPTX ở mức cao.')

H2('10.1. Kế hoạch triển khai theo đợt (quyết định 15/12/2026)')
P('Người dùng quyết định ngày 15/12/2026: xây dựng toàn bộ phạm vi bản 1.0 (các mục P1), kiểm thử toàn bộ chức năng bằng bộ kiểm thử tự động, rồi mới đóng gói file chạy thử; cấp phép bản quyền chỉ làm khi chốt bản cuối cùng. Lộ trình chia 6 đợt, tiến độ ghi trong tệp KE_HOACH_TRIEN_KHAI.md trên kho mã và cập nhật vào kế hoạch này sau mỗi đợt.')
T(['Đợt','Nội dung chính','Trạng thái (15/12/2026)'],[
 ['1. Nền tảng tệp, kiểm thử, Sheet XLSX','Lớp tệp dùng chung (mở/lưu/lưu thành, Gần đây theo tệp thật, kéo thả, trạng thái chưa lưu, hỏi khi đóng tab); bộ kiểm thử Vitest + Playwright chạy trong GitHub Actions; Sheet lưới ảo và kích thước động; bộ đọc/ghi XLSX riêng theo Mục 5.16; thanh thông tin thành phần chưa hỗ trợ; giữ nguyên biểu đồ, bảng, phần chưa hỗ trợ khi lưu lại.','Xong phần lõi: 5 kiểm thử đơn vị XLSX và 2 kịch bản giao diện đạt. Còn lại chuyển sang Đợt 4: định dạng số tùy chỉnh đầy đủ, hàm P1 còn thiếu, bộ 30 tệp tương thích.'],
 ['2. Writer DOCX và chia trang thật','Bộ đọc/ghi DOCX riêng (đoạn, run, kiểu, đánh số, bảng, ảnh, đầu/chân trang, section, chú thích, mục lục, nhận xét, theo dõi thay đổi, liên kết, dấu trang, trường); giữ nguyên phần chưa hỗ trợ; chia trang theo dòng; chế độ tương thích Word (Mục 4.31); kiểm thử bằng python-docx/LibreOffice.','Xong (3.5): Mục 4.32, 4.33; 4 kiểm thử đơn vị DOCX + 2 kịch bản giao diện (mở–sửa–lưu DOCX, chia trang) đạt. Còn lại chuyển Đợt 4: chia bảng theo hàng, nhiều cột, chế độ tương thích Word đầy đủ.'],
 ['3. Slide PPTX','Bộ đọc/ghi PPTX riêng (master/layout/theme, hình, hộp văn bản, ảnh, bảng, chuyển tiếp, hiệu ứng cơ bản, ghi chú, phần, kích thước slide); kiểm thử bằng python-pptx/LibreOffice.','Xong (3.6): Mục 6.14; 3 kiểm thử đơn vị PPTX + 1 kịch bản giao diện (mở–sửa–lưu PPTX) đạt; tổng cộng 12 kiểm thử đơn vị + 5 kịch bản giao diện. Còn lại chuyển Đợt 4: sửa bảng/biểu đồ trong slide, xuất PDF.'],
 ['4. Các mục P1 còn lại','Sheet: chia cửa sổ, nhóm cột, tab Vẽ, AutoSave, sắp xếp nhiều cấp; Writer: trộn thư, chính tả tiếng Việt, các lệnh còn báo "sẽ có trong bản dựng sau"; Slide: người thuyết trình, xuất PDF; dùng chung: in/xuất PDF thật, biểu đồ, mẫu NĐ 30/2020, tự lưu và phục hồi.','Xong (3.10): 4a Sheet (3.7), 4b Writer (3.8), 4c Slide (3.9), 4d dùng chung (3.10: in/xuất PDF thật, biểu đồ ghi XLSX/DOCX, mẫu NĐ 30/2020, tự lưu phục hồi). Tổng 34 kiểm thử đơn vị + 11 kịch bản giao diện đạt. Trộn thư là P2 (Mục 4.8), không thuộc đợt này.'],
 ['5. Kiểm thử toàn bộ','Playwright đi qua mọi lệnh Ribbon, menu chuột phải, hộp thoại của ba ứng dụng; bộ 30+ tệp tương thích; hiệu năng theo Mục 9.','Xong (3.11): 1.686 lượt bấm không lỗi; 42/42 tệp tương thích; hiệu năng đạt Mục 9; sửa 7 lỗi tệp và thuật toán chia trang (Mục 7.6)'],
 ['6. Đóng gói và bàn giao','Tauri 2 (cửa sổ thật, menu, liên kết đuôi tệp, nhiều cửa sổ); GitHub Actions dựng gói macOS, Windows, Linux; hướng dẫn sử dụng; cấp phép bản quyền chỉ khi chốt bản cuối.','Xong (3.12): vỏ Tauri 2, release.yml dựng ba hệ điều hành, hướng dẫn sử dụng + phím tắt; bản 1.0.0 chạy thử (Mục 7.7). Cấp phép bản quyền và ký số: khi chốt bản cuối.'],
 ['7. Bản di động Android, iOS','Tauri 2 mobile; giao diện cảm ứng điện thoại và máy tính bảng; mở, xem, sửa vừa phải, lưu, chia sẻ, xuất PDF; job phát hành .apk/.aab và iOS (Mục 7.10).','Đang làm (3.19): Android chạy thử trước'],
],[2200,5192,2400])

# ---------------- 11 KIỂM THỬ ----------------
H1('11. Kiểm thử và nghiệm thu')
BL([
 'Giao diện: đủ tab, nhóm, lệnh theo bản đồ Ribbon; tab ngữ cảnh hiện đúng đối tượng; KeyTips và phím tắt; thu gọn Ribbon khi đổi kích thước cửa sổ; giao diện tối; tỷ lệ hiển thị 100–200%.',
 'Ký hiệu: chèn ký hiệu từ mọi nhóm Unicode và phông ký hiệu; Alt+X; tự sửa và phím tắt; ký hiệu hiển thị và xuất PDF đúng khi thiếu phông; lưu DOCX/XLSX/PPTX mở lại đúng trong Microsoft Office.',
 'Writer – vẽ hình: vẽ đủ các nhóm hình, đường nối bám hình, chữ trong hình, kiểu bao quanh văn bản, nhóm hình; lưu DOCX mở lại trong Word đúng vị trí, kích thước, màu và hiệu ứng.',
 'Writer – rà soát trong xem trước: chèn/trả lời/giải quyết nhận xét, sửa có theo dõi thay đổi, chấp nhận/từ chối ngay trong Xem trước khi in và Chế độ đọc; các thay đổi và nhận xét mở lại đúng trong Microsoft Word.',
 'Writer – xem và in: đối chiếu từng chế độ xem; bản xem trước khớp bản in và bản PDF; in phạm vi theo section, in hai mặt thủ công, nhiều trang/tờ, co theo khổ giấy; viền trang theo section (chỉ trang đầu, trừ trang đầu), trang bìa căn giữa dọc, mở lại đúng trong Microsoft Word.',
 'Writer – dự thảo 2.6: đủ 24 kiểu nét viền và bộ viền họa tiết, khung mẫu mở lại đúng trong Word; đổi chữ 5 chiều với tiếng Việt có dấu; mẫu lề, đầu/chân trang, số trang theo section; duyệt Trước/Sau, chấp nhận/từ chối từng thay đổi và theo bộ lọc; nút chọn bảng, dấu cộng chèn hàng/cột; Sheet cố định tại ô, hàng, cột và lưu vào XLSX.',
 'Writer – dự thảo 2.7: xem trước khi in vẫn nhận xét và duyệt thay đổi; biểu đồ, sơ đồ chèn và sửa lại được; sắp xếp đối tượng (ngắt chữ, lớp, căn, nhóm, xoay); hộp thoại Phông chữ, Đoạn văn, Tab; đánh số và mục lục tự cập nhật đúng số trang; mở DOCX của Word hiển thị đúng ở chế độ tương thích.',
 'Writer: font, Paragraph, tab stops, Styles, bảng nhiều trang, lặp hàng tiêu đề, header/footer theo section, số trang, ảnh, ngắt section, mục lục, chú thích, theo dõi thay đổi, trộn thư.',
 'Sheet – xem và in: ba chế độ xem; kéo ngắt trang; đủ tùy chọn bốn thẻ Thiết lập trang; chọn nhóm trang tính, đổi thiết lập trang/định dạng và kiểm tra áp dụng đúng cho mọi trang tính trong nhóm; in và xuất một PDF nhiều trang tính, số trang liên tục; mở lại trong Microsoft Excel giữ đúng thiết lập.',
 'Sheet – dự thảo 2.8: Name Box đi tới và đặt tên vùng; Dán đặc biệt có chuyển vị; Căn giữa qua vùng chọn, Co cho vừa ô; mã định dạng số tùy chỉnh; Đi tới đặc biệt; Bảng (Ctrl+T) có hàng tổng; nhóm hàng/cột thu gọn được; hàm tài chính cho kết quả khớp Excel; trạng thái tính tự động/thủ công.',
 'Sheet: kiểm tra từng hàm so với kết quả Microsoft Excel trên cùng bộ dữ liệu; tham chiếu ô; tính lại phụ thuộc; định dạng số; lọc/sắp xếp; định dạng có điều kiện; PivotTable; biểu đồ; bảo vệ; in nhiều trang.',
 'Slide: bố cục, Slide Master, font, ảnh, bảng, biểu đồ, theme, tỷ lệ slide, chuyển tiếp, hiệu ứng, trình chiếu và chế độ người thuyết trình hai màn hình.',
 'Slide – dự thảo 2.9: sửa Slide Master và bố cục, kiểm tra thay đổi áp dụng cho mọi slide dùng bố cục đó và mở lại đúng trong Microsoft PowerPoint; Phần (Section) thu gọn/đổi tên/di chuyển; chuyển tiếp với hướng, thời lượng, tự chuyển sau thời gian; hiệu ứng Khi bấm/Cùng lúc/Sau hiệu ứng trước, độ trễ, thứ tự trong ngăn hiệu ứng khớp khi trình chiếu; Chép hiệu ứng; bút, laser, lưới slide khi trình chiếu; trình chiếu lặp, ẩn slide; số slide và chân trang không hiện ở slide tiêu đề.',
 'Gõ tiếng Việt: Telex/VNI với các bộ gõ phổ biến trong văn bản, ô bảng tính, hộp văn bản, ô tìm kiếm và hộp thoại.',
 'Trao đổi định dạng: mở tệp mẫu bằng sản phẩm, chỉnh sửa, lưu lại rồi mở bằng Microsoft Office để đối chiếu.',
 'Kiểm thử sự cố: mất điện/đóng ứng dụng bất thường, file lớn, thiếu font, đường dẫn mạng gián đoạn và quyền truy cập tệp.',
 'Writer – dự thảo 3.5: mở tệp DOCX mẫu nhiều thành phần (python-docx) hiển thị đúng đề mục, chữ, danh sách, bảng gộp ô, ảnh, liên kết, nhận xét, theo dõi thay đổi, chú thích, section ngang, đầu/chân trang; lưu lại mở được bằng python-docx và LibreOffice, giữ hộp văn bản; tài liệu mới ghi ra có bìa, mục lục, danh sách nhiều cấp, bảng gộp, ảnh, chú thích, nhận xét đã giải quyết; chia trang: không dòng chữ nào nằm ngoài vùng chữ của trang, gõ vào đoạn bị tách không mất con trỏ.',
 'Sheet – dự thảo 3.7: mở sổ mẫu 2 (openpyxl) hiển thị ảnh, biểu đồ Excel ở ô giữ chỗ, chia 4 ngăn, nhóm cột B:C; thu gọn/mở nhóm cột; bỏ chia; chèn hộp kiểm và bấm đổi giá trị; sắp xếp 2 cấp; vẽ nét bằng bút; tăng cỡ chữ; lưu lại mở bằng openpyxl thấy 2 ảnh (ảnh gốc + nét vẽ), 1 biểu đồ, ô boolean, không còn pane; P.Office đọc lại đủ ảnh, nét vẽ, hộp kiểm, chia cửa sổ.',
 'Slide – dự thảo 3.9: bài mới chèn bảng 3×4, gõ ô, chèn hàng; chèn biểu đồ rồi đổi sang Tròn; đổi kích thước 4:3; đánh số nội dung; thay tất cả “Writer”; ngăn Chọn ẩn/hiện; liên kết hình tới trang; nhận xét mới; sao chép–dán trang; lưu PPTX → python-pptx đọc đúng bảng 4 hàng, biểu đồ tròn, tỷ lệ 4:3, hành động liên kết, phần nhận xét. Tệp mới 4:3 có bảng, 2 biểu đồ, nhận xét có trả lời, liên kết URL/trang, đối tượng ẩn: python-pptx, LibreOffice và P.Office đọc lại đúng; tệp mẫu mở ra sửa ô bảng và số liệu biểu đồ rồi lưu: bảng/biểu đồ mới đúng dữ liệu, tệp không sửa giữ nguyên phần gốc.',
 'Writer – dự thảo 3.8: gõ đoạn có lỗi chính tả, F7 báo đúng từ sai kèm ngữ cảnh và gợi ý, Thay sửa đúng chỗ; mở ngăn Kiểu và đổi đoạn sang Heading 2; thêm dấu trang; tham chiếu chéo tới đề mục chèn liên kết trong tài liệu và gắn neo; chèn danh mục bảng tự lập từ chú thích; ảnh Ngắt chữ › Hình vuông; tệp DOCX ghi ra có bookmark cho đề mục/chú thích/dấu trang, hyperlink neo, trường TOC \\c, ảnh neo wrapSquare; python-docx và LibreOffice mở được, P.Office đọc lại đủ.',
 'Slide – dự thảo 3.6: mở tệp PPTX mẫu (python-pptx, 6 slide) hiển thị đúng số slide, tiêu đề, nội dung hai cấp, hình khối và màu, hộp văn bản, ảnh, bảng/biểu đồ ở ô giữ chỗ, slide ẩn, 3 Phần, chuyển tiếp Đẩy 0,8 s tự chuyển sau 5 s; sửa tiêu đề và lưu lại mở được bằng python-pptx (giữ bảng, biểu đồ, ảnh, ghi chú, slide ẩn, Phần) và LibreOffice; tệp mới ghi ra có Master, bố cục, chân trang, chuyển tiếp, hiệu ứng và đọc lại được bằng chính P.Office.',
 'Kiểm thử tự động (dự thảo 3.4): mỗi chức năng khi đánh dấu xong phải có kiểm thử đơn vị (Vitest) hoặc kịch bản giao diện (Playwright) chạy đạt trên GitHub Actions; tệp ghi ra được mở lại bằng openpyxl/python-docx/python-pptx và LibreOffice; không được tắt hay bỏ qua kiểm thử để đạt kết quả xanh.',
 'Dùng chung – dự thảo 3.10: Tệp › In › In ở Writer tạo tài liệu in có số trang bằng trang bìa + số trang đã chia, dựng PDF A4 đúng số trang, có chữ, không in nhãn section; Xuất PDF dùng cùng tài liệu in; Sheet đổi sang hướng ngang rồi in → PDF ngang có dữ liệu bảng; Slide phát tay 6 trang/tờ → số tờ = ⌈số trang chiếu/6⌉, toàn trang → mỗi trang chiếu một tờ A4 ngang. Biểu đồ: sổ mới có biểu đồ ghi ra XLSX được openpyxl đọc đúng loại, tiêu đề, công thức vùng nguồn, LibreOffice mở; sổ Excel có biểu đồ mở thành biểu đồ sửa được, lưu không sửa giữ nguyên phần gốc, sửa số liệu sinh phần mới; Writer chèn biểu đồ → DOCX có phần chart, đọc lại đúng số liệu. Mẫu NĐ 30: 8 mẫu ghi DOCX lề 20/30/15 mm, có Quốc hiệu; từ Center và Tệp › Mới; Ctrl+S kiểm bằng python-docx. Phục hồi: gõ chữ rồi đóng trang không lưu → mở lại Center liệt kê tài liệu, Mở lại đúng nội dung.',
 'Kiểm thử toàn bộ – dự thảo 3.11: sweep.spec duyệt hết nút/menu/chuột phải của ba ứng dụng không có lỗi JavaScript, không hộp thoại kẹt, mọi thông báo “bản dựng sau” đều mang nhãn (P2)/(P3)/bản cài đặt; compat-suite: 42 tệp mở – lưu – mở lại, nội dung so khớp bằng openpyxl/python-docx/python-pptx và LibreOffice xuất PDF được; perf.spec: mở tệp mẫu ≤ 3 giây trên máy kiểm thử, chuyển tab Ribbon ≤ 100 ms, gõ phím trên 100 trang ≤ 150 ms trung vị, bảng 100.000 ô và bài 100 trang chiếu mở, cuộn, sửa, lưu được.',
 'Bản cài đặt – dự thảo 3.12: cài gói trên macOS, Windows, Linux và mở được; bấm đúp tệp .docx/.xlsx/.pptx mở đúng ứng dụng; kéo tệp vào cửa sổ mở được và Lưu ghi đè đúng tệp; menu Tệp › Mở/Lưu/In chạy như phím tắt; đóng cửa sổ còn thay đổi chưa lưu phải hỏi; Mở trong cửa sổ riêng tạo cửa sổ hệ điều hành mới; In mở cửa sổ in và hộp thoại in hệ thống, chọn PDF ra đúng số trang; các kiểm thử Đợt 5 vẫn đạt trên GitHub Actions.',
 'Nghiệm thu theo từng chức năng trong SRS; mỗi tiêu chí có mã, mô tả, mức ưu tiên, bước kiểm thử, kết quả mong đợi và bằng chứng.',
])

# ---------------- 12 BÀN GIAO ----------------
H1('12. Sản phẩm bàn giao')
T(['STT','Sản phẩm','Nội dung'],[
 ['1','SRS','Đặc tả chức năng và phi chức năng chi tiết cho bốn thành phần, có mức ưu tiên P1/P2/P3.'],
 ['2','Thiết kế UI/UX','Wireframe, giao diện, bản đồ Ribbon và quy tắc tương tác của từng ứng dụng.'],
 ['3','Hệ thống thiết kế','Thành phần giao diện, màu, kiểu chữ, bộ biểu tượng SVG và hướng dẫn nhận diện thương hiệu.'],
 ['4','Tài liệu kiến trúc','Kiến trúc, module, công nghệ, luồng dữ liệu và bảo mật.'],
 ['5','Mã nguồn','Mã nguồn có hướng dẫn build, cấu hình và quản lý phiên bản.'],
 ['6','Bộ kiểm thử','Test case, dữ liệu mẫu, kết quả và lỗi còn tồn tại.'],
 ['7','Bộ mẫu tài liệu','Mẫu văn bản hành chính, bảng tính và trình chiếu tiếng Việt.'],
 ['8','Bộ cài đặt','Gói cài cho Windows (.msi/.exe), macOS (.dmg universal) và Linux (.AppImage/.deb) dựng tự động trên GitHub Actions (đã có bản 1.0.0 chạy thử – dự thảo 3.12); bản cuối kèm ký số và cấp phép bản quyền.'],
 ['9','Hướng dẫn sử dụng','Tài liệu tiếng Việt cho Writer, Sheet, Slide và Office Center; bảng phím tắt (đã có docs/HUONG_DAN_SU_DUNG.md – dự thảo 3.12).'],
],[800,2400,6592])

# ---------------- 13 QUYẾT ĐỊNH ----------------
H1('13. Các quyết định cần chốt trước khi lập SRS chi tiết')
BL([
 'Nền tảng phát hành: Windows và macOS đồng thời, hay ưu tiên một nền tảng trước; có hỗ trợ Linux không. (Dự thảo 3.12: gói chạy thử dựng cho cả ba nền tảng; người dùng chốt nền tảng phát hành chính thức khi chạy thử xong.)',
 'Bản di động (dự thảo 3.19): đã chốt Android và iOS, Android chạy thử trước; cần tài khoản Apple Developer để cài thử iOS qua TestFlight và khóa ký Android riêng của chủ sản phẩm trước khi phát hành lên cửa hàng.',
 'Mức tương thích Microsoft Office: ưu tiên bảo toàn bố cục cao hay hỗ trợ các nội dung văn phòng thông dụng.',
 'Logo chính thức của P.OFFICE. (Đã chốt ở dự thảo 2.9: tên ứng dụng con P.Office Writer, P.Office Sheet, P.Office Slide thay cho Personal Word, Personal Sheet, Personal Slide; màu nhấn 1F4E79, 0F766E, 9D174D.)',
 'Danh sách chức năng P1 cuối cùng cho bản 1.0, đặc biệt: chế độ người thuyết trình, theo dõi thay đổi đầy đủ, XLOOKUP và các hàm mới.',
 'Chính sách với macro VBA trong tệp (đề xuất: không thực thi, giữ nguyên khi lưu nếu được, cảnh báo người dùng).',
 'Quy mô nhóm phát triển, ngân sách và cấu hình máy tham chiếu để xác lập tiêu chí hiệu năng.',
])
P('Phạm vi đã cập nhật theo thống nhất: P.Office Writer có các chức năng chỉnh sửa chữ, Paragraph, Table và nội dung trong ô bảng tương tự Word, bổ sung tham chiếu, rà soát và trộn thư; P.Office Sheet có các thao tác bảng tính, thư viện hàm văn phòng mở rộng, công cụ dữ liệu và PivotTable tương tự Excel; P.Office Slide có Slide Master, hiệu ứng và chế độ người thuyết trình tương tự PowerPoint. Giao diện cả ba ứng dụng bố cục theo mô hình Ribbon quen thuộc, dùng nhận diện thương hiệu riêng. Mục VIII trước đây về các tính năng chưa cần phát triển không được đưa vào kế hoạch này; các chức năng mở rộng được quản lý bằng mức ưu tiên P2/P3.')
