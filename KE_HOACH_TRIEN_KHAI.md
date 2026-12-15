# Kế hoạch triển khai xây dựng P.OFFICE bản 1.0

Quyết định 15/12/2026: xây dựng toàn bộ phạm vi bản 1.0 (các mục P1 trong Kế hoạch dự thảo 3.x),
kiểm thử toàn bộ chức năng, **rồi mới đóng gói** file chạy thử (macOS, Windows, Linux).
Tệp này là sổ tiến độ: cập nhật sau mỗi đợt. Ô `[x]` = xong và có kiểm thử.

## Đợt 1 – Nền tảng tệp, kiểm thử và Sheet đọc/ghi XLSX
- [x] Lớp tệp dùng chung `ui/src/shell/files.ts`: mở/lưu/lưu như, hộp thoại hệ điều hành (trình duyệt: File System Access API, dự phòng tải xuống; ứng dụng máy tính: Tauri dialog + fs), trạng thái chưa lưu, hỏi lưu khi đóng tab.
- [x] Bộ kiểm thử: Vitest (đơn vị) + Playwright (giao diện), lệnh `npm test`, chạy trong GitHub Actions.
- [x] Sheet: lưới ảo (chỉ vẽ ô nhìn thấy), kích thước động theo dữ liệu (tối thiểu 200 hàng × 52 cột, tự mở rộng khi cuộn).
- [x] Sheet: bộ đọc/ghi XLSX riêng (JSZip + XML) theo bảng ánh xạ Mục 5.16: ô, chuỗi dùng chung, công thức + giá trị đã tính, kiểu (phông, màu, nền, viền, căn, xuống dòng, định dạng số), gộp ô, độ rộng cột/chiều cao hàng/ẩn, cố định ngăn, lọc, định dạng có điều kiện, xác thực, liên kết, ghi chú, bảo vệ, màu tab/ẩn trang, tên vùng, thiết lập trang, ngắt trang, nhóm hàng/cột, bảng.
- [x] Sheet: thành phần chưa hỗ trợ (biểu đồ, ảnh, PivotTable, macro…) giữ nguyên khi lưu lại; thanh thông tin vàng báo số thành phần chưa hiển thị.
- [ ] Sheet: định dạng số theo mã Excel đầy đủ (numFmt tùy chỉnh), hàm còn thiếu trong danh mục P1. *(chuyển sang Đợt 4)*
- [x] Center: Mở tệp thật, danh sách Gần đây theo tệp đã mở thật, kéo thả tệp vào cửa sổ.
- [ ] Kiểm thử tương thích XLSX (mới có 1 tệp mẫu `ui/tests/fixtures/sample1.xlsx`; bộ 30 tệp làm ở Đợt 5): bộ tệp mẫu sinh bằng openpyxl/LibreOffice; vòng tròn mở – sửa – lưu – mở lại; kiểm tra bằng openpyxl và LibreOffice.

## Đợt 2 – Writer đọc/ghi DOCX và chia trang thật
- [x] Bộ đọc/ghi DOCX riêng: đoạn, run, kiểu (styles.xml), đánh số (numbering.xml), bảng, ảnh, đầu/chân trang, section và thiết lập trang, chú thích chân trang/cuối, mục lục (trường TOC), nhận xét, theo dõi thay đổi (ins/del cơ bản), siêu liên kết, dấu trang, trường số trang.
- [x] Giữ nguyên phần chưa hỗ trợ khi lưu lại (giống Sheet).
- [x] Chia trang theo dòng thật (đo chiều cao dòng), ngắt trang/ngắt mục, widow/orphan cơ bản. *(Chia bảng theo hàng và vùng nhiều cột: Đợt 4.)*
- [ ] Chế độ tương thích Word (Mục 4.31) đầy đủ *(chuyển Đợt 4)*; kiểm thử tương thích DOCX bằng python-docx/LibreOffice: [x] bộ cơ bản (sample1.docx), [ ] bộ 30 tệp (Đợt 5).

## Đợt 3 – Slide đọc/ghi PPTX
- [x] Bộ đọc/ghi PPTX riêng: master/layout/theme, slide, hình khối, hộp văn bản, ảnh, bảng, chuyển tiếp, hiệu ứng cơ bản, ghi chú, phần, đầu/chân trang, kích thước slide.
- [x] Giữ nguyên phần chưa hỗ trợ (bảng, biểu đồ, SmartArt, nhóm hình); kiểm thử tương thích bằng python-pptx/LibreOffice.
- [x] Slide nối Tệp › Mở/Lưu/Lưu thành, trạng thái chưa lưu, thanh thông tin; chèn ảnh từ tệp (Chèn › Ảnh).

## Đợt 4 – Hoàn thiện các mục P1 còn lại
- [x] (4a) Sheet: chia cửa sổ, cửa sổ mới, nhóm cột, tab Vẽ, tăng/giảm cỡ chữ, hộp kiểm, AutoSave (cả ba ứng dụng), sắp xếp tùy chỉnh nhiều cấp, chèn ảnh + đọc/ghi phần vẽ XLSX. Bỏ qua: nhận xét luồng (P2), Goal Seek (P2).
- [x] (4b) Writer: ngăn Kiểu, Dấu trang, Tham chiếu chéo, chú thích tự đánh số, Danh mục bảng/hình tự cập nhật (DOCX: bookmark + hyperlink neo + trường TOC \c); chính tả tiếng Việt (F7) dùng chung ba ứng dụng (bộ kiểm tra riêng theo luật âm tiết, không cần Hunspell). Trộn thư là P2 theo kế hoạch (Mục 4.8) → không làm ở 1.0; Phương trình, So sánh tài liệu P2.
- [x] (4c) Slide: bảng và biểu đồ chèn/sửa (đọc bảng + biểu đồ Excel từ PPTX thành đối tượng sửa được, ghi a:tbl / c:chartSpace), kích thước trang chiếu 16:9/4:3/16:10/A4/tùy chỉnh, Cắt/Sao chép/Dán, Chép định dạng, Dấu đầu dòng/Đánh số, Sắp xếp, Kiểu nhanh, Tìm/Thay thế, Ngăn Chọn (ẩn/đổi tên), Liên kết và hành động, Nhận xét (p:cmLst), lưới/đường căn. Người thuyết trình đã có từ 0.5. Xuất PDF/handout → 4d.
- [ ] Dùng chung: in và xuất PDF thật (từ bố cục trang), ký hiệu, biểu đồ đầy đủ, mẫu tiếng Việt theo NĐ 30/2020, tự lưu và phục hồi, cửa sổ riêng thật.

## Đợt 5 – Kiểm thử toàn bộ
- [ ] Playwright đi qua mọi lệnh trên Ribbon, menu chuột phải, hộp thoại của ba ứng dụng; không còn lệnh "sẽ có trong bản dựng sau" ở phạm vi P1.
- [ ] Bộ 30+ tệp tương thích (Excel/Word/PowerPoint 2016–365, Google, LibreOffice) mở không lỗi, lưu lại mở được bằng LibreOffice/openpyxl/python-docx/python-pptx.
- [ ] Hiệu năng: bảng 100.000 ô, văn bản 100 trang, bài 100 slide theo tiêu chí Mục 9.

## Đợt 6 – Đóng gói và bàn giao
- [ ] Tauri 2: cửa sổ hệ điều hành thật, menu, liên kết đuôi tệp, kéo thả, nhiều cửa sổ.
- [ ] GitHub Actions dựng gói macOS (.dmg), Windows (.msi/.exe), Linux (.AppImage/.deb).
- [ ] Hướng dẫn sử dụng, bảng phím tắt; cấp phép bản quyền chỉ làm khi chốt bản cuối (theo quyết định 15/12).

## Nhật ký đợt
- 15/12/2026: lập kế hoạch triển khai; bắt đầu Đợt 1.
- 15/12/2026 (tối): xong lõi Đợt 1. Mã: `ui/src/shell/files.ts`, `recent.ts`, `apps/sheet/model.ts`, `apps/sheet/xlsx.ts`, Sheet nối Tệp › Mở/Lưu/Lưu thành (Ctrl+O/S/Shift+S, F12), App.tsx mở tệp theo đuôi, kéo thả, trạng thái chưa lưu và hỏi khi đóng tab. Kiểm thử: `npm test` = Vitest 5/5 (`ui/tests/unit/xlsx.test.ts`) + Playwright 2/2 (`ui/tests/e2e/*.spec.cjs`, bộ chạy `tests/e2e/run.cjs`). Kế hoạch dự thảo 3.4 ghi công nghệ đã chọn (Mục 8) và lộ trình đợt (Mục 10.1). Tiếp theo: Đợt 2 (Writer DOCX).
- 15/12/2026 (đêm): xong Đợt 2. Mã: `ui/src/apps/writer/docx-common.ts`, `docx-read.ts`, `docx-write.ts`; Writer nối Tệp › Mở/Lưu/Lưu thành, trạng thái chưa lưu, thanh thông tin, ẩn trang bìa khi mở DOCX (menu Trang bìa › Thêm/Bỏ); `writer/layout.ts` phân trang theo dòng (pg-gap float, giữ con trỏ, bỏ qua khi IME). Kiểm thử: Vitest 9/9 (`tests/unit/docx.test.ts` 4), Playwright 4/4 (`writer-file`, `writer-pagination`). Kế hoạch dự thảo 3.5 (Mục 4.32, 4.33, 10.1). Ghi chú kỹ thuật: ảnh mới chèn được nhúng lại thành media mới ở mỗi lần lưu (chưa khử trùng lặp); đổi đầu/chân trang của tài liệu nhiều section chỉ ghi vào section cuối. Tiếp theo: Đợt 3 (Slide PPTX).
- 15/12/2026 (khuya): xong Đợt 3. Mã: `ui/src/apps/slide/pptx-read.ts`, `pptx-write.ts`, `model.ts` (Shape thêm image/line/keep, SlideT giữ raw chuyển tiếp/hiệu ứng/nền/part), `SlideView.tsx` vẽ ảnh, đường, ô giữ chỗ nét đứt, chữ trong hình theo màu/cỡ/phông; Slide.tsx nối Tệp (loadFile/doSave/doOpen, dirty theo snapshot JSON, info-bar, Chèn › Ảnh). Kiểm thử: Vitest 12/12 (`tests/unit/pptx.test.ts` 3), Playwright 5/5 (`slide-file`). Kế hoạch dự thảo 3.6 (Mục 6.14, 10.1, 11). Ghi chú kỹ thuật: chỗ giữ chỗ ghi theo idx của bố cục gốc (không ghi type khi bố cục không có) để PowerPoint/LibreOffice định vị đúng; chân trang chỉ bật khi slide thật sự có khung dt/ftr/sldNum; lưu xong đọc lại chính tệp vừa ghi để lần lưu sau là "ghi lại" (giữ media/master). Chưa làm: sửa nội dung bảng/biểu đồ trong slide, hình dạng phức tạp vẽ đúng (hiện giữ XML gốc, vẽ ô giữ chỗ), nhiều Master trong một tệp (lấy Master đầu). Tiếp theo: Đợt 4.
- 15/12/2026 (khuya, 4a): Sheet xong các mục P1 còn lại. Mã: `apps/sheet/drawing.ts` (đọc/ghi xdr drawing: ảnh, PNG nét vẽ, anchor raw giữ nguyên), `xlsx.ts` (pane split, boolean hộp kiểm, phần riêng `xl/poffice.json` qua quan hệ `http://poffice.vn/2026/relationships/sheetMeta`), `model.ts` (Pic, Stroke, split, Outline.saved), Sheet.tsx (renderGrid(main) + split-wrap 4 ngăn, dragPic, inkStart, groupCols, SortDialog, insertCheckbox, sizeStep, openNewWindow qua BroadcastChannel `poffice-sheet-<id>` + hash `#sheet:Ten;sync=<id>`, autosave), Shell.tsx (prop autoSave), Writer/Slide autosave. Kiểm thử: Vitest 14/14 (`xlsx-objects.test.ts` 2, fixture `make_xlsx2.py`), Playwright 6/6 (`sheet-objects`). Kế hoạch dự thảo 3.7 (Mục 5.17). Ghi chú: `.cells { width: max-content }` cần cho ngăn chia; cột ẩn dùng class `hidc`; cỡ hàng/cột mặc định P.Office 24/96px khác Excel 20/64px nên vị trí chia đọc theo topLeftCell. Tiếp: 4b Writer (ngăn Kiểu, tham chiếu chéo, căn đối tượng, danh mục hình/bảng, chính tả tiếng Việt dùng chung), 4c Slide (các lệnh còn lại, người thuyết trình, xuất PDF), 4d dùng chung (in/xuất PDF thật, tự lưu phục hồi, mẫu NĐ 30).
- 15/12/2026 (~21:00 UTC, 4b): Writer xong các mục P1 còn lại + chính tả. Mã: `shell/spell.ts` (splitTone/placeTone/isSyllable/findMisspellings/suggest, COMMON xếp gợi ý, userDict localStorage `poffice.dict`), `shell/SpellDialog.tsx` (segments + onReplace(segId, miss, to)); Writer: `openSpell` duyệt text node bodyRef (bỏ .toc/.pg-gap/.fld/.kobj/del), `stylesPane`, `BookmarkDialog`/`XrefDialog` cuối file, `insertXref` gắn id cho đề mục rồi `<a href="#id" class="xref">`, `insertTof` tạo `.toc.tof[data-tof]` và `fillToc` lập hàng từ `p.caption`; `docx-write.ts` paraXml ghi bookmarkStart/End cho đoạn có id; `docx-read.ts` nhận `TOC \c "X"` → data-tof. Sheet: segments = ô chuỗi không công thức, replace qua commit; Slide: segments title/body/body2/shape/notes. Nhóm Sắp xếp Writer vốn đã có Vị trí/Ngắt chữ/Căn chỉnh (arrangeGroup thay thế group `arrange` lúc dựng tab) → bỏ stub trùng. Kiểm thử: Vitest 21/21 (thêm docx-refs 2, spell 5), Playwright 7/7 (thêm writer-features). Kế hoạch dự thảo 3.8 (Mục 4.34, 7.1). Tiếp: 4c Slide, 4d dùng chung.
- 15/12/2026 (~21:30 UTC, 4c): Slide xong các mục P1 còn lại. Mã: `slide/model.ts` (ShapeKind +table/chart; Shape rows/colW/hdr/chart/hidden/href/orig; SlideSize, SIZE_PRESETS, Comment; SlideT.comments/cmtOrig), `SlideView.tsx` (Deck.size + sizeOf, bảng HTML contentEditable, biểu đồ chartSvg của Writer, onCell/onCellFocus/onShapeDblClick/onShapeClick, lưới/đường căn/dấu nhận xét; onBlur bỏ .fx-badge), `Slide.tsx` (clip/fmtPainter/selPane/cmtPane/grid/guides/chartEdit/cellSel; copy/cut/paste, bullets, arrange, QUICK, insertTable/tableOp, insertChart, applySize, findAll/replaceIn, FindDialog/SizeDialog/TableDialog/LinkDialog/NewComment; tab tdesign/tlayout/cdesign), `SlideShow.tsx` (đi theo href), `pptx-read.ts` (canvas theo tỷ lệ thật, scale=960/cx, offX=offY=0; readTable/readChart; loadCharts; commentsOf + authors; hidden/hlinkClick → href, part: → slide:N), `pptx-write.ts` (withXfrm; table/chart giữ XML gốc nếu orig không đổi; tableXml, chartXml strLit/numLit, commentsXml + commentAuthors; hyperlink/action/hidden trên cNvPr; partFor tính trước để liên kết slide; sldSz ghi lại khi đổi tỷ lệ; CT chart/comments/commentAuthors). vitest.config fileParallelism=false (soffice dùng chung hồ sơ). Kiểm thử: Vitest 23/23 (thêm pptx-objects 2; pptx.test cập nhật), Playwright 8/8 (thêm slide-features). Kế hoạch dự thảo 3.9 (Mục 6.15). Tiếp: 4d dùng chung.

## Cách chạy kiểm thử (cho phiên sau)
```bash
cd ui && npm ci
npm run test:unit          # Vitest; cần python3 + openpyxl (pip install openpyxl); LibreOffice (soffice) nếu có
npx vite build && npm run test:e2e   # Playwright dùng gói playwright trong devDependencies (npx playwright install chromium)
```
