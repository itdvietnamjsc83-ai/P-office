/* =====================================================================
   Mẫu văn bản hành chính theo Nghị định 30/2020/NĐ-CP (Phụ lục I, III):
   thể thức Quốc hiệu – Tiêu ngữ, tên cơ quan, số/ký hiệu, địa danh – ngày
   tháng, tên loại – trích yếu, nội dung, chức vụ – chữ ký, nơi nhận.
   Phông Times New Roman 13–14, lề trên/dưới 20 mm, trái 30 mm, phải 15 mm
   (đặt sẵn ở bộ lề “Văn bản hành chính”).
   ===================================================================== */
export interface DocTemplate { id: string; name: string; desc: string; file: string; html: string }

const QH = `<p style="text-align:center;margin:0"><b style="font-size:12pt">CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM</b></p>
<p style="text-align:center;margin:0"><b style="font-size:13pt">Độc lập - Tự do - Hạnh phúc</b></p>
<p style="text-align:center;margin:0">__________________</p>`;
const CQ = (cap: string, cq: string) => `<p style="text-align:center;margin:0"><span style="font-size:12pt">${cap}</span></p>
<p style="text-align:center;margin:0"><b style="font-size:12pt">${cq}</b></p>
<p style="text-align:center;margin:0">_______</p>`;
/** khối đầu văn bản: cơ quan (trái) – quốc hiệu (phải), số ký hiệu – địa danh ngày tháng */
const head = (cap: string, cq: string, so: string, diaDanh = 'Hà Nội') => `<table class="tbl t-plain hdr-nd30" style="width:100%"><tbody>
<tr><td style="width:42%;border:none;vertical-align:top">${CQ(cap, cq)}</td><td style="border:none;vertical-align:top">${QH}</td></tr>
<tr><td style="border:none;text-align:center"><p style="text-align:center;margin:0">Số: ${so}</p></td><td style="border:none;text-align:center"><p style="text-align:center;margin:0"><i>${diaDanh}, ngày &nbsp;&nbsp;&nbsp; tháng &nbsp;&nbsp;&nbsp; năm 20...</i></p></td></tr>
</tbody></table>`;
/** khối cuối: nơi nhận (trái) – chức vụ, chữ ký (phải) */
const foot = (chucVu: string, noiNhan: string[] = ['Như trên;', 'Lưu: VT.']) => `<table class="tbl t-plain ky-nd30" style="width:100%;margin-top:12pt"><tbody>
<tr><td style="width:50%;border:none;vertical-align:top"><p style="margin:0"><b><i style="font-size:12pt">Nơi nhận:</i></b></p>${noiNhan.map((n) => `<p style="margin:0;font-size:11pt">- ${n}</p>`).join('')}</td>
<td style="border:none;vertical-align:top"><p style="text-align:center;margin:0"><b>${chucVu}</b></p><p style="text-align:center;margin:0"><br></p><p style="text-align:center;margin:0"><br></p><p style="text-align:center;margin:0"><br></p><p style="text-align:center;margin:0"><b>Nguyễn Văn A</b></p></td></tr>
</tbody></table>`;
const P = (t: string, extra = '') => `<p style="text-align:justify;text-indent:1cm;margin:6pt 0 0${extra}">${t}</p>`;
const TITLE = (loai: string, trichYeu: string) => `<p style="text-align:center;margin:12pt 0 0"><b>${loai}</b></p><p style="text-align:center;margin:0"><b>${trichYeu}</b></p><p style="text-align:center;margin:0">_____________</p>`;
const CAN = 'ỦY BAN NHÂN DÂN TỈNH ...', CQX = 'SỞ KHOA HỌC VÀ CÔNG NGHỆ';

export const TEMPLATES: DocTemplate[] = [
  {
    id: 'cong-van', name: 'Công văn', desc: 'Mẫu 1.5 – công văn hành chính', file: 'Cong_van.docx',
    html: head(CAN, CQX, '      /SKHCN-VP') + `<p style="margin:0;font-size:12pt;padding-left:0">V/v triển khai phần mềm văn phòng P.Office</p>` +
      `<p style="text-align:center;margin:12pt 0 0"><br></p><p style="margin:0;text-indent:1cm">Kính gửi: Các phòng, đơn vị trực thuộc.</p>` +
      P('Thực hiện Kế hoạch số .../KH-UBND ngày ... của Ủy ban nhân dân tỉnh về chuyển đổi số năm 20..., Sở Khoa học và Công nghệ đề nghị các phòng, đơn vị:') +
      P('1. Rà soát hiện trạng máy tính, phần mềm văn phòng đang sử dụng; tổng hợp theo biểu mẫu gửi kèm.') +
      P('2. Cử cán bộ đầu mối tham gia tập huấn sử dụng P.Office Writer, Sheet, Slide.') +
      P('3. Báo cáo kết quả về Văn phòng Sở trước ngày ... tháng ... năm 20....') +
      P('Sở Khoa học và Công nghệ đề nghị các đơn vị nghiêm túc triển khai thực hiện./.') + foot('GIÁM ĐỐC', ['Như trên;', 'Lãnh đạo Sở;', 'Lưu: VT, VP.']),
  },
  {
    id: 'to-trinh', name: 'Tờ trình', desc: 'Mẫu 1.4 – tờ trình', file: 'To_trinh.docx',
    html: head(CAN, CQX, '      /TTr-SKHCN') + TITLE('TỜ TRÌNH', 'Về việc phê duyệt kế hoạch triển khai phần mềm văn phòng P.Office') +
      `<p style="margin:12pt 0 0;text-indent:1cm">Kính gửi: Ủy ban nhân dân tỉnh ...</p>` +
      P('Căn cứ Luật Công nghệ thông tin ngày 29 tháng 6 năm 2006;') + P('Căn cứ Nghị định số 30/2020/NĐ-CP ngày 05 tháng 3 năm 2020 của Chính phủ về công tác văn thư;') +
      P('Sở Khoa học và Công nghệ kính trình Ủy ban nhân dân tỉnh xem xét, phê duyệt kế hoạch với các nội dung chính sau:') +
      `<p style="margin:6pt 0 0"><b>1. Sự cần thiết</b></p>` + P('...') + `<p style="margin:6pt 0 0"><b>2. Mục tiêu, phạm vi</b></p>` + P('...') +
      `<p style="margin:6pt 0 0"><b>3. Nội dung, tiến độ, kinh phí</b></p>` + P('...') +
      P('Sở Khoa học và Công nghệ kính trình Ủy ban nhân dân tỉnh xem xét, quyết định./.') + foot('GIÁM ĐỐC', ['Như trên;', 'Lưu: VT.']),
  },
  {
    id: 'bao-cao', name: 'Báo cáo', desc: 'Mẫu 1.4 – báo cáo', file: 'Bao_cao.docx',
    html: head(CAN, CQX, '      /BC-SKHCN') + TITLE('BÁO CÁO', 'Kết quả triển khai phần mềm văn phòng P.Office quý .../20...') +
      `<p style="margin:12pt 0 0"><b>I. TÌNH HÌNH TRIỂN KHAI</b></p>` + `<p style="margin:6pt 0 0"><b>1. Công tác chỉ đạo, điều hành</b></p>` + P('...') + `<p style="margin:6pt 0 0"><b>2. Kết quả thực hiện</b></p>` + P('...') +
      `<p style="margin:12pt 0 0"><b>II. ĐÁNH GIÁ CHUNG</b></p>` + `<p style="margin:6pt 0 0"><b>1. Ưu điểm</b></p>` + P('...') + `<p style="margin:6pt 0 0"><b>2. Hạn chế, nguyên nhân</b></p>` + P('...') +
      `<p style="margin:12pt 0 0"><b>III. PHƯƠNG HƯỚNG, NHIỆM VỤ QUÝ TỚI</b></p>` + P('...') +
      P('Trên đây là báo cáo của Sở Khoa học và Công nghệ, kính báo cáo Ủy ban nhân dân tỉnh./.') + foot('GIÁM ĐỐC', ['UBND tỉnh (để b/c);', 'Lưu: VT.']),
  },
  {
    id: 'bien-ban', name: 'Biên bản', desc: 'Mẫu 1.4 – biên bản cuộc họp', file: 'Bien_ban.docx',
    html: head(CAN, CQX, '      /BB-SKHCN') + TITLE('BIÊN BẢN', 'Họp nghiệm thu phần mềm văn phòng P.Office') +
      P('Hôm nay, hồi ... giờ ... ngày ... tháng ... năm 20..., tại ..., diễn ra cuộc họp nghiệm thu với thành phần như sau:') +
      `<p style="margin:6pt 0 0"><b>I. THÀNH PHẦN</b></p>` + P('1. Ông/Bà ... – Chức vụ ... – Chủ trì;') + P('2. Ông/Bà ... – Chức vụ ... – Thư ký;') + P('3. ...') +
      `<p style="margin:6pt 0 0"><b>II. NỘI DUNG</b></p>` + P('...') + `<p style="margin:6pt 0 0"><b>III. KẾT LUẬN</b></p>` + P('...') +
      P('Cuộc họp kết thúc hồi ... giờ ... cùng ngày. Biên bản được lập thành ... bản, đã đọc lại cho các thành viên cùng nghe và nhất trí thông qua./.') +
      `<table class="tbl t-plain" style="width:100%;margin-top:12pt"><tbody><tr><td style="width:50%;border:none;text-align:center"><p style="text-align:center;margin:0"><b>THƯ KÝ</b></p></td><td style="border:none;text-align:center"><p style="text-align:center;margin:0"><b>CHỦ TRÌ</b></p></td></tr></tbody></table>`,
  },
  {
    id: 'quyet-dinh', name: 'Quyết định', desc: 'Mẫu 1.2 – quyết định (cá biệt)', file: 'Quyet_dinh.docx',
    html: head(CAN, CQX, '      /QĐ-SKHCN') + TITLE('QUYẾT ĐỊNH', 'Về việc ban hành Quy chế quản lý, sử dụng phần mềm văn phòng P.Office') +
      `<p style="text-align:center;margin:12pt 0 0"><b>GIÁM ĐỐC SỞ KHOA HỌC VÀ CÔNG NGHỆ</b></p>` +
      P('Căn cứ Quyết định số .../QĐ-UBND ngày ... của Ủy ban nhân dân tỉnh quy định chức năng, nhiệm vụ, quyền hạn và cơ cấu tổ chức của Sở Khoa học và Công nghệ;', ';font-style:italic') +
      P('Căn cứ Nghị định số 30/2020/NĐ-CP ngày 05 tháng 3 năm 2020 của Chính phủ về công tác văn thư;', ';font-style:italic') +
      P('Theo đề nghị của Chánh Văn phòng Sở.', ';font-style:italic') +
      `<p style="text-align:center;margin:12pt 0 0"><b>QUYẾT ĐỊNH:</b></p>` +
      P('<b>Điều 1.</b> Ban hành kèm theo Quyết định này Quy chế quản lý, sử dụng phần mềm văn phòng P.Office tại Sở Khoa học và Công nghệ.') +
      P('<b>Điều 2.</b> Quyết định này có hiệu lực kể từ ngày ký.') +
      P('<b>Điều 3.</b> Chánh Văn phòng Sở, Trưởng các phòng, đơn vị trực thuộc và cá nhân có liên quan chịu trách nhiệm thi hành Quyết định này./.') + foot('GIÁM ĐỐC', ['Như Điều 3;', 'Lưu: VT, VP.']),
  },
  {
    id: 'thong-bao', name: 'Thông báo', desc: 'Mẫu 1.4 – thông báo', file: 'Thong_bao.docx',
    html: head(CAN, CQX, '      /TB-SKHCN') + TITLE('THÔNG BÁO', 'Lịch tập huấn sử dụng phần mềm văn phòng P.Office') +
      P('Sở Khoa học và Công nghệ thông báo lịch tập huấn như sau:') + P('1. Thời gian: ... giờ, ngày ... tháng ... năm 20....') + P('2. Địa điểm: ...') + P('3. Thành phần: ...') + P('4. Nội dung: ...') +
      P('Đề nghị các đơn vị cử cán bộ tham dự đầy đủ, đúng thành phần và thời gian./.') + foot('TL. GIÁM ĐỐC<br>CHÁNH VĂN PHÒNG', ['Như thành phần;', 'Lưu: VT, VP.']),
  },
  {
    id: 'ke-hoach', name: 'Kế hoạch', desc: 'Mẫu 1.4 – kế hoạch', file: 'Ke_hoach.docx',
    html: head(CAN, CQX, '      /KH-SKHCN') + TITLE('KẾ HOẠCH', 'Triển khai phần mềm văn phòng P.Office năm 20...') +
      `<p style="margin:12pt 0 0"><b>I. MỤC ĐÍCH, YÊU CẦU</b></p>` + `<p style="margin:6pt 0 0"><b>1. Mục đích</b></p>` + P('...') + `<p style="margin:6pt 0 0"><b>2. Yêu cầu</b></p>` + P('...') +
      `<p style="margin:12pt 0 0"><b>II. NỘI DUNG, TIẾN ĐỘ</b></p>` +
      `<table class="tbl" style="width:100%"><tbody><tr><th style="text-align:center;width:8%">TT</th><th style="text-align:center">Nội dung</th><th style="text-align:center;width:22%">Đơn vị chủ trì</th><th style="text-align:center;width:20%">Thời gian</th></tr><tr><td style="text-align:center">1</td><td>Khảo sát hiện trạng</td><td>Văn phòng Sở</td><td>Quý I</td></tr><tr><td style="text-align:center">2</td><td>Tập huấn, chuyển giao</td><td>Trung tâm CNTT</td><td>Quý II</td></tr><tr><td style="text-align:center">3</td><td>Triển khai diện rộng</td><td>Các phòng, đơn vị</td><td>Quý III–IV</td></tr></tbody></table>` +
      `<p style="margin:12pt 0 0"><b>III. KINH PHÍ</b></p>` + P('...') + `<p style="margin:12pt 0 0"><b>IV. TỔ CHỨC THỰC HIỆN</b></p>` + P('...') +
      P('Trên đây là Kế hoạch triển khai phần mềm văn phòng P.Office năm 20... của Sở Khoa học và Công nghệ./.') + foot('GIÁM ĐỐC', ['UBND tỉnh (để b/c);', 'Các phòng, đơn vị;', 'Lưu: VT.']),
  },
  {
    id: 'giay-moi', name: 'Giấy mời', desc: 'Mẫu 1.4 – giấy mời', file: 'Giay_moi.docx',
    html: head(CAN, CQX, '      /GM-SKHCN') + TITLE('GIẤY MỜI', 'Dự hội nghị triển khai phần mềm văn phòng P.Office') +
      P('Sở Khoa học và Công nghệ trân trọng kính mời:') + `<p style="margin:6pt 0 0;text-indent:1cm">Ông/Bà: ........................................................................</p>` +
      P('Tới dự hội nghị triển khai phần mềm văn phòng P.Office.') + P('1. Thời gian: ... giờ ..., ngày ... tháng ... năm 20....') + P('2. Địa điểm: ...') + P('3. Nội dung: ...') +
      P('Rất mong Ông/Bà sắp xếp thời gian tham dự./.') + foot('GIÁM ĐỐC', ['Như trên;', 'Lưu: VT.']),
  },
];
export const templateById = (id: string | undefined) => TEMPLATES.find((t) => t.id === id);
