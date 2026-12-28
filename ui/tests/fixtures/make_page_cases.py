"""Các tệp Word "khó đếm trang" (W158): mỗi tệp khoảng 5 trang chữ, khác nhau ở phần mở đầu, phần kết thúc hoặc một chỗ ở giữa.
Cách dùng: make_page_cases.py <thư mục>; in ra JSON [{id, name}]"""
import copy, io, json, os, struct, sys, zlib
from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.text import WD_BREAK
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt

OUT = sys.argv[1]; CASES = []
W = nsdecls('w')
def case(name):
    def deco(f): CASES.append((f.__name__, name, f)); return f
    return deco
def fill(d, a, b, k=4):
    for i in range(a, b): d.add_paragraph(f'Khoản {i}. ' + 'Nội dung quy định của điều luật này được viết dài để sang nhiều trang. ' * k)
def body(d, n=46): fill(d, 1, n)
def hide(p, mark_only=False):
    pr = p._p.get_or_add_pPr(); r = OxmlElement('w:rPr'); r.append(OxmlElement('w:vanish')); pr.append(r)
    if not mark_only:
        for x in p.runs: x.font.hidden = True
    return p
def raw(d, xml): e = parse_xml(xml); d.element.body.insert(len(d.element.body) - 1, e); return e
def png(w, h):
    c = lambda t, b: struct.pack('>I', len(b)) + t + b + struct.pack('>I', zlib.crc32(t + b))
    return io.BytesIO(b'\x89PNG\r\n\x1a\n' + c(b'IHDR', struct.pack('>IIBBBBB', w, h, 8, 2, 0, 0, 0)) + c(b'IDAT', zlib.compress((b'\0' + b'\x80\xa0\xc0' * w) * h)) + c(b'IEND', b''))
def cut(row): e = OxmlElement('w:cantSplit'); row._tr.get_or_add_trPr().append(e)

@case('kết thúc bằng đoạn chữ ẩn có nội dung')
def an_cuoi(d): body(d); hide(d.add_paragraph('Dòng này bị ẩn'))
@case('kết thúc bằng ba mươi đoạn ẩn liền nhau')
def an_nhieu(d): body(d); [hide(d.add_paragraph(f'Ẩn {i}')) for i in range(30)]
@case('mở đầu bằng đoạn ẩn')
def an_dau(d): hide(d.add_paragraph('Ẩn ở đầu')); hide(d.add_paragraph()); body(d)
@case('hai mươi đoạn ẩn nằm giữa tài liệu')
def an_giua(d): fill(d, 1, 24); [hide(d.add_paragraph(f'Ẩn {i}')) for i in range(20)]; fill(d, 24, 46)
@case('ngắt trang rồi chỉ còn đoạn ẩn')
def ngat_roi_an(d): body(d); d.add_page_break(); hide(d.add_paragraph('Ẩn'))
@case('kết thúc bằng dấu ngắt trang')
def ngat_cuoi(d): body(d); d.add_page_break()
@case('ba dấu ngắt trang liền nhau ở giữa')
def ngat_ba(d): fill(d, 1, 20); [d.add_page_break() for _ in range(3)]; fill(d, 20, 40)
@case('kết thúc bằng bốn mươi đoạn trống')
def trong_cuoi(d): body(d); [d.add_paragraph() for _ in range(40)]
@case('kết thúc bằng bảng, đoạn cuối cỡ chữ 1')
def bang_cuoi(d):
    body(d); t = d.add_table(4, 3, style='Table Grid')
    for r in t.rows:
        for c in r.cells: c.text = 'Ô'
    d.add_paragraph().paragraph_format.line_spacing = Pt(1)
@case('bảng cuối có hàng ẩn')
def hang_an(d):
    body(d); t = d.add_table(6, 2, style='Table Grid')
    for i, r in enumerate(t.rows):
        for c in r.cells:
            c.text = f'Hàng {i}'
            if i > 2: hide(c.paragraphs[0])
        if i > 2: r._tr.get_or_add_trPr().append(OxmlElement('w:hidden'))
    hide(d.add_paragraph())
@case('kết thúc bằng ảnh đứng một mình')
def anh_cuoi(d): body(d); d.add_picture(png(80, 40), width=Cm(12))
@case('ảnh cao hơn cả trang')
def anh_cao(d): fill(d, 1, 12); d.add_picture(png(40, 160), width=Cm(8)); fill(d, 12, 30)
@case('một hàng bảng dài hơn hai trang')
def hang_dai(d):
    fill(d, 1, 8); t = d.add_table(2, 2, style='Table Grid'); t.cell(0, 0).text = 'Cột A'; t.cell(0, 1).text = 'Cột B'
    t.cell(1, 0).text = 'Trái'; c = t.cell(1, 1); [c.add_paragraph(f'Ý {i} trong ô rất dài, chữ đủ dài để xuống dòng ở ô bảng') for i in range(110)]; fill(d, 8, 20)
@case('hàng cấm ngắt cao hơn một trang')
def hang_cam(d):
    fill(d, 1, 8); t = d.add_table(3, 1, style='Table Grid'); t.cell(0, 0).text = 'Đầu'; c = t.cell(1, 0); [c.add_paragraph(f'Ý {i}') for i in range(70)]; t.cell(2, 0).text = 'Cuối'; cut(t.rows[1]); fill(d, 8, 20)
@case('hàng tiêu đề lặp lại cao nửa trang')
def tieu_de_cao(d):
    t = d.add_table(60, 2, style='Table Grid'); [t.cell(0, 0).add_paragraph(f'Tiêu đề dòng {i}') for i in range(18)]; t.rows[0]._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
    for i in range(1, 60): t.cell(i, 0).text = f'Hàng {i}'; t.cell(i, 1).text = 'Nội dung'
@case('bảng lồng nhau vắt qua trang')
def bang_long(d):
    fill(d, 1, 8); t = d.add_table(1, 1, style='Table Grid'); n = t.cell(0, 0).add_table(70, 2)
    for i, r in enumerate(n.rows): r.cells[0].text = f'Trong {i}'; r.cells[1].text = 'x'
    d.add_paragraph('Sau bảng lồng'); fill(d, 8, 16)
@case('mọi đoạn đều "đi cùng đoạn sau"')
def di_cung(d):
    body(d)
    for p in d.paragraphs: p.paragraph_format.keep_with_next = True
@case('mọi đoạn đều "giữ các dòng cùng nhau", đoạn dài nửa trang')
def giu_dong(d):
    fill(d, 1, 14, 20)
    for p in d.paragraphs: p.paragraph_format.keep_together = True
@case('đoạn nào cũng "ngắt trang trước", có đoạn trống')
def truoc_trang(d):
    for i in range(6): p = d.add_paragraph(f'Trang {i}' if i % 2 else ''); p.paragraph_format.page_break_before = True
@case('một đoạn dài hơn bốn trang')
def doan_dai(d): d.add_paragraph('Câu văn trong một đoạn duy nhất rất dài. ' * 420); d.add_paragraph('Hết')
@case('đầu trang cao hơn lề trên')
def dau_cao(d): [d.sections[0].header.add_paragraph(f'Dòng đầu trang {i}') for i in range(9)]; body(d)
@case('chân trang cao, trang đầu khác')
def chan_cao(d): s = d.sections[0]; s.different_first_page_header_footer = True; [s.footer.add_paragraph(f'Chân {i}') for i in range(8)]; s.first_page_footer.paragraphs[0].text = 'Trang đầu'; body(d)
@case('section ngang ở cuối chỉ có đoạn ẩn')
def ngang_an(d): body(d); s = d.add_section(WD_SECTION.NEW_PAGE); s.orientation = WD_ORIENT.LANDSCAPE; s.page_width, s.page_height = s.page_height, s.page_width; hide(d.add_paragraph('Ẩn'))
@case('dọc, ngang, dọc xen kẽ, khổ giấy khác nhau')
def xen_kho(d):
    fill(d, 1, 14)
    for k in range(1, 5):
        s = d.add_section(WD_SECTION.NEW_PAGE)
        if k % 2: s.page_width, s.page_height, s.orientation = Cm(42), Cm(29.7), WD_ORIENT.LANDSCAPE
        else: s.page_width, s.page_height, s.orientation = Cm(21), Cm(29.7), WD_ORIENT.PORTRAIT
        fill(d, 14 * k, 14 * k + 14)
@case('section liên tục hai cột ở cuối')
def hai_cot(d):
    fill(d, 1, 24); s = d.add_section(WD_SECTION.CONTINUOUS); c = s._sectPr.find(qn('w:cols'))
    if c is None: c = OxmlElement('w:cols'); s._sectPr.append(c)
    c.set(qn('w:num'), '2'); c.set(qn('w:space'), '700'); fill(d, 24, 50)
@case('section bắt đầu ở trang lẻ')
def trang_le(d): fill(d, 1, 20); d.add_section(WD_SECTION.ODD_PAGE); fill(d, 20, 30); d.add_section(WD_SECTION.EVEN_PAGE); fill(d, 30, 40)
@case('nội dung nằm trong khung điều khiển (sdt), kết thúc bằng sdt')
def khung_sdt(d):
    body(d); b = d.element.body; ps = [p for p in b if p.tag == qn('w:p')][20:]
    s = parse_xml(f'<w:sdt {W}><w:sdtPr/><w:sdtContent/></w:sdt>'); ps[0].addprevious(s); [s[1].append(p) for p in ps]
@case('đoạn cuối bị xóa ở chế độ theo dõi thay đổi')
def xoa_cuoi(d): body(d); [raw(d, f'<w:p {W}><w:pPr><w:rPr><w:del w:id="{900+i}" w:author="A" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:del w:id="{950+i}" w:author="A" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>Dòng đã xóa {i}</w:delText></w:r></w:del></w:p>') for i in range(4)]
@case('khoảng cách sau đoạn cuối rất lớn')
def cach_lon(d): body(d); d.paragraphs[-1].paragraph_format.space_after = Pt(900)
@case('khoảng cách trước đoạn lớn ở giữa')
def cach_truoc(d): body(d); d.paragraphs[14].paragraph_format.space_before = Pt(500); d.paragraphs[30].paragraph_format.space_before = Pt(500)
@case('dòng cỡ chữ rất to xen dòng nhỏ')
def chu_to(d):
    body(d, 30)
    for i in (5, 12, 20): r = d.paragraphs[i].insert_paragraph_before().add_run('CHỮ TO'); r.font.size = Pt(150)
@case('giãn dòng chính xác nhỏ hơn cỡ chữ')
def dong_nho(d):
    body(d, 90)
    for p in d.paragraphs: p.paragraph_format.line_spacing = Pt(9)
@case('khổ A5, lề rất hẹp')
def kho_a5(d): s = d.sections[0]; s.page_width, s.page_height = Cm(14.8), Cm(21); s.left_margin = s.right_margin = s.top_margin = s.bottom_margin = Cm(0.8); body(d)
@case('khổ giấy rất dài')
def kho_dai(d): s = d.sections[0]; s.page_height = Cm(55); body(d, 90)
@case('chỉ có một đoạn ẩn')
def chi_an(d): hide(d.add_paragraph('Ẩn'))
@case('tệp trống')
def rong(d): pass
@case('chỉ có bảng dài và đoạn ẩn cuối')
def chi_bang(d):
    t = d.add_table(130, 3, style='Table Grid')
    for i, r in enumerate(t.rows): r.cells[0].text = str(i); r.cells[1].text = 'Nội dung hàng'
    hide(d.add_paragraph())
@case('ô gộp dọc vắt qua ba trang')
def gop_doc(d):
    t = d.add_table(110, 2, style='Table Grid')
    for i in range(110): t.cell(i, 1).text = f'Hàng {i}'
    t.cell(0, 0).merge(t.cell(109, 0)); t.cell(0, 0).paragraphs[0].text = 'Gộp'; d.add_paragraph('Hết bảng')
@case('chú thích hình neo và đoạn chỉ có hình vẽ ở cuối')
def hinh_cuoi(d):
    body(d); raw(d, f'<w:p {W} xmlns:v="urn:schemas-microsoft-com:vml"><w:r><w:pict><v:line style="position:absolute;margin-left:0;margin-top:6pt;width:200pt;height:0" from="0,0" to="200pt,0" strokeweight="1pt"/></w:pict></w:r></w:p>')
@case('danh sách nhiều cấp kết thúc bằng mục trống')
def danh_sach(d): [d.add_paragraph(f'Mục {i} ' + 'nội dung mục danh sách dài ' * 6, style='List Number' if i % 3 else 'List Bullet') for i in range(1, 90)]; d.add_paragraph(style='List Bullet')
@case('ngắt cột và ngắt dòng ở cuối đoạn')
def ngat_cot(d):
    fill(d, 1, 20); d.paragraphs[-1].add_run().add_break(WD_BREAK.COLUMN); fill(d, 20, 40); [d.paragraphs[-1].add_run().add_break() for _ in range(12)]

os.makedirs(OUT, exist_ok=True); out = []
for id_, name, f in CASES:
    d = Document(); s = d.sections[0]; s.page_width, s.page_height = Cm(21), Cm(29.7); d.styles['Normal'].font.name = 'Times New Roman'; d.styles['Normal'].font.size = Pt(13)
    f(d); d.save(os.path.join(OUT, id_ + '.docx')); out.append({'id': id_, 'name': name})
print(json.dumps(out, ensure_ascii=False))
