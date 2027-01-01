# Trang ngang xen trang dọc theo section (góp ý W29, 17/12/2026): tài liệu dọc – phụ lục ngang có bảng rộng 12 cột
# qua nhiều trang (hàng tiêu đề lặp) – dọc. Lề xoay theo hướng giấy như Word (dọc: trên 20, dưới 20, trái 30, phải 15 mm;
# ngang: trên 30, dưới 15, trái 20, phải 20 mm), đầu trang chung, chân trang có số trang.
# python3 -I make_orient_sections.py <tệp.docx>   → kèm <tệp>.pages.json: khổ giấy và dòng đầu từng trang theo LibreOffice
import json, os, shutil, subprocess, sys, tempfile
import docx
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.shared import Pt, Mm
from docx.oxml import OxmlElement

OUT = sys.argv[1]
d = docx.Document()
st = d.styles['Normal']; st.font.name = 'Times New Roman'; st.font.size = Pt(13)
st.paragraph_format.space_after = Pt(6)


def margins(s, t, b, l, r):
    s.top_margin, s.bottom_margin, s.left_margin, s.right_margin = Mm(t), Mm(b), Mm(l), Mm(r)
    s.header_distance, s.footer_distance = Mm(10), Mm(10)


def page_field(p):
    r = p.add_run()
    for kind, txt in (('begin', None), (None, ' PAGE '), ('separate', None), (None, '1'), ('end', None)):
        if kind:
            fc = OxmlElement('w:fldChar'); fc.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}fldCharType', kind); r._r.append(fc)
        elif txt == ' PAGE ':
            it = OxmlElement('w:instrText'); it.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve'); it.text = txt; r._r.append(it)
        else:
            t = OxmlElement('w:t'); t.text = txt; r._r.append(t)


s1 = d.sections[0]
s1.page_width, s1.page_height, s1.orientation = Mm(210), Mm(297), WD_ORIENT.PORTRAIT
margins(s1, 20, 20, 30, 15)
s1.header.paragraphs[0].text = 'Báo cáo thuyết minh – phần dọc và phụ lục ngang'
fp = s1.footer.paragraphs[0]; fp.alignment = 1; page_field(fp)

d.add_heading('BÁO CÁO THUYẾT MINH', level=1)
LINE = 'Nội dung thuyết minh phần dọc, trình bày theo thể thức văn bản hành chính, kiểm tra chia trang khi tài liệu có phụ lục khổ ngang xen giữa.'
for i in range(26):
    d.add_paragraph(f'Đoạn {i + 1}. {LINE}')

# ---- section 2: phụ lục khổ ngang ----
s2 = d.add_section(WD_SECTION.NEW_PAGE)
s2.orientation = WD_ORIENT.LANDSCAPE
s2.page_width, s2.page_height = Mm(297), Mm(210)
margins(s2, 30, 15, 20, 20)
d.add_heading('PHỤ LỤC 1. BẢNG TỔNG HỢP KHỐI LƯỢNG (KHỔ NGANG)', level=2)
d.add_paragraph('Bảng dưới đây rộng 12 cột, chỉ đặt vừa trên trang ngang; chữ trong phụ lục dàn theo bề rộng trang ngang.')
cols = ['STT', 'Hạng mục', 'Đơn vị', 'Khối lượng', 'Đơn giá', 'Thành tiền', 'Năm 1', 'Năm 2', 'Năm 3', 'Nguồn vốn', 'Đơn vị thực hiện', 'Ghi chú']
W = [10, 48, 16, 20, 22, 26, 18, 18, 18, 22, 25, 14]   # tổng 257 mm = 297 − 20 − 20
t = d.add_table(rows=1, cols=12); t.style = 'Table Grid'; t.autofit = False
for col, w in zip(t.columns, W): col.width = Mm(w)   # lưới cột (w:gridCol) – Word và LibreOffice cùng độ rộng cột
hdr = t.rows[0]; trPr = hdr._tr.get_or_add_trPr(); trPr.append(OxmlElement('w:tblHeader'))
for c, txt, w in zip(hdr.cells, cols, W):
    c.width = Mm(w); r = c.paragraphs[0].add_run(txt); r.bold = True; r.font.size = Pt(11)
for i in range(34):
    row = t.add_row()
    vals = [str(i + 1), f'Hạng mục đầu tư số {i + 1} gồm thiết bị và phần mềm', 'Gói', str(1 + i % 4), f'{(i % 7 + 1) * 125}.000', f'{(i % 7 + 1) * 125 * (1 + i % 4)}.000', '30%', '40%', '30%', 'NSNN', 'Sở Thông tin', '']
    for c, v, w in zip(row.cells, vals, W):
        c.width = Mm(w); c.paragraphs[0].paragraph_format.space_after = Pt(0); c.paragraphs[0].add_run(v).font.size = Pt(11)
d.add_paragraph('Ghi chú sau bảng phụ lục: số liệu tổng hợp theo dự toán được duyệt, đơn vị tính nghìn đồng.')

# ---- section 3: trở lại khổ dọc ----
s3 = d.add_section(WD_SECTION.NEW_PAGE)
s3.orientation = WD_ORIENT.PORTRAIT
s3.page_width, s3.page_height = Mm(210), Mm(297)
margins(s3, 20, 20, 30, 15)
d.add_heading('KẾT LUẬN VÀ KIẾN NGHỊ', level=1)
for i in range(18):
    d.add_paragraph(f'Kết luận {i + 1}. {LINE}')
d.save(OUT)

# ---------- khổ giấy và dòng đầu từng trang theo LibreOffice ----------
if shutil.which('soffice'):
    tmp = tempfile.mkdtemp()
    subprocess.run(['soffice', '-env:UserInstallation=file:///tmp/lo-orient-profile', '--headless', '--convert-to', 'pdf', '--outdir', tmp, OUT], capture_output=True, timeout=300)
    pdf = os.path.join(tmp, os.path.splitext(os.path.basename(OUT))[0] + '.pdf')
    from pypdf import PdfReader
    rd = PdfReader(pdf)
    pages = []
    for k, pg in enumerate(rd.pages):
        w = float(pg.mediabox.width) * 25.4 / 72; h = float(pg.mediabox.height) * 25.4 / 72
        txt = subprocess.run(['pdftotext', '-layout', '-f', str(k + 1), '-l', str(k + 1), pdf, '-'], capture_output=True, text=True).stdout
        lines = [x.strip() for x in txt.splitlines() if x.strip()]
        body = [x for x in lines if not x.startswith('Báo cáo thuyết minh') and not x.isdigit()]
        pages.append({'w': round(w), 'h': round(h), 'first': body[0] if body else '', 'last': body[-1] if body else ''})
    json.dump({'pages': pages}, open(os.path.splitext(OUT)[0] + '.pages.json', 'w'), ensure_ascii=False, indent=1)
    print(len(pages), 'trang:', ', '.join(f"{p['w']}×{p['h']}" for p in pages))
