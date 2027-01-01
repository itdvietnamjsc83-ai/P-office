# Tệp Word dài vài trăm trang đủ ngữ cảnh thường gặp (góp ý 17/12/2026 13:04 – W28: "tài liệu vài trăm trang có đủ ngữ cảnh
# bảng dài ngắn, hình vẽ, chữ to nhỏ, màu chữ, mục lục, vẽ…"). Lưu ĐÚNG như Word 2016 lưu:
#  - trang bìa (trang đầu khác: không đầu/chân trang), tiêu đề cỡ 24 màu đỏ sẫm, đường kẻ + hộp văn bản neo trang
#  - MỤC LỤC (trường TOC \o "1-3" \h \z \u, kết quả cũ trong tệp), đề mục Heading 1–3 (Chương mỗi chương sang trang mới)
#  - đầu trang chữ nghiêng có viền dưới, chân trang số trang (trường PAGE / NUMPAGES)
#  - đoạn thân: căn đều, thụt dòng đầu 1 cm, giãn dòng 1,15; chữ đậm/nghiêng/gạch chân, màu đỏ/xanh/lục, tô sáng, phông Arial,
#    cỡ 9–20; danh sách dấu đầu dòng và đánh số
#  - bảng ngắn có kẻ, bảng dài 60–140 hàng (hàng tiêu đề lặp lại, hàng nhiều đoạn, hàng không cho ngắt, ô gộp ngang/dọc)
#  - ảnh nội dòng + chú thích, hình vẽ neo theo đoạn (chữ nhật có chữ, mũi tên, đường kẻ), một section ngang có bảng rộng
# python3 -I make_big_doc.py <tệp.docx> [số chương = 22]
import shutil
import sys, os, io, random
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import docx  # noqa: E402
from docx.shared import Pt, Mm, RGBColor  # noqa: E402
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX, WD_BREAK  # noqa: E402
from docx.enum.section import WD_ORIENT, WD_SECTION  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from lxml import etree  # noqa: E402
from make_shapes_docx import frag, anchor, pos, line_wsp  # noqa: E402

random.seed(28)
WNS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
def wx(xml): return etree.fromstring(xml.replace('<w:', f'<w:', 1).replace('>', f' {WNS}>', 1) if WNS not in xml else xml)

WORDS = ('dự án chuyển đổi số hạ tầng nền tảng dữ liệu dùng chung cơ quan nhà nước phần mềm ứng dụng kết nối liên thông '
         'an toàn thông tin bảo mật hệ thống máy chủ trung tâm điều hành người dân doanh nghiệp dịch vụ công trực tuyến '
         'quy trình nghiệp vụ hiệu quả đầu tư nguồn vốn ngân sách tổng mức kinh phí thời gian thực hiện giải pháp kỹ thuật '
         'công nghệ điện toán đám mây đào tạo chuyển giao vận hành bảo trì thẩm định phê duyệt hồ sơ báo cáo').split()
CH_T = ['Sự cần thiết đầu tư', 'Mục tiêu và quy mô', 'Hiện trạng hạ tầng', 'Phương án công nghệ', 'Thiết kế hệ thống',
        'An toàn thông tin', 'Tổ chức thực hiện', 'Tổng mức đầu tư', 'Hiệu quả kinh tế xã hội', 'Kế hoạch triển khai',
        'Đào tạo và chuyển giao', 'Vận hành và bảo trì', 'Quản lý rủi ro', 'Đánh giá tác động', 'Phụ lục kỹ thuật']
COLORS = [RGBColor(0xC0, 0x00, 0x00), RGBColor(0x1F, 0x4E, 0x79), RGBColor(0x38, 0x76, 0x1D), RGBColor(0x7F, 0x3F, 0x98)]

def words(n):
    s = ' '.join(random.choice(WORDS) for _ in range(n))
    return s[0].upper() + s[1:]

def no_theme(style_or_run_el):
    rpr = style_or_run_el.find(qn('w:rPr'))
    if rpr is None: return
    f = rpr.find(qn('w:rFonts'))
    if f is not None:
        for a in ('w:asciiTheme', 'w:hAnsiTheme', 'w:eastAsiaTheme', 'w:cstheme'):
            if f.get(qn(a)) is not None: del f.attrib[qn(a)]

def set_font(st, name, size, bold=None, color=None):
    st.font.name = name; st.font.size = Pt(size)
    if bold is not None: st.font.bold = bold
    st.font.color.rgb = color
    rpr = st.element.get_or_add_rPr(); f = rpr.find(qn('w:rFonts'))
    if f is None: f = etree.SubElement(rpr, qn('w:rFonts'))
    for a in ('w:ascii', 'w:hAnsi', 'w:cs', 'w:eastAsia'): f.set(qn(a), name)
    no_theme(st.element)

def field(p, instr, cached='1', size=None):
    def r(xml):
        rr = etree.fromstring(f'<w:r {WNS}>' + (f'<w:rPr><w:sz w:val="{size * 2}"/></w:rPr>' if size else '') + xml + '</w:r>')
        p._p.append(rr)
    r('<w:fldChar w:fldCharType="begin"/>'); r(f'<w:instrText xml:space="preserve"> {instr} </w:instrText>')
    r('<w:fldChar w:fldCharType="separate"/>'); r(f'<w:t>{cached}</w:t>'); r('<w:fldChar w:fldCharType="end"/>')

def body_para(d, n_runs=None, style=None):
    p = d.add_paragraph(style=style)
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    for k in range(n_runs or random.randint(5, 9)):
        r = p.add_run(words(random.randint(5, 12)) + ('. ' if k % 3 == 2 else ', '))
        m = random.random()
        if m < 0.08: r.bold = True
        elif m < 0.14: r.italic = True
        elif m < 0.17: r.underline = True
        elif m < 0.22: r.font.color.rgb = random.choice(COLORS)
        elif m < 0.24: r.font.highlight_color = WD_COLOR_INDEX.YELLOW
        elif m < 0.26: r.font.name = 'Arial'; r.font.size = Pt(12)
        elif m < 0.28: r.font.size = Pt(16); r.font.color.rgb = COLORS[1]
    return p

def cell_text(cell, txt, bold=False, align=None, size=None, color=None):
    p = cell.paragraphs[0]
    r = p.add_run(txt); r.bold = bold
    if size: r.font.size = Pt(size)
    if color: r.font.color.rgb = color
    if align is not None: p.alignment = align
    return p

def tbl_header(row):
    trpr = row._tr.get_or_add_trPr(); trpr.append(etree.fromstring(f'<w:tblHeader {WNS}/>'))

def cant_split(row):
    trpr = row._tr.get_or_add_trPr(); trpr.append(etree.fromstring(f'<w:cantSplit {WNS}/>'))

def shade(cell, fill):
    tcpr = cell._tc.get_or_add_tcPr(); tcpr.append(etree.fromstring(f'<w:shd {WNS} w:val="clear" w:color="auto" w:fill="{fill}"/>'))

def caption(d, txt):
    p = d.add_paragraph(style='Caption'); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(txt); r.italic = True; r.font.size = Pt(12); r.font.color.rgb = RGBColor(0, 0, 0)
    return p

def widths(t, mm):
    """độ rộng cột như Word lưu: w:gridCol + w:tcW từng ô (ô gộp ngang = tổng các cột)"""
    t.autofit = False
    for i, w in enumerate(mm): t.columns[i].width = Mm(w)
    for row in t.rows:
        seen = []
        for i, c in enumerate(row.cells):
            if any(c._tc is x for x in seen): continue
            seen.append(c._tc)
            span = int(c._tc.tcPr.find(qn('w:gridSpan')).get(qn('w:val'))) if c._tc.tcPr is not None and c._tc.tcPr.find(qn('w:gridSpan')) is not None else 1
            c.width = Mm(sum(mm[i:i + span]))

def short_table(d, k, s):
    caption(d, f'Bảng {k}.{s}: Tổng hợp {words(4).lower()}')
    t = d.add_table(rows=1, cols=4); t.style = 'Table Grid'
    for c, h in zip(t.rows[0].cells, ['TT', 'Hạng mục', 'Đơn vị', 'Giá trị']):
        cell_text(c, h, True, WD_ALIGN_PARAGRAPH.CENTER); shade(c, 'D9E2F3')
    for i in range(random.randint(3, 6)):
        cs = t.add_row().cells
        cell_text(cs[0], str(i + 1), align=WD_ALIGN_PARAGRAPH.CENTER); cell_text(cs[1], words(random.randint(3, 9)))
        cell_text(cs[2], random.choice(['Bộ', 'Gói', 'Tháng', 'Người']), align=WD_ALIGN_PARAGRAPH.CENTER)
        cell_text(cs[3], f'{random.randint(1, 900):,}'.replace(',', '.'), align=WD_ALIGN_PARAGRAPH.RIGHT)
    cs = t.add_row().cells; m = cs[0].merge(cs[2]); m.paragraphs[0].text = ''; cell_text(m, 'Tổng cộng', True, WD_ALIGN_PARAGRAPH.CENTER)
    cell_text(cs[3], f'{random.randint(1000, 9000):,}'.replace(',', '.'), True, WD_ALIGN_PARAGRAPH.RIGHT, color=COLORS[0])
    widths(t, (12, 93, 25, 35))

def long_table(d, k, n):
    caption(d, f'Bảng {k}.L: Danh mục chi tiết {words(3).lower()} ({n} hàng)')
    t = d.add_table(rows=2, cols=5); t.style = 'Table Grid'
    hdr = ['STT', 'Nội dung công việc', 'Yêu cầu kỹ thuật', 'Khối lượng', 'Ghi chú']
    for c, h in zip(t.rows[0].cells, hdr): cell_text(c, h, True, WD_ALIGN_PARAGRAPH.CENTER); shade(c, 'FCE4D6')
    for i, c in enumerate(t.rows[1].cells): cell_text(c, f'({i + 1})', False, WD_ALIGN_PARAGRAPH.CENTER, 10)
    tbl_header(t.rows[0]); tbl_header(t.rows[1])
    i = 0
    while i < n:
        cs = t.add_row().cells
        if i % 25 == 0:  # hàng nhóm: gộp ngang toàn bảng, chữ đậm màu
            m = cs[0].merge(cs[4]); cell_text(m, f'Nhóm {i // 25 + 1}: {words(5)}', True, color=COLORS[1]); shade(m, 'F2F2F2')
            cant_split(t.rows[-1]); i += 1; continue
        cell_text(cs[0], str(i), align=WD_ALIGN_PARAGRAPH.CENTER)
        cell_text(cs[1], words(random.randint(4, 14)))
        p = cell_text(cs[2], words(random.randint(6, 20)))
        if i % 9 == 4:  # hàng cao: nhiều đoạn trong ô – được phép ngắt qua trang
            for _ in range(random.randint(4, 9)): cs[2].add_paragraph(words(random.randint(10, 22)))
        cell_text(cs[3], f'{random.randint(1, 500)}', align=WD_ALIGN_PARAGRAPH.RIGHT)
        cell_text(cs[4], random.choice(['', 'Bắt buộc', 'Tùy chọn', words(3)]), size=11, color=COLORS[0] if i % 11 == 0 else None)
        if i % 17 == 8 and i + 1 < n:  # ô gộp dọc hai hàng ở cột Ghi chú
            nx = t.add_row().cells
            cell_text(nx[0], str(i + 1), align=WD_ALIGN_PARAGRAPH.CENTER); cell_text(nx[1], words(6)); cell_text(nx[2], words(8)); cell_text(nx[3], '1', align=WD_ALIGN_PARAGRAPH.RIGHT)
            cs[4].merge(nx[4]); i += 1
        i += 1
    widths(t, (12, 45, 68, 20, 20))

def picture(d, k, s):
    from PIL import Image, ImageDraw
    im = Image.new('RGB', (480, 240), (235, 242, 250)); g = ImageDraw.Draw(im)
    for j in range(8):
        h = random.randint(30, 200); g.rectangle((30 + j * 55, 230 - h, 70 + j * 55, 230), fill=(31, 78, 121) if j % 2 else (192, 0, 0))
    g.line((10, 230, 470, 230), fill=(0, 0, 0), width=2)
    b = io.BytesIO(); im.save(b, 'PNG'); b.seek(0)
    p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.first_line_indent = Mm(0)
    p.add_run().add_picture(b, width=Mm(110))
    caption(d, f'Hình {k}.{s}: Biểu đồ {words(3).lower()}')

def shapes(d, k):
    """chữ nhật có chữ (hộp văn bản tô màu), mũi tên, đường kẻ – neo theo đoạn, chữ không bao quanh (như vẽ sơ đồ trên Word)"""
    p = body_para(d, 4)
    rect = ('<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1620000" cy="540000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
            '<a:solidFill><a:srgbClr val="DEEAF6"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="1F4E79"/></a:solidFill></a:ln></wps:spPr>'
            f'<wps:txbx><w:txbxContent><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:color w:val="1F4E79"/><w:sz w:val="22"/></w:rPr><w:t>Khối {k}A</w:t></w:r></w:p></w:txbxContent></wps:txbx>'
            '<wps:bodyPr rot="0" anchor="ctr"/></wps:wsp>')
    rect2 = rect.replace('DEEAF6', 'FFF2CC').replace(f'Khối {k}A', f'Khối {k}B')
    arrow = line_wsp(900000, 0, '<a:srgbClr val="C00000"/>', 19050, '<a:tailEnd type="triangle"/>')
    sp = d.add_paragraph(); sp.paragraph_format.first_line_indent = Mm(0)
    for _ in range(4): sp.add_run().add_break()
    sp._p.append(frag(f'<mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>{anchor(rect, 1620000, 540000, pos("h", "column", 180000), pos("v", "paragraph", 90000), name="Rectangle")}</w:drawing></mc:Choice></mc:AlternateContent>'))
    sp._p.append(frag(f'<mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>{anchor(arrow, 900000, 0, pos("h", "column", 1890000), pos("v", "paragraph", 360000), name="Straight Arrow Connector")}</w:drawing></mc:Choice></mc:AlternateContent>'))
    sp._p.append(frag(f'<mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>{anchor(rect2, 1620000, 540000, pos("h", "column", 2880000), pos("v", "paragraph", 90000), name="Rectangle")}</w:drawing></mc:Choice></mc:AlternateContent>'))
    caption(d, f'Sơ đồ {k}: Luồng xử lý giữa hai khối')

HEADS = []  # (cấp, chữ, tên dấu trang _Toc)

def head(d, text, level):
    h = d.add_heading(text, level)
    name = f'_Toc{500000000 + len(HEADS)}'
    bid = 1000 + len(HEADS)
    h._p.insert(1 if h._p.pPr is not None else 0, etree.fromstring(f'<w:bookmarkStart {WNS} w:id="{bid}" w:name="{name}"/>'))
    h._p.append(etree.fromstring(f'<w:bookmarkEnd {WNS} w:id="{bid}"/>'))
    HEADS.append((level, text, name))
    return h

def toc_styles(d):
    """kiểu toc 1–3 như Word 2016 (dựa trên Normal, thụt 0/0,39/0,78 cm, cách sau 5 pt) + kiểu ký tự Hyperlink"""
    st = d.styles.element
    for n, ind in ((1, 0), (2, 220), (3, 440)):
        st.append(etree.fromstring(f'<w:style {WNS} w:type="paragraph" w:styleId="TOC{n}"><w:name w:val="toc {n}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>'
                                   f'<w:autoRedefine/><w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:pPr><w:spacing w:after="100"/><w:ind w:left="{ind}" w:firstLine="0"/></w:pPr>'
                                   + ('<w:rPr><w:b/></w:rPr>' if n == 1 else '') + '</w:style>'))
    st.append(etree.fromstring(f'<w:style {WNS} w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:basedOn w:val="DefaultParagraphFont"/>'
                               '<w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:rPr><w:color w:val="0563C1" w:themeColor="hyperlink"/><w:u w:val="single"/></w:rPr></w:style>'))

def toc_xml(pages):
    """mục lục như Word lưu: w:sdt (Table of Contents) chứa trường TOC trải nhiều đoạn; mỗi mục là HYPERLINK \\l tới dấu trang _Toc
    của đề mục + tab dấu chấm + trường PAGEREF (kết quả = số trang lúc Word cập nhật lần cuối)."""
    R = '<w:rPr><w:noProof/><w:webHidden/></w:rPr>'
    ps = []
    for i, (lv, text, name) in enumerate(HEADS):
        begin = ('<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r>'
                 '<w:r><w:fldChar w:fldCharType="separate"/></w:r>') if i == 0 else ''
        t = text.replace('&', '&amp;').replace('<', '&lt;')
        ps.append(f'<w:p><w:pPr><w:pStyle w:val="TOC{lv}"/><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9061"/></w:tabs><w:rPr><w:noProof/></w:rPr></w:pPr>{begin}'
                  f'<w:hyperlink w:anchor="{name}" w:history="1"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/><w:noProof/></w:rPr><w:t>{t}</w:t></w:r>'
                  f'<w:r>{R}<w:tab/></w:r><w:r>{R}<w:fldChar w:fldCharType="begin"/></w:r><w:r>{R}<w:instrText xml:space="preserve"> PAGEREF {name} \\h </w:instrText></w:r>'
                  f'<w:r>{R}</w:r><w:r>{R}<w:fldChar w:fldCharType="separate"/></w:r><w:r>{R}<w:t>{pages.get(name, 0)}</w:t></w:r><w:r>{R}<w:fldChar w:fldCharType="end"/></w:r></w:hyperlink></w:p>')
    ps.append('<w:p><w:r><w:rPr><w:b/><w:bCs/><w:noProof/></w:rPr><w:fldChar w:fldCharType="end"/></w:r></w:p>')
    return (f'<w:sdt {WNS}><w:sdtPr><w:id w:val="-1438980521"/><w:docPartObj><w:docPartGallery w:val="Table of Contents"/><w:docPartUnique/></w:docPartObj></w:sdtPr>'
            '<w:sdtEndPr><w:rPr><w:b/><w:bCs/><w:noProof/></w:rPr></w:sdtEndPr><w:sdtContent>' + ''.join(ps) + '</w:sdtContent></w:sdt>')

def lo_pages(path):
    """số trang của từng đề mục theo LibreOffice (dựng thử tệp → PDF → tìm chữ đề mục từng trang, theo thứ tự)"""
    import subprocess, tempfile
    out = tempfile.mkdtemp()
    subprocess.run(['soffice', '--headless', '--convert-to', 'pdf', '--outdir', out, path], check=True, capture_output=True, timeout=300)
    pdf = os.path.join(out, os.path.basename(path)[:-5] + '.pdf')
    txt = subprocess.run(['pdftotext', pdf, '-'], check=True, capture_output=True).stdout.decode()
    pg = [' '.join(x.split()) for x in txt.split('\f')]
    if pg and not pg[-1].strip(): pg.pop()
    res = {'': len(pg)}  # '' = tổng số trang
    k = next(i for i, x in enumerate(pg) if 'Chương 1. ' in x and 'MỤC LỤC' not in x)  # trang Chương 1 (sau mục lục)
    for lv, text, name in HEADS:
        key = ' '.join(text.split())[:28]
        while k < len(pg) and key not in pg[k]: k += 1
        if k >= len(pg): raise SystemExit(f'không thấy đề mục {text}')
        res[name] = k + 1
    return res

def build(path, chapters, pages=None):
    pages = pages or {}
    HEADS.clear(); random.seed(28)
    d = docx.Document()
    st = d.styles['Normal']; set_font(st, 'Times New Roman', 13)
    pf = st.paragraph_format; pf.space_after = Pt(6); pf.line_spacing = 1.15; pf.first_line_indent = Mm(10)
    for name, size, color in (('Heading 1', 16, RGBColor(0xC0, 0, 0)), ('Heading 2', 14, RGBColor(0x1F, 0x4E, 0x79)), ('Heading 3', 13, RGBColor(0, 0, 0))):
        h = d.styles[name]; set_font(h, 'Times New Roman', size, True, color)
        h.paragraph_format.first_line_indent = Mm(0); h.paragraph_format.space_before = Pt(12); h.paragraph_format.space_after = Pt(6)
        h.paragraph_format.keep_with_next = True
    d.styles['Heading 3'].font.italic = True
    d.styles['Heading 1'].paragraph_format.page_break_before = True
    d.styles['Heading 1'].paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for name in ('List Bullet', 'List Number', 'Caption'):
        s = d.styles[name]; set_font(s, 'Times New Roman', 13 if name != 'Caption' else 12); s.paragraph_format.first_line_indent = None
    sec = d.sections[0]
    sec.page_width, sec.page_height = Mm(210), Mm(297)
    sec.top_margin, sec.bottom_margin, sec.left_margin, sec.right_margin = Mm(20), Mm(20), Mm(30), Mm(15)
    sec.header_distance, sec.footer_distance = Mm(10), Mm(10)
    sec.different_first_page_header_footer = True
    hp = sec.header.paragraphs[0]; hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT; hp.paragraph_format.first_line_indent = Mm(0)
    r = hp.add_run('Báo cáo nghiên cứu khả thi – Dự án chuyển đổi số tỉnh'); r.italic = True; r.font.size = Pt(10); r.font.color.rgb = RGBColor(0x59, 0x59, 0x59)
    hp._p.get_or_add_pPr().append(etree.fromstring(f'<w:pBdr {WNS}><w:bottom w:val="single" w:sz="4" w:space="1" w:color="808080"/></w:pBdr>'))
    fp = sec.footer.paragraphs[0]; fp.alignment = WD_ALIGN_PARAGRAPH.CENTER; fp.paragraph_format.first_line_indent = Mm(0)
    fp.add_run('Trang ').font.size = Pt(11); field(fp, 'PAGE', '2', 11); fp.add_run(' / ').font.size = Pt(11); field(fp, 'NUMPAGES', '300', 11)

    # ---- trang bìa
    for _ in range(3): d.add_paragraph()
    p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.first_line_indent = Mm(0)
    r = p.add_run('ỦY BAN NHÂN DÂN TỈNH'); r.bold = True; r.font.size = Pt(14)
    p._p.append(frag(f'<mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>{anchor(line_wsp(1800000), 1800000, 0, pos("h", "margin", align="center"), pos("v", "paragraph", 260000), name="Straight Connector")}</w:drawing></mc:Choice></mc:AlternateContent>'))
    for _ in range(6): d.add_paragraph()
    p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.first_line_indent = Mm(0)
    r = p.add_run('BÁO CÁO NGHIÊN CỨU KHẢ THI'); r.bold = True; r.font.size = Pt(24); r.font.color.rgb = RGBColor(0x9C, 0, 0x06)
    p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.first_line_indent = Mm(0)
    r = p.add_run('DỰ ÁN XÂY DỰNG NỀN TẢNG CHUYỂN ĐỔI SỐ CẤP TỈNH'); r.bold = True; r.font.size = Pt(18); r.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)
    tb = ('<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2520000" cy="360000"/></a:xfrm>'
          '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>'
          '<a:ln w="9525"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></a:ln></wps:spPr>'
          '<wps:txbx><w:txbxContent><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:color w:val="C00000"/><w:sz w:val="26"/></w:rPr><w:t>HỒ SƠ TRÌNH THẨM ĐỊNH</w:t></w:r></w:p></w:txbxContent></wps:txbx>'
          '<wps:bodyPr rot="0" vert="horz" wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720" anchor="ctr"><a:noAutofit/></wps:bodyPr></wps:wsp>')
    p._p.append(frag(f'<mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>{anchor(tb, 2520000, 360000, pos("h", "margin", align="center"), pos("v", "page", 7560000), name="Text Box")}</w:drawing></mc:Choice></mc:AlternateContent>'))
    for _ in range(12): d.add_paragraph()
    p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.first_line_indent = Mm(0)
    r = p.add_run('Tháng 12 năm 2026'); r.italic = True; r.font.size = Pt(13)

    # ---- mục lục (trang 2)
    p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.first_line_indent = Mm(0)
    p.paragraph_format.page_break_before = True
    r = p.add_run('MỤC LỤC'); r.bold = True; r.font.size = Pt(16)
    toc_at = len(d.element.body) - 1  # mục lục chèn vào đây (trước sectPr lúc này) sau khi biết đủ đề mục

    # ---- các chương
    for k in range(1, chapters + 1):
        title = CH_T[(k - 1) % len(CH_T)]
        landscape = k == 6
        if landscape:
            ns = d.add_section(WD_SECTION.NEW_PAGE)
            ns.orientation = WD_ORIENT.LANDSCAPE; ns.page_width, ns.page_height = Mm(297), Mm(210)
            ns.top_margin, ns.bottom_margin, ns.left_margin, ns.right_margin = Mm(20), Mm(20), Mm(20), Mm(20)
        head(d, f'Chương {k}. {title.upper()}', 1)
        for _ in range(2): body_para(d)
        for s in range(1, 5):
            head(d, f'{k}.{s}. {title} – {words(3).lower()}', 2)
            for _ in range(random.randint(2, 4)): body_para(d)
            if s == 1:
                p = d.add_paragraph(); p.paragraph_format.first_line_indent = Mm(0); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                r = p.add_run(f'Lưu ý quan trọng của chương {k}'); r.bold = True; r.font.size = Pt(20); r.font.color.rgb = COLORS[k % 4]
                p = d.add_paragraph(); r = p.add_run('Ghi chú cỡ chữ nhỏ: ' + words(30)); r.font.size = Pt(9); r.italic = True
            if s == 2:
                for _ in range(4): d.add_paragraph(words(random.randint(8, 18)), style='List Bullet')
            if s == 3:
                for _ in range(3): d.add_paragraph(words(random.randint(8, 18)), style='List Number')
            for ss in range(1, random.randint(2, 3) + 1):
                head(d, f'{k}.{s}.{ss}. {words(4)}', 3)
                for _ in range(random.randint(2, 4)): body_para(d)
            if (k + s) % 3 == 0: short_table(d, k, s)
            if (k * s) % 5 == 1: picture(d, k, s)
            if s == 4 and k % 2 == 0: shapes(d, k)
            if s == 2 and k % 3 == 0: long_table(d, k, 60 + (k * 13) % 80)
        if landscape:
            caption(d, f'Bảng {k}.R: Bảng rộng trên trang nằm ngang')
            t = d.add_table(rows=1, cols=10); t.style = 'Table Grid'
            for i, c in enumerate(t.rows[0].cells): cell_text(c, f'Cột {i + 1}', True, WD_ALIGN_PARAGRAPH.CENTER)
            tbl_header(t.rows[0])
            for _ in range(30):
                for c in t.add_row().cells: cell_text(c, words(random.randint(1, 4)), size=11)
            ns = d.add_section(WD_SECTION.NEW_PAGE)
            ns.orientation = WD_ORIENT.PORTRAIT; ns.page_width, ns.page_height = Mm(210), Mm(297)
            ns.top_margin, ns.bottom_margin, ns.left_margin, ns.right_margin = Mm(20), Mm(20), Mm(30), Mm(15)
    d.add_paragraph()
    p = d.add_paragraph('HẾT TÀI LIỆU'); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.runs[0].bold = True
    toc_styles(d)
    sdt = etree.fromstring(toc_xml(pages))
    d.element.body.insert(toc_at, sdt)
    d.save(path)

if __name__ == '__main__':
    import json
    n = int(sys.argv[2]) if len(sys.argv) > 2 else 22
    build(sys.argv[1], n)                      # lần 1: số trang trong mục lục = 0
    # máy không có LibreOffice (máy Mac của GitHub): vẫn có tài liệu dài để thử, mục lục để số trang 0, không ghi tệp .pages.json
    if not shutil.which('soffice'): sys.exit(0)
    lo = lo_pages(sys.argv[1])
    build(sys.argv[1], n, lo)                  # lần 2: số trang thật (như Word sau Cập nhật mục lục)
    # trang của từng đề mục theo LibreOffice (đối chiếu khi kiểm thử): [cấp, chữ, trang]; total = tổng số trang
    with open(sys.argv[1][:-5] + '.pages.json', 'w', encoding='utf-8') as fo:
        json.dump({'total': lo[''], 'heads': [[lv, text, lo[name]] for lv, text, name in HEADS]}, fo, ensure_ascii=False)
