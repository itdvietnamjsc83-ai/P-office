"""Bộ tệp mẫu Word vận hành thử (22/12/2026, người dùng: "tạo template vận hành thử nhiều trường hợp nhất có thể").
python3 -I make_mau_word.py <thư mục ra>  → 01-phong-chu, 02-bang-dai, 03-hinh-ve, 04-cau-truc, 05-tong-hop.docx
Mỗi tệp mở trong Word → Lưu thành PDF để làm bản đối chiếu từng dòng/từng trang với P.Office."""
import sys, os, copy
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from common import *  # noqa
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH as AL, WD_LINE_SPACING as LS, WD_BREAK, WD_TAB_ALIGNMENT as TA, WD_TAB_LEADER as TL, WD_COLOR_INDEX as HL, WD_UNDERLINE as UL
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT as TAL, WD_CELL_VERTICAL_ALIGNMENT as VA
from docx.oxml.ns import qn

OUT = sys.argv[1] if len(sys.argv) > 1 else '.'
FONTS = ['Times New Roman', 'Arial', 'Calibri', 'Cambria', 'Tahoma', 'Verdana', 'Courier New', 'Georgia', 'Segoe UI', 'Garamond', 'Book Antiqua', 'Palatino Linotype']


def base(doc, font='Times New Roman', size=13):
    st = doc.styles['Normal']; st.font.name = font; st.font.size = Pt(size)
    st.element.rPr.rFonts.set(qn('w:eastAsia'), font); st.element.rPr.rFonts.set(qn('w:cs'), font)
    pf = st.paragraph_format; pf.space_before = Pt(3); pf.space_after = Pt(3); pf.line_spacing = 1.2; pf.alignment = AL.JUSTIFY
    for s in doc.sections:
        s.page_width, s.page_height = Cm(21), Cm(29.7)
        s.top_margin = s.bottom_margin = Cm(2); s.left_margin = Cm(3); s.right_margin = Cm(2)
    for lv, sz in ((1, 14), (2, 13), (3, 13), (4, 13)):
        h = doc.styles[f'Heading {lv}']; h.font.name = font; h.font.size = Pt(sz); h.font.bold = True; h.font.color.rgb = RGBColor(0, 0, 0)
        rf = h.element.rPr.rFonts; rf.set(qn('w:ascii'), font); rf.set(qn('w:hAnsi'), font)
        for a in ('w:asciiTheme', 'w:hAnsiTheme', 'w:eastAsiaTheme', 'w:cstheme'):
            if rf.get(qn(a)) is not None: del rf.attrib[qn(a)]
        h.paragraph_format.space_before = Pt(12 if lv == 1 else 6); h.paragraph_format.space_after = Pt(6)
    return doc


def footer_page(doc, sec=None):
    for s in ([sec] if sec else doc.sections[:1]):  # các section sau nối chân trang section đầu
        p = s.footer.paragraphs[0]; p.alignment = AL.CENTER
        p.add_run('Trang ')
        add_field(p, 'PAGE', '1'); p.add_run(' / '); add_field(p, 'NUMPAGES', '1')


def para(doc, text, **k):
    p = doc.add_paragraph()
    r = p.add_run(text)
    for a, v in k.items():
        if a == 'font': r.font.name = v; r._r.get_or_add_rPr().get_or_add_rFonts().set(qn('w:hAnsi'), v)
        elif a == 'size': r.font.size = Pt(v)
        elif a == 'align': p.alignment = v
        else: setattr(r.font, a, v)
    return p


# ---------------------------------------------------------------- 01 phông chữ
def f01():
    d = base(Document())
    d.add_heading('MẪU 01 – PHÔNG CHỮ, CỠ CHỮ, ĐỊNH DẠNG KÝ TỰ, GIÃN DÒNG', 1)
    d.add_heading('1. Bảng phông chữ thường gặp (cỡ 9 – 20)', 2)
    for f in FONTS:
        for sz in (9, 11, 13, 16, 20):
            p = para(d, f'{f} {sz}pt – {PANGRAM}', font=f, size=sz)
        para(d, f'{f} 13pt căn đều: {LOREM} {LOREM}', font=f, size=13)
    d.add_heading('2. Định dạng ký tự', 2)
    p = d.add_paragraph()
    for t, k in [('Đậm ', dict(bold=True)), ('Nghiêng ', dict(italic=True)), ('Gạch chân ', dict(underline=True)), ('Gạch đôi ', dict(underline=UL.DOUBLE)),
                 ('Gạch chấm ', dict(underline=UL.DOTTED)), ('Gạch ngang ', dict(strike=True)), ('Gạch ngang đôi ', dict(double_strike=True)),
                 ('Chỉ số trên', dict(superscript=True)), (' bình thường ', {}), ('chỉ số dưới', dict(subscript=True)), (' CHỮ HOA NHỎ ', dict(small_caps=True)),
                 ('chữ hoa toàn bộ ', dict(all_caps=True)), ('Đổ bóng ', dict(shadow=True)), ('Viền chữ ', dict(outline=True)), ('Chữ ẩn ', dict(hidden=True))]:
        r = p.add_run(t)
        for a, v in k.items(): setattr(r.font, a, v)
    p = d.add_paragraph()
    for col, name in [(RGBColor(0xC0, 0, 0), 'Đỏ '), (RGBColor(0, 0x70, 0xC0), 'Xanh dương '), (RGBColor(0, 0x80, 0), 'Xanh lá '), (RGBColor(0x70, 0x30, 0xA0), 'Tím ')]:
        r = p.add_run(name); r.font.color.rgb = col
    for hl, name in [(HL.YELLOW, 'Tô vàng '), (HL.BRIGHT_GREEN, 'Tô xanh '), (HL.TURQUOISE, 'Tô lam '), (HL.GRAY_25, 'Tô xám ')]:
        r = p.add_run(name); r.font.highlight_color = hl
    p = d.add_paragraph('Giãn ký tự: ')
    for sp in (-1, 0, 1, 3):
        r = p.add_run(f'giãn {sp}pt  '); rp = r._r.get_or_add_rPr(); s = etree.SubElement(rp, qn('w:spacing')); s.set(qn('w:val'), str(sp * 20))
    p = d.add_paragraph('Tỉ lệ chữ: ')
    for sc in (66, 100, 150):
        r = p.add_run(f'tỉ lệ {sc}%  '); rp = r._r.get_or_add_rPr(); s = etree.SubElement(rp, qn('w:w')); s.set(qn('w:val'), str(sc))
    p = d.add_paragraph('Nâng/hạ chữ: a'); r = p.add_run('nâng 3pt'); s = etree.SubElement(r._r.get_or_add_rPr(), qn('w:position')); s.set(qn('w:val'), '6')
    p.add_run(' b'); r = p.add_run('hạ 3pt'); s = etree.SubElement(r._r.get_or_add_rPr(), qn('w:position')); s.set(qn('w:val'), '-6')
    p = d.add_paragraph('Nhiều phông trên một dòng: ')
    for f in FONTS:
        r = p.add_run(f + ' '); r.font.name = f; r.font.size = Pt(12)
    d.add_heading('3. Ký tự đặc biệt, phông ký hiệu', 2)
    p = d.add_paragraph('Symbol: ')
    for ch in 'abgdpSWÆ®':
        r = p.add_run(ch); r.font.name = 'Symbol'
    p.add_run('   Wingdings: ')
    for ch in 'JKLü¨þ':
        r = p.add_run(ch); r.font.name = 'Wingdings'
    p = d.add_paragraph('Ký tự dài không dấu cách: ' + 'ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789' * 4)
    d.add_paragraph('Đường dẫn dài: https://dichvucong.gov.vn/p/home/dvc-tthc-thu-tuc-hanh-chinh-chi-tiet.html?ma_thu_tuc=1.009999&tab=bieu-mau-va-ho-so')
    d.add_paragraph('Dấu câu kiểu Việt: “ngoặc kép cong”, ‘nháy đơn’, … ba chấm; – gạch ngang ngắn; — gạch ngang dài; dấu cách không ngắt:' + '\u00a0' * 3 + 'hết.')
    d.add_heading('4. Giãn dòng và khoảng cách đoạn', 2)
    for name, setf in [('Đơn', lambda pf: setattr(pf, 'line_spacing', 1.0)), ('1,15', lambda pf: setattr(pf, 'line_spacing', 1.15)), ('1,5 dòng', lambda pf: setattr(pf, 'line_spacing', 1.5)),
                       ('Đôi', lambda pf: setattr(pf, 'line_spacing', 2.0)), ('Chính xác 18pt', lambda pf: (setattr(pf, 'line_spacing', Pt(18)), setattr(pf, 'line_spacing_rule', LS.EXACTLY))),
                       ('Ít nhất 20pt', lambda pf: (setattr(pf, 'line_spacing', Pt(20)), setattr(pf, 'line_spacing_rule', LS.AT_LEAST)))]:
        p = d.add_paragraph(f'Giãn dòng {name}: {LOREM}'); setf(p.paragraph_format)
    for b, a in ((0, 0), (6, 6), (12, 0), (0, 18)):
        p = d.add_paragraph(f'Đoạn trước {b}pt – sau {a}pt. {LOREM}'); p.paragraph_format.space_before = Pt(b); p.paragraph_format.space_after = Pt(a)
    d.add_heading('5. Căn lề đoạn', 2)
    for al, n in ((AL.LEFT, 'trái'), (AL.CENTER, 'giữa'), (AL.RIGHT, 'phải'), (AL.JUSTIFY, 'đều hai bên'), (AL.DISTRIBUTE, 'phân bố')):
        d.add_paragraph(f'Căn {n}: {LOREM}').alignment = al
    footer_page(d)
    d.save(os.path.join(OUT, '01-phong-chu.docx'))


# ---------------------------------------------------------------- 02 bảng dài
def f02():
    d = base(Document())
    d.add_heading('MẪU 02 – BẢNG DÀI QUA NHIỀU TRANG, NHIỀU CHỮ, NHIỀU PHÔNG', 1)
    d.add_heading('1. Bảng 120 hàng, lặp hàng tiêu đề, mỗi cột một phông', 2)
    cols = ['STT', 'Hạng mục (Times New Roman)', 'Mô tả (Arial)', 'Đơn vị (Calibri)', 'Số lượng (Tahoma)', 'Thành tiền (Courier New)']
    fonts = ['Times New Roman', 'Times New Roman', 'Arial', 'Calibri', 'Tahoma', 'Courier New']
    t = d.add_table(rows=1, cols=6); t.style = 'Table Grid'; t.alignment = TAL.CENTER
    for i, c in enumerate(cols):
        cell = t.rows[0].cells[i]; cell.text = ''; r = cell.paragraphs[0].add_run(c); r.bold = True; r.font.size = Pt(11); shade(cell, 'D9E2F3')
        cell.paragraphs[0].alignment = AL.CENTER
    repeat_header(t.rows[0])
    for n in range(1, 121):
        row = t.add_row()
        vals = [str(n), f'Hạng mục số {n} ' + ('thiết bị mạng' if n % 3 else 'phần mềm nền tảng dùng chung có tên rất dài cần xuống dòng'),
                ('Mô tả kỹ thuật chi tiết, ' * (1 + n % 5)).strip(', '), 'Bộ' if n % 2 else 'Gói', str(n * 3), f'{n * 1234567:,}'.replace(',', '.')]
        for i, v in enumerate(vals):
            cell = row.cells[i]; cell.text = ''; r = cell.paragraphs[0].add_run(v); r.font.name = fonts[i]; r.font.size = Pt(10 if i else 11)
            cell.paragraphs[0].alignment = AL.RIGHT if i >= 4 else (AL.CENTER if i in (0, 3) else AL.LEFT)
            cell.paragraphs[0].paragraph_format.space_before = cell.paragraphs[0].paragraph_format.space_after = Pt(0)
        if n % 10 == 0:
            for c in row.cells: shade(c, 'F2F2F2')
    widths = [1.2, 4.2, 5.2, 1.8, 1.8, 2.8]
    for row in t.rows:
        for i, w in enumerate(widths): row.cells[i].width = Cm(w)
    d.add_heading('2. Hàng rất cao ngắt qua trang (ô nhiều đoạn)', 2)
    t = d.add_table(rows=2, cols=3); t.style = 'Table Grid'
    for i, c in enumerate(['Mục', 'Nội dung giải trình', 'Ghi chú']): t.cell(0, i).text = c
    repeat_header(t.rows[0])
    t.cell(1, 0).text = '1'; t.cell(1, 0).vertical_alignment = VA.CENTER
    c = t.cell(1, 1); c.text = LOREM
    for k in range(45): c.add_paragraph(f'Đoạn {k + 2}: {LOREM[:150]}')
    t.cell(1, 2).text = 'Căn giữa dọc'; t.cell(1, 2).vertical_alignment = VA.CENTER
    d.add_heading('3. Hàng không cho ngắt, ô gộp ngang/dọc, bảng lồng, tô bóng', 2)
    t = d.add_table(rows=8, cols=5); t.style = 'Table Grid'
    a = t.cell(0, 0).merge(t.cell(0, 4)); a.text = 'Ô gộp ngang 5 cột – tiêu đề nhóm'; a.paragraphs[0].alignment = AL.CENTER; shade(a, 'FFE699')
    b = t.cell(1, 0).merge(t.cell(4, 0)); b.text = 'Ô gộp dọc 4 hàng'; b.vertical_alignment = VA.CENTER
    for r in range(1, 8):
        for cc in range(1, 5):
            if not t.cell(r, cc).text: t.cell(r, cc).text = f'R{r}C{cc} ' + ('nội dung dài ' * (r % 3))
    for r in range(5, 8): cant_split(t.rows[r])
    inner = t.cell(6, 2).add_table(rows=2, cols=2); inner.style = 'Table Grid'
    for i in range(2):
        for j in range(2): inner.cell(i, j).text = f'lồng {i}{j}'
    cell = t.cell(7, 4); cell.text = ''
    for k in range(3):
        p = cell.add_paragraph(f'Gạch đầu dòng trong ô {k + 1}', style='List Bullet')
    d.add_heading('4. Bảng căn giữa rộng hơn lề (thò đều hai bên)', 2)
    t = d.add_table(rows=4, cols=8); t.style = 'Table Grid'; t.alignment = TAL.CENTER; t.autofit = False
    for row in t.rows:
        for i, c in enumerate(row.cells): c.width = Cm(2.4); c.text = f'Cột {i + 1}'
    sec = d.add_section(WD_SECTION.NEW_PAGE); sec.orientation = WD_ORIENT.LANDSCAPE; sec.page_width, sec.page_height = Cm(29.7), Cm(21)
    d.add_heading('5. Trang ngang: bảng 14 cột chữ nhỏ', 2)
    t = d.add_table(rows=40, cols=14); t.style = 'Table Grid'
    for i in range(14): t.cell(0, i).text = f'Cột {i + 1}'
    repeat_header(t.rows[0])
    for r in range(1, 40):
        for i in range(14):
            c = t.cell(r, i); c.text = ''; run = c.paragraphs[0].add_run(f'{r}.{i} ' + ('dữ liệu' if i % 2 else '1.234.567')); run.font.size = Pt(9); run.font.name = FONTS[i % len(FONTS)]
    sec = d.add_section(WD_SECTION.NEW_PAGE); sec.orientation = WD_ORIENT.PORTRAIT; sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    d.add_paragraph('Trở lại trang dọc sau bảng ngang. ' + LOREM)
    footer_page(d)
    d.save(os.path.join(OUT, '02-bang-dai.docx'))


# ---------------------------------------------------------------- 03 hình vẽ
def f03():
    d = base(Document())
    d.add_heading('MẪU 03 – ẢNH, HÌNH VẼ, HỘP VĂN BẢN', 1)
    d.add_heading('1. Ảnh nội dòng các cỡ', 2)
    p = d.add_paragraph('Ảnh nhỏ trong dòng chữ ')
    p.add_run().add_picture(png(120, 80, (180, 220, 250), 'A'), width=Cm(1.5)); p.add_run(' tiếp theo chữ sau ảnh. ' + LOREM)
    p = d.add_paragraph(); p.alignment = AL.CENTER; p.add_run().add_picture(png(800, 450, (230, 240, 200), 'Hinh 1'), width=Cm(14))
    c = d.add_paragraph('Hình 1. Ảnh căn giữa rộng 14 cm'); c.alignment = AL.CENTER; c.runs[0].italic = True
    d.add_heading('2. Ảnh nổi: các kiểu bao quanh chữ', 2)
    for wrap, name in (('square', 'Hình vuông'), ('tight', 'Khít'), ('topbottom', 'Trên và dưới')):
        p = d.add_paragraph()
        float_picture(d, p, png(300, 200, (250, 210, 180), wrap), 4, 2.7, wrap, h=posH('column', align='right'), v=posV('paragraph', 0))
        p.add_run(f'Bao quanh kiểu {name}: ' + LOREM + ' ' + LOREM)
    p = d.add_paragraph()
    float_picture(d, p, png(300, 200, (210, 250, 210), 'behind'), 6, 3, behind=1, h=posH('column', 2 * EMU_CM), v=posV('paragraph', 0))
    p.add_run('Ảnh nằm SAU chữ: ' + LOREM + ' ' + LOREM)
    d.add_heading('3. Hình vẽ (Chèn › Hình dạng)', 2)
    p = d.add_paragraph('Các hình neo vào đoạn này: chữ nhật, elip, mũi tên, đường thẳng, hộp văn bản.')
    shape(p, 'rect', 3, 1.5, text='Chữ nhật', h=posH('column', 0), v=posV('paragraph', int(0.8 * EMU_CM)))
    shape(p, 'ellipse', 3, 1.5, fill='A9D18E', text='Elip', h=posH('column', int(3.5 * EMU_CM)), v=posV('paragraph', int(0.8 * EMU_CM)))
    shape(p, 'rightArrow', 3, 1.5, fill='F4B183', h=posH('column', int(7 * EMU_CM)), v=posV('paragraph', int(0.8 * EMU_CM)))
    shape(p, 'line', 4, 0.01, fill=None, h=posH('column', int(11 * EMU_CM)), v=posV('paragraph', int(1.5 * EMU_CM)), tail=True)
    for _ in range(4): d.add_paragraph('')
    p = d.add_paragraph('Hộp văn bản bao chữ hình vuông bên phải: ' + LOREM + ' ' + LOREM)
    shape(p, 'rect', 5, 3, fill='FFF2CC', text='HỘP VĂN BẢN\nnhiều dòng chữ\ncăn giữa', wrap='square', h=posH('column', align='right'), v=posV('paragraph', 0))
    d.add_heading('4. Ảnh trong bảng', 2)
    t = d.add_table(rows=2, cols=3); t.style = 'Table Grid'
    for i in range(3):
        t.cell(0, i).paragraphs[0].add_run().add_picture(png(300, 200, (200 + i * 20, 200, 240 - i * 30), f'o{i}'), width=Cm(4))
        t.cell(1, i).text = f'Chú thích ảnh {i + 1}'
    d.add_heading('5. Ảnh lớn gần cuối trang (phải sang trang sau)', 2)
    for k in range(12): d.add_paragraph(LOREM)
    p = d.add_paragraph(); p.add_run().add_picture(png(600, 600, (240, 220, 240), 'lon'), width=Cm(12))
    d.add_paragraph('Đoạn sau ảnh lớn.')
    footer_page(d)
    d.save(os.path.join(OUT, '03-hinh-ve.docx'))


# ---------------------------------------------------------------- 04 cấu trúc
def f04():
    d = base(Document())
    sec0 = d.sections[0]; sec0.different_first_page_header_footer = True
    sec0.first_page_header.paragraphs[0].text = 'ĐẦU TRANG TRANG ĐẦU (khác)'
    sec0.header.paragraphs[0].text = 'Đầu trang các trang sau – MẪU 04'; sec0.header.paragraphs[0].alignment = AL.RIGHT
    t = para(d, 'MẪU 04 – ĐỀ MỤC, MỤC LỤC, DANH SÁCH, THỤT LỀ, TAB, SECTION', bold=True, size=15, align=AL.CENTER)
    d.add_paragraph('MỤC LỤC').alignment = AL.CENTER
    p = d.add_paragraph(); add_field(p, 'TOC \\o "1-3" \\h \\z \\u', 'Nhấn Cập nhật mục lục (F9) để dựng mục lục')
    d.add_page_break()
    heads = [(1, 'Chương I. Tổng quan'), (2, 'Căn cứ pháp lý'), (3, 'Văn bản luật'), (3, 'Văn bản dưới luật'), (2, 'Mục tiêu'), (1, 'Chương II. Danh sách và thụt lề'),
             (2, 'Gạch đầu dòng nhiều cấp'), (2, 'Đánh số nhiều kiểu'), (2, 'Thụt lề và tab'), (1, 'Chương III. Section và cột'), (2, 'Hai cột'), (2, 'Trang ngang'), (4, 'Đề mục cấp 4 không vào mục lục')]
    body = {
        'Gạch đầu dòng nhiều cấp': lambda: [d.add_paragraph(f'Mục cấp {lv} – {LOREM[:90]}', style=('List Bullet' if lv == 1 else f'List Bullet {lv}')) for lv in (1, 2, 3, 2, 1, 1)],
        'Đánh số nhiều kiểu': lambda: [d.add_paragraph(f'Bước {k} – {LOREM[:80]}', style=('List Number' if lv == 1 else f'List Number {lv}')) for k, lv in enumerate((1, 1, 2, 2, 3, 1), 1)],
    }
    for lv, h in heads:
        d.add_heading(h, lv)
        if h in body:
            body[h]()
        elif h == 'Thụt lề và tab':
            p = d.add_paragraph('Thụt dòng đầu 1,27 cm: ' + LOREM); p.paragraph_format.first_line_indent = Cm(1.27)
            p = d.add_paragraph('Thụt treo 1 cm: ' + LOREM); p.paragraph_format.left_indent = Cm(1); p.paragraph_format.first_line_indent = Cm(-1)
            p = d.add_paragraph('Thụt trái 2 cm phải 2 cm: ' + LOREM); p.paragraph_format.left_indent = Cm(2); p.paragraph_format.right_indent = Cm(2)
            p = d.add_paragraph('Thụt âm (ra lề) 0,5 cm: ' + LOREM); p.paragraph_format.left_indent = Cm(-0.5)
            for name, val in (('Chương I', '1'), ('Phụ lục số liệu kèm theo', '15'), ('Tổng hợp kinh phí', '128')):
                p = d.add_paragraph(f'{name}\t{val}'); p.paragraph_format.tab_stops.add_tab_stop(Cm(16), TA.RIGHT, TL.DOTS)
            p = d.add_paragraph('Tab trái 3 cm\tgiữa 8 cm\tphải 15 cm'); ts = p.paragraph_format.tab_stops
            ts.add_tab_stop(Cm(3)); ts.add_tab_stop(Cm(8), TA.CENTER); ts.add_tab_stop(Cm(15), TA.RIGHT)
            p = d.add_paragraph('Tab thập phân\t1.234,56'); p.paragraph_format.tab_stops.add_tab_stop(Cm(10), TA.DECIMAL)
            p = d.add_paragraph('\tTab mặc định đầu dòng\tvà giữa dòng')
            p = d.add_paragraph('Đoạn có viền và tô nền: ' + LOREM)
            ppr_xml(p, '<w:pBdr><w:top w:val="single" w:sz="8" w:space="4" w:color="1F3864"/><w:left w:val="single" w:sz="8" w:space="4" w:color="1F3864"/><w:bottom w:val="single" w:sz="8" w:space="4" w:color="1F3864"/><w:right w:val="single" w:sz="8" w:space="4" w:color="1F3864"/></w:pBdr>')
            ppr_xml(p, '<w:shd w:val="clear" w:color="auto" w:fill="DEEAF6"/>')
            p = d.add_paragraph('Giữ với đoạn sau + giữ các dòng: đoạn tiêu đề phụ'); p.paragraph_format.keep_with_next = True
            for _ in range(3): d.add_paragraph(LOREM)
        elif h == 'Hai cột':
            s = d.add_section(WD_SECTION.CONTINUOUS); set_cols(s, 2, 1, sep=True)
            for _ in range(6): d.add_paragraph(LOREM)
            s = d.add_section(WD_SECTION.CONTINUOUS); set_cols(s, 1)
        elif h == 'Trang ngang':
            s = d.add_section(WD_SECTION.NEW_PAGE); s.orientation = WD_ORIENT.LANDSCAPE; s.page_width, s.page_height = Cm(29.7), Cm(21)
            for _ in range(5): d.add_paragraph('Nội dung trên trang ngang. ' + LOREM)
            s = d.add_section(WD_SECTION.NEW_PAGE); s.orientation = WD_ORIENT.PORTRAIT; s.page_width, s.page_height = Cm(21), Cm(29.7)
        else:
            for _ in range(3): d.add_paragraph(LOREM + ' ' + LOREM[:120])
    footer_page(d)
    d.save(os.path.join(OUT, '04-cau-truc.docx'))


# ---------------------------------------------------------------- 05 tổng hợp dài (hồ sơ thật)
def f05():
    d = base(Document())
    para(d, 'BÁO CÁO NGHIÊN CỨU KHẢ THI (MẪU TỔNG HỢP)', bold=True, size=16, align=AL.CENTER)
    p = d.add_paragraph(); add_field(p, 'TOC \\o "1-3" \\h \\z \\u', 'Mục lục')
    d.add_page_break()
    n = 0
    for ch in range(1, 7):
        d.add_heading(f'Chương {ch}. Nội dung chương {ch}', 1)
        for s in range(1, 4):
            d.add_heading(f'{ch}.{s}. Mục {s} của chương {ch}', 2)
            for k in range(3):
                d.add_paragraph(LOREM + ' ' + LOREM[: 60 + k * 30]).paragraph_format.first_line_indent = Cm(1)
            for k in range(3): d.add_paragraph(f'Ý {k + 1}: {LOREM[:110]}', style='List Bullet')
            if s == 2:
                n += 1
                t = d.add_table(rows=1, cols=4); t.style = 'Table Grid'
                for i, c in enumerate(['TT', 'Nội dung', 'Phông', 'Giá trị']): t.cell(0, i).text = c
                repeat_header(t.rows[0])
                for r in range(1, 12 + ch * 4):
                    row = t.add_row().cells
                    row[0].text = str(r); row[1].text = LOREM[: 40 + (r * 13) % 120]; row[2].text = FONTS[r % len(FONTS)]
                    for run in row[1].paragraphs[0].runs: run.font.name = FONTS[r % len(FONTS)]; run.font.size = Pt(11)
                    row[3].text = f'{r * 98765:,}'.replace(',', '.'); row[3].paragraphs[0].alignment = AL.RIGHT
                c = d.add_paragraph(f'Bảng {n}. Bảng số liệu chương {ch}'); c.alignment = AL.CENTER
            if s == 3:
                p = d.add_paragraph(); p.alignment = AL.CENTER
                p.add_run().add_picture(png(640, 300, (210, 225, 245), f'So do {ch}'), width=Cm(13))
                d.add_paragraph(f'Hình {ch}. Sơ đồ chương {ch}').alignment = AL.CENTER
    footer_page(d)
    d.save(os.path.join(OUT, '05-tong-hop.docx'))


for f in (f01, f02, f03, f04, f05):
    f()
print('ok')
