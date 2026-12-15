# -*- coding: utf-8 -*-
"""Sinh bộ tệp tương thích cho Đợt 5 (30+ tệp): openpyxl / python-docx / python-pptx, rồi một phần
được LibreOffice lưu lại (hương vị LibreOffice). Chạy: python3 -I make_compat.py [thư-mục-ra]
Mỗi tệp nhắm một nhóm tính năng; bộ kiểm thử compat-suite.test.ts mở – lưu – mở lại từng tệp."""
import os, sys, random, datetime, subprocess, shutil
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment, NamedStyle
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule, DataBarRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.drawing.image import Image as XLImage
from openpyxl.comments import Comment
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.pagebreak import Break
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont

from docx import Document
from docx.shared import Pt, Cm, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

from pptx import Presentation
from pptx.util import Inches as PInches, Pt as PPt, Emu
from pptx.dml.color import RGBColor as PRGB
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION

ARGS = [a for a in sys.argv[1:] if not a.startswith('--')]
OUT = ARGS[0] if ARGS else os.path.dirname(os.path.abspath(__file__))
DOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'dot.png')
random.seed(5)
VI = ['Hà Nội', 'Hải Phòng', 'Đà Nẵng', 'Thành phố Hồ Chí Minh', 'Cần Thơ', 'Huế', 'Quảng Ninh', 'Nghệ An', 'Lâm Đồng', 'Đắk Lắk']
LOREM = ('Phần mềm văn phòng P.Office gồm ba ứng dụng Writer, Sheet và Slide, dùng chung một nền đọc ghi OOXML. '
         'Mục tiêu của bộ kiểm thử tương thích là mở được mọi tệp thông dụng mà không báo lỗi, giữ nguyên phần chưa hỗ trợ khi lưu lại. ')

def p(name): return os.path.join(OUT, name)
thin = Side(style='thin', color='999999')

# ============================ XLSX ============================
def x01_basic_types():
    wb = Workbook(); ws = wb.active; ws.title = 'Kiểu dữ liệu'
    ws.append(['Chuỗi', 'Số nguyên', 'Số thực', 'Ngày', 'Giờ', 'Logic', 'Phần trăm', 'Tiền', 'Công thức'])
    for i in range(1, 21):
        ws.append([f'Dòng {i}', i * 7, i / 3, datetime.date(2026, 1, i), datetime.time(8 + i % 10, i, 0), i % 2 == 0, i / 20, i * 1250000, f'=B{i+1}*C{i+1}'])
    for r in range(2, 22):
        ws.cell(r, 4).number_format = 'dd/mm/yyyy'; ws.cell(r, 5).number_format = 'hh:mm'; ws.cell(r, 7).number_format = '0.0%'
        ws.cell(r, 8).number_format = '#,##0 "₫"'; ws.cell(r, 3).number_format = '0.000'
    ws['K1'] = 'Tổng'; ws['K2'] = '=SUM(B2:B21)'; ws['K3'] = '=AVERAGE(C2:C21)'; ws['K4'] = '=COUNTIF(F2:F21,TRUE)'; ws['K5'] = '=IF(K2>100,"Lớn","Nhỏ")'
    ws['K6'] = '=TEXT(D2,"dd/mm/yyyy")'; ws['K7'] = '=ROUND(C5,1)&" đơn vị"'; ws['K8'] = '=MAX(H2:H21)-MIN(H2:H21)'
    wb.save(p('x01_kieu_du_lieu.xlsx'))

def x02_styles():
    wb = Workbook(); ws = wb.active; ws.title = 'Định dạng'
    ws.merge_cells('A1:F1'); ws['A1'] = 'BẢNG TỔNG HỢP CÓ ĐỊNH DẠNG'; ws['A1'].font = Font(name='Times New Roman', size=16, bold=True, color='FFFFFF')
    ws['A1'].fill = PatternFill('solid', fgColor='1F4E79'); ws['A1'].alignment = Alignment(horizontal='center', vertical='center'); ws.row_dimensions[1].height = 32
    heads = ['Tên', 'Đơn vị', 'Số lượng', 'Đơn giá', 'Thành tiền', 'Ghi chú']
    for c, h in enumerate(heads, 1):
        cell = ws.cell(2, c, h); cell.font = Font(bold=True, italic=(c == 6)); cell.fill = PatternFill('solid', fgColor='D9E1F2'); cell.border = Border(top=thin, bottom=thin, left=thin, right=thin)
        cell.alignment = Alignment(horizontal='center', wrap_text=True)
    for i in range(3, 15):
        ws.cell(i, 1, VI[i % len(VI)]); ws.cell(i, 2, 'bộ'); ws.cell(i, 3, i); ws.cell(i, 4, 100000 + i * 1000); ws.cell(i, 5, f'=C{i}*D{i}')
        ws.cell(i, 6, 'Ghi chú dài để kiểm tra xuống dòng tự động trong ô có wrap text' if i % 3 == 0 else '')
        for c in range(1, 7):
            ws.cell(i, c).border = Border(top=thin, bottom=thin, left=thin, right=thin)
        ws.cell(i, 6).alignment = Alignment(wrap_text=True, vertical='top'); ws.cell(i, 4).number_format = '#,##0'; ws.cell(i, 5).number_format = '#,##0'
        ws.cell(i, 1).font = Font(color='C00000' if i % 2 else '000000', underline='single' if i % 4 == 0 else None, strike=(i == 7))
    ws.merge_cells('A15:D15'); ws['A15'] = 'Cộng'; ws['A15'].alignment = Alignment(horizontal='right'); ws['E15'] = '=SUM(E3:E14)'; ws['E15'].font = Font(bold=True)
    for c, w in zip('ABCDEF', [22, 8, 10, 14, 16, 40]): ws.column_dimensions[c].width = w
    ws.row_dimensions[9].hidden = True; ws.column_dimensions['G'].hidden = True; ws['G3'] = 'ẩn'
    ws['H3'] = 'Chữ xoay'; ws['H3'].alignment = Alignment(text_rotation=45); ws['H4'] = 'Chữ dọc'; ws['H4'].alignment = Alignment(text_rotation=255); ws['H5'] = 'Thụt lề'; ws['H5'].alignment = Alignment(indent=2)
    ws['H6'] = CellRichText(TextBlock(InlineFont(b=True, color='C00000'), 'Đậm đỏ '), 'thường ', TextBlock(InlineFont(i=True, sz=14), 'nghiêng to'))
    ws.sheet_properties.tabColor = 'FF8800'; ws.freeze_panes = 'B3'
    wb.save(p('x02_dinh_dang.xlsx'))

def x03_multi_sheets():
    wb = Workbook(); ws = wb.active; ws.title = 'Tổng hợp'
    for k in range(1, 5):
        s = wb.create_sheet(f'Quý {k}'); s.append(['Tháng', 'Doanh thu', 'Chi phí', 'Lợi nhuận'])
        for m in range(3): s.append([f'Tháng {k*3-2+m}', random.randint(100, 900) * 1000, random.randint(50, 400) * 1000, f'=B{m+2}-C{m+2}'])
        s['F1'] = 'Tổng'; s['F2'] = '=SUM(D2:D4)'; s.sheet_properties.tabColor = ['FF0000', '00AA00', '0000FF', 'AA00AA'][k - 1]
    ws.append(['Quý', 'Lợi nhuận'])
    for k in range(1, 5): ws.append([f'Quý {k}', f"='Quý {k}'!F2"])
    ws['A7'] = 'Cả năm'; ws['B7'] = '=SUM(B2:B5)'; ws['A9'] = 'Tên vùng'; ws['B9'] = '=SUM(DoanhThuQ1)'
    wb.defined_names['DoanhThuQ1'] = DefinedName('DoanhThuQ1', attr_text="'Quý 1'!$B$2:$B$4")
    hid = wb.create_sheet('Tham số'); hid['A1'] = 'Hệ số'; hid['B1'] = 1.1; hid.sheet_state = 'hidden'
    vh = wb.create_sheet('Rất ẩn'); vh['A1'] = 'veryHidden'; vh.sheet_state = 'veryHidden'
    wb.active = 1
    wb.save(p('x03_nhieu_trang_tinh.xlsx'))

def x04_tables_filters():
    wb = Workbook(); ws = wb.active; ws.title = 'Danh sách'
    ws.append(['Mã', 'Họ tên', 'Phòng', 'Lương', 'Ngày vào'])
    for i in range(1, 41): ws.append([f'NV{i:03d}', f'Nguyễn Văn {chr(64 + i % 26 + 1)}', ['Kế toán', 'Kỹ thuật', 'Hành chính'][i % 3], 8000000 + i * 150000, datetime.date(2020 + i % 6, 1 + i % 12, 1 + i % 28)])
    t = Table(displayName='BangNhanSu', ref='A1:E41'); t.tableStyleInfo = TableStyleInfo(name='TableStyleMedium9', showRowStripes=True); ws.add_table(t)
    ws.freeze_panes = 'A2'; ws.column_dimensions['B'].width = 22; ws.column_dimensions['E'].width = 12
    for r in range(2, 42): ws.cell(r, 5).number_format = 'dd/mm/yyyy'; ws.cell(r, 4).number_format = '#,##0'
    ws['G1'] = 'Tổng lương'; ws['G2'] = '=SUBTOTAL(109,BangNhanSu[Lương])'
    s2 = wb.create_sheet('Lọc'); s2.append(['Tỉnh', 'Dân số']);
    for i, v in enumerate(VI): s2.append([v, (i + 1) * 123456])
    s2.auto_filter.ref = 'A1:B11'; s2.auto_filter.add_filter_column(0, ['Hà Nội', 'Huế']); s2.auto_filter.add_sort_condition('B2:B11', descending=True)
    wb.save(p('x04_bang_va_loc.xlsx'))

def x05_cond_format_validation():
    wb = Workbook(); ws = wb.active; ws.title = 'Điều kiện'
    ws.append(['Chỉ tiêu', 'Kế hoạch', 'Thực hiện', 'Tỷ lệ'])
    for i in range(1, 16): ws.append([f'Chỉ tiêu {i}', 100, random.randint(40, 160), f'=C{i+1}/B{i+1}'])
    ws.conditional_formatting.add('C2:C16', CellIsRule(operator='greaterThan', formula=['100'], fill=PatternFill('solid', fgColor='C6EFCE'), font=Font(color='006100')))
    ws.conditional_formatting.add('C2:C16', CellIsRule(operator='lessThan', formula=['60'], fill=PatternFill('solid', fgColor='FFC7CE')))
    ws.conditional_formatting.add('D2:D16', ColorScaleRule(start_type='min', start_color='F8696B', end_type='max', end_color='63BE7B'))
    ws.conditional_formatting.add('B2:B16', DataBarRule(start_type='min', end_type='max', color='638EC6'))
    for r in range(2, 17): ws.cell(r, 4).number_format = '0%'
    dv = DataValidation(type='list', formula1='"Đạt,Không đạt,Chờ"', allow_blank=True); dv.add('E2:E16'); ws.add_data_validation(dv); ws['E1'] = 'Đánh giá'; ws['E2'] = 'Đạt'
    dv2 = DataValidation(type='whole', operator='between', formula1='0', formula2='200', error='Nhập 0–200', errorTitle='Sai', prompt='Số nguyên 0–200'); dv2.add('C2:C16'); ws.add_data_validation(dv2)
    wb.save(p('x05_dieu_kien_kiem_tra.xlsx'))

def x06_charts():
    wb = Workbook(); ws = wb.active; ws.title = 'Biểu đồ'
    ws.append(['Tháng', 'Miền Bắc', 'Miền Trung', 'Miền Nam'])
    for m in range(1, 13): ws.append([f'T{m}', random.randint(50, 150), random.randint(30, 90), random.randint(80, 200)])
    data = Reference(ws, min_col=2, min_row=1, max_col=4, max_row=13); cats = Reference(ws, min_col=1, min_row=2, max_row=13)
    b = BarChart(); b.title = 'Doanh thu theo miền'; b.add_data(data, titles_from_data=True); b.set_categories(cats); b.y_axis.title = 'Tỷ đồng'; ws.add_chart(b, 'F2')
    l = LineChart(); l.title = 'Xu hướng'; l.add_data(data, titles_from_data=True); l.set_categories(cats); ws.add_chart(l, 'F20')
    pc = PieChart(); pc.title = 'Cơ cấu T1'; pc.add_data(Reference(ws, min_col=2, min_row=2, max_col=4, max_row=2), titles_from_data=False); pc.set_categories(Reference(ws, min_col=2, min_row=1, max_col=4, max_row=1)); ws.add_chart(pc, 'O2')
    s2 = wb.create_sheet('Cột chồng'); s2.append(['Năm', 'A', 'B']); [s2.append([2020 + i, i * 10 + 5, 30 - i * 3]) for i in range(6)]
    b2 = BarChart(); b2.type = 'col'; b2.grouping = 'stacked'; b2.overlap = 100; b2.add_data(Reference(s2, min_col=2, min_row=1, max_col=3, max_row=7), titles_from_data=True); b2.set_categories(Reference(s2, min_col=1, min_row=2, max_row=7)); s2.add_chart(b2, 'E2')
    wb.save(p('x06_bieu_do.xlsx'))

def x07_images_comments():
    wb = Workbook(); ws = wb.active; ws.title = 'Ảnh và ghi chú'
    ws['A1'] = 'Ô có ghi chú'; ws['A1'].comment = Comment('Ghi chú của người duyệt: cần kiểm tra lại số liệu.', 'Lê Chi')
    ws['A2'] = 'Liên kết'; ws['A2'].hyperlink = 'https://example.com/poffice'; ws['A2'].style = 'Hyperlink'
    ws['A3'] = 'Liên kết nội bộ'; ws['A3'].hyperlink = "#'Ảnh và ghi chú'!A1"
    img = XLImage(DOT); img.width = 120; img.height = 90; ws.add_image(img, 'C2')
    img2 = XLImage(DOT); img2.width = 60; img2.height = 60; ws.add_image(img2, 'C10')
    for i in range(5, 12): ws.cell(i, 1, f'Dữ liệu {i}'); ws.cell(i, 2, i * 2.5)
    ws['B5'].comment = Comment('Số liệu tạm tính', 'Dũng')
    wb.save(p('x07_anh_ghi_chu_lien_ket.xlsx'))

def x08_large_formulas():
    wb = Workbook(); ws = wb.active; ws.title = 'Dữ liệu'
    ws.append(['STT', 'Mã', 'Nhóm', 'Giá trị', 'Hệ số', 'Thành tiền', 'Xếp loại', 'Tra cứu'])
    for i in range(1, 2001):
        r = i + 1
        ws.append([i, f'M{i%97:03d}', chr(65 + i % 5), i * 1.5, 1 + (i % 4) / 10, f'=D{r}*E{r}', f'=IF(F{r}>2000,"Cao",IF(F{r}>800,"Vừa","Thấp"))', f'=VLOOKUP(C{r},$K$2:$L$6,2,FALSE)'])
    for i, (k, v) in enumerate(zip('ABCDE', ['Nhóm A', 'Nhóm B', 'Nhóm C', 'Nhóm D', 'Nhóm E'])): ws.cell(i + 2, 11, k); ws.cell(i + 2, 12, v)
    ws['K1'] = 'Khóa'; ws['L1'] = 'Tên'; ws['N1'] = 'Tổng'; ws['N2'] = '=SUM(F2:F2001)'; ws['N3'] = '=SUMIF(C2:C2001,"A",F2:F2001)'; ws['N4'] = '=COUNTIFS(G2:G2001,"Cao",C2:C2001,"B")'
    ws['N5'] = '=INDEX(D2:D2001,MATCH(MAX(F2:F2001),F2:F2001,0))'; ws['N6'] = '=CONCATENATE("Số dòng: ",COUNTA(A2:A2001))'
    wb.save(p('x08_nhieu_cong_thuc.xlsx'))

def x09_print_setup():
    wb = Workbook(); ws = wb.active; ws.title = 'In ấn'
    ws.append(['Tiêu đề lặp 1', 'Cột B', 'Cột C', 'Cột D'])
    for i in range(2, 120): ws.append([f'Hàng {i}', i, i * 2, i * 3])
    ws.print_area = 'A1:D119'; ws.print_title_rows = '1:1'; ws.page_setup.orientation = 'landscape'; ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = 0.5; ws.page_margins.right = 0.5; ws.page_margins.top = 0.8; ws.page_margins.bottom = 0.8
    ws.oddHeader.center.text = '&"Times New Roman,Bold"BÁO CÁO IN THỬ'; ws.oddFooter.right.text = 'Trang &P / &N'; ws.oddFooter.left.text = '&D &T'
    ws.row_breaks.append(Break(id=40)); ws.row_breaks.append(Break(id=80)); ws.print_options.gridLines = True; ws.print_options.horizontalCentered = True
    s2 = wb.create_sheet('Dọc'); s2['A1'] = 'Trang dọc, lề mặc định'; s2.page_setup.orientation = 'portrait'; s2.page_setup.scale = 85
    wb.save(p('x09_thiet_lap_in.xlsx'))

def x10_protection_outline():
    wb = Workbook(); ws = wb.active; ws.title = 'Bảo vệ'
    ws['A1'] = 'Ô khóa (mặc định)'; ws['A2'] = 'Ô mở khóa'; ws['A2'].protection = ws['A2'].protection.copy(locked=False); ws['B2'] = 'nhập ở đây'; ws['B2'].protection = ws['B2'].protection.copy(locked=False)
    ws.protection.sheet = True; ws.protection.password = 'poffice'; ws.protection.formatCells = False
    s2 = wb.create_sheet('Nhóm')
    s2.append(['Mục', 'Giá trị'])
    for i in range(2, 30): s2.append([f'Mục {i}', i * 10])
    s2.row_dimensions.group(3, 8, outline_level=1, hidden=False); s2.row_dimensions.group(10, 20, outline_level=1, hidden=True); s2.row_dimensions.group(12, 15, outline_level=2)
    s2.column_dimensions.group('D', 'F', outline_level=1, hidden=False); s2['D1'] = 'D'; s2['E1'] = 'E'; s2['F1'] = 'F'
    s2.sheet_properties.outlinePr.summaryBelow = False
    wb.save(p('x10_bao_ve_nhom.xlsx'))

def x11_unicode_wide():
    wb = Workbook(); ws = wb.active; ws.title = 'Tiếng Việt'
    ws['A1'] = 'Cộng hòa xã hội chủ nghĩa Việt Nam – Độc lập – Tự do – Hạnh phúc'; ws['A2'] = 'Dòng 1\nDòng 2\nDòng 3'; ws['A2'].alignment = Alignment(wrap_text=True)
    ws['A3'] = 'Ký tự đặc biệt: <>&"\' ©®™ €£¥ 😀 ∑∆≈ 中文 한국어'; ws['A4'] = 'x' * 3000; ws['A5'] = '=HYPERLINK("https://example.com","Tới trang")'
    ws['A6'] = "   khoảng trắng đầu"; ws['A7'] = '0123'; ws['A8'] = 123; ws['A8'].number_format = '@'; ws['A9'] = 1e21; ws['A10'] = -0.000001234; ws['A11'] = 'TRUE'
    for c in range(1, 101): ws.cell(13, c, get_column_letter(c)); ws.cell(14, c, c)
    ws['A16'] = '=SUM(A14:CV14)'
    s2 = wb.create_sheet('Tên trang tính dài 31 ký tự!!'); s2['A1'] = "Trang có tên dài, có dấu và ký tự đặc biệt"
    s3 = wb.create_sheet("Có 'nháy' đơn"); s3['A1'] = "='Tên trang tính dài 31 ký tự!!'!A1"
    wb.save(p('x11_tieng_viet_rong.xlsx'))

def x12_empty_odd():
    wb = Workbook(); ws = wb.active; ws.title = 'Trống'
    s2 = wb.create_sheet('Xa gốc'); s2['Z100'] = 'Bắt đầu ở Z100'; s2['AB105'] = 42; s2['AB106'] = '=AB105*2'
    s3 = wb.create_sheet('Hàng cao'); s3['A1'] = 'Hàng rất cao'; s3.row_dimensions[1].height = 120; s3.column_dimensions['A'].width = 60; s3['A1'].alignment = Alignment(vertical='center', horizontal='center')
    s3['B1'] = None; s3['C1'] = ''; s3['D1'] = ' '
    s4 = wb.create_sheet('Ngày giờ'); s4['A1'] = datetime.datetime(2026, 12, 31, 23, 59, 59); s4['A1'].number_format = 'dd/mm/yyyy hh:mm:ss'; s4['A2'] = datetime.date(1900, 3, 1); s4['A3'] = datetime.timedelta(hours=30); s4['A3'].number_format = '[h]:mm'
    wb.save(p('x12_trang_trong_bat_thuong.xlsx'))

# ============================ DOCX ============================
def add_field(par, instr):
    r = par.add_run(); f1 = OxmlElement('w:fldChar'); f1.set(qn('w:fldCharType'), 'begin'); r._r.append(f1)
    r2 = par.add_run(); it = OxmlElement('w:instrText'); it.set(qn('xml:space'), 'preserve'); it.text = instr; r2._r.append(it)
    r3 = par.add_run(); f2 = OxmlElement('w:fldChar'); f2.set(qn('w:fldCharType'), 'separate'); r3._r.append(f2)
    r4 = par.add_run('1')
    r5 = par.add_run(); f3 = OxmlElement('w:fldChar'); f3.set(qn('w:fldCharType'), 'end'); r5._r.append(f3)

def add_bookmark(par, name, bid):
    s = OxmlElement('w:bookmarkStart'); s.set(qn('w:id'), str(bid)); s.set(qn('w:name'), name); par._p.insert(0, s)
    e = OxmlElement('w:bookmarkEnd'); e.set(qn('w:id'), str(bid)); par._p.append(e)

def add_hyperlink(par, url, text):
    part = par.part; rid = part.relate_to(url, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink', is_external=True)
    h = OxmlElement('w:hyperlink'); h.set(qn('r:id'), rid)
    r = OxmlElement('w:r'); rpr = OxmlElement('w:rPr'); st = OxmlElement('w:rStyle'); st.set(qn('w:val'), 'Hyperlink'); rpr.append(st); r.append(rpr)
    t = OxmlElement('w:t'); t.text = text; r.append(t); h.append(r); par._p.append(h)

def d01_basic():
    d = Document(); d.add_heading('Tài liệu cơ bản', 0)
    d.add_heading('1. Định dạng chữ', 1)
    pr = d.add_paragraph(); pr.add_run('Đậm ').bold = True; pr.add_run('nghiêng ').italic = True; pr.add_run('gạch chân ').underline = True
    r = pr.add_run('màu đỏ cỡ 16 '); r.font.color.rgb = RGBColor(0xC0, 0, 0); r.font.size = Pt(16); r2 = pr.add_run('Arial 10'); r2.font.name = 'Arial'; r2.font.size = Pt(10)
    r3 = pr.add_run(' chỉ số'); r3.font.subscript = True; r4 = pr.add_run(' mũ'); r4.font.superscript = True; r5 = pr.add_run(' gạch ngang'); r5.font.strike = True
    r6 = pr.add_run(' tô nền'); from docx.enum.text import WD_COLOR_INDEX; r6.font.highlight_color = WD_COLOR_INDEX.YELLOW
    d.add_heading('1.1. Căn lề', 2)
    for al, name in [(WD_ALIGN_PARAGRAPH.LEFT, 'trái'), (WD_ALIGN_PARAGRAPH.CENTER, 'giữa'), (WD_ALIGN_PARAGRAPH.RIGHT, 'phải'), (WD_ALIGN_PARAGRAPH.JUSTIFY, 'đều')]:
        q = d.add_paragraph(f'Đoạn căn {name}. ' + LOREM); q.alignment = al
    d.add_heading('2. Danh sách', 1)
    for i in range(3): d.add_paragraph(f'Gạch đầu dòng {i+1}', style='List Bullet')
    for i in range(3): d.add_paragraph(f'Đánh số {i+1}', style='List Number')
    d.add_paragraph('Mục con', style='List Bullet 2'); d.add_paragraph('Mục con số', style='List Number 2')
    d.add_heading('3. Khoảng cách và thụt lề', 1)
    q = d.add_paragraph('Đoạn thụt đầu dòng 1,27 cm, giãn dòng 1,5, cách trước 6pt cách sau 12pt. ' + LOREM)
    q.paragraph_format.first_line_indent = Cm(1.27); q.paragraph_format.line_spacing = 1.5; q.paragraph_format.space_before = Pt(6); q.paragraph_format.space_after = Pt(12)
    q2 = d.add_paragraph('Đoạn thụt lề trái 2 cm, phải 1 cm. ' + LOREM); q2.paragraph_format.left_indent = Cm(2); q2.paragraph_format.right_indent = Cm(1)
    d.add_paragraph('Ngắt trang tiếp theo').add_run().add_break(WD_BREAK.PAGE); d.add_paragraph('Trang 2 bắt đầu ở đây.')
    d.core_properties.title = 'Tài liệu cơ bản'; d.core_properties.author = 'Dũng'
    d.save(p('d01_co_ban.docx'))

def d02_tables():
    d = Document(); d.add_heading('Bảng', 1)
    t = d.add_table(rows=5, cols=4); t.style = 'Table Grid'; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for c, h in enumerate(['STT', 'Hạng mục', 'Số lượng', 'Ghi chú']): t.cell(0, c).text = h; t.cell(0, c).paragraphs[0].runs[0].bold = True
    for r in range(1, 5): t.cell(r, 0).text = str(r); t.cell(r, 1).text = f'Hạng mục {r}'; t.cell(r, 2).text = str(r * 10)
    t.cell(1, 3).merge(t.cell(2, 3)).text = 'Gộp dọc'; t.cell(3, 1).merge(t.cell(3, 3)).text = 'Gộp ngang'
    for c, w in enumerate([Cm(1.2), Cm(6), Cm(2.5), Cm(5)]):
        for cell in t.columns[c].cells: cell.width = w
    sh = OxmlElement('w:shd'); sh.set(qn('w:fill'), 'D9E1F2'); t.cell(0, 0)._tc.get_or_add_tcPr().append(sh)
    d.add_paragraph('Bảng không viền, lồng bảng:')
    t2 = d.add_table(rows=2, cols=2)
    t2.cell(0, 0).text = 'Ô ngoài'; inner = t2.cell(0, 1).add_table(rows=2, cols=2); inner.style = 'Table Grid'; inner.cell(0, 0).text = 'Trong 1'; inner.cell(1, 1).text = 'Trong 4'
    t2.cell(1, 0).text = 'Căn giữa dọc'; t2.cell(1, 0).vertical_alignment = 1
    d.add_paragraph('Bảng rộng 100% kiểu Light List:')
    t3 = d.add_table(rows=3, cols=6); t3.style = 'Light List Accent 1'
    for r in range(3):
        for c in range(6): t3.cell(r, c).text = f'{r},{c}'
    d.save(p('d02_bang.docx'))

def d03_images():
    d = Document(); d.add_heading('Ảnh và chú thích', 1)
    d.add_paragraph('Ảnh nội dòng cỡ 4 cm:'); d.add_picture(DOT, width=Cm(4)); cap = d.add_paragraph('Hình 1. Ảnh thử', style='Caption')
    pr = d.add_paragraph('Ảnh ở giữa dòng: '); pr.add_run().add_picture(DOT, width=Cm(1)); pr.add_run(' tiếp tục chữ sau ảnh.')
    q = d.add_paragraph(); q.alignment = WD_ALIGN_PARAGRAPH.CENTER; q.add_run().add_picture(DOT, width=Cm(8), height=Cm(3)); d.add_paragraph('Hình 2. Ảnh méo tỷ lệ 8×3 cm', style='Caption')
    d.save(p('d03_anh_chu_thich.docx'))

def d04_sections():
    d = Document(); s = d.sections[0]; s.page_height = Cm(29.7); s.page_width = Cm(21); s.left_margin = Cm(3); s.right_margin = Cm(1.5); s.top_margin = Cm(2); s.bottom_margin = Cm(2)
    s.header.paragraphs[0].text = 'Đầu trang section 1 – Công ty ABC'; fp = s.footer.paragraphs[0]; fp.text = 'Trang '; add_field(fp, 'PAGE'); fp.add_run(' / '); add_field(fp, 'NUMPAGES'); fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    d.add_heading('Section 1 – dọc A4', 1); [d.add_paragraph(LOREM * 3) for _ in range(6)]
    s2 = d.add_section(); s2.orientation = WD_ORIENT.LANDSCAPE; s2.page_width, s2.page_height = s.page_height, s.page_width; s2.header.is_linked_to_previous = False; s2.header.paragraphs[0].text = 'Đầu trang section 2 (ngang)'
    d.add_heading('Section 2 – ngang', 1); [d.add_paragraph(LOREM * 2) for _ in range(4)]
    s3 = d.add_section(); s3.orientation = WD_ORIENT.PORTRAIT; s3.page_width, s3.page_height = s.page_width, s.page_height
    cols = OxmlElement('w:cols'); cols.set(qn('w:num'), '2'); cols.set(qn('w:space'), '720'); s3._sectPr.append(cols)
    d.add_heading('Section 3 – hai cột, khác trang đầu', 1); [d.add_paragraph(LOREM * 2) for _ in range(8)]
    s3.different_first_page_header_footer = True; s3.first_page_header.paragraphs[0].text = 'Đầu trang đầu tiên khác'
    d.save(p('d04_section_dau_chan_trang.docx'))

def d05_toc_links():
    d = Document(); d.add_heading('Mục lục và liên kết', 0)
    toc = d.add_paragraph(); add_field(toc, 'TOC \\o "1-3" \\h \\z \\u')
    for i in range(1, 4):
        h = d.add_heading(f'{i}. Chương {i}', 1); add_bookmark(h, f'chuong{i}', i)
        for j in range(1, 3): d.add_heading(f'{i}.{j}. Mục {i}.{j}', 2); d.add_paragraph(LOREM)
    pr = d.add_paragraph('Xem '); add_hyperlink(pr, 'https://example.com', 'trang web'); pr.add_run(' và liên kết nội bộ tới ')
    h = OxmlElement('w:hyperlink'); h.set(qn('w:anchor'), 'chuong2'); r = OxmlElement('w:r'); t = OxmlElement('w:t'); t.text = 'Chương 2'; r.append(t); h.append(r); pr._p.append(h)
    pr2 = d.add_paragraph('Tham chiếu chéo: xem trang '); add_field(pr2, 'PAGEREF chuong3 \\h')
    d.save(p('d05_muc_luc_lien_ket.docx'))

def d06_styles_numbering():
    d = Document(); st = d.styles.add_style('Ghi chú kỹ thuật', 1); st.base_style = d.styles['Normal']; st.font.italic = True; st.font.size = Pt(10); st.font.color.rgb = RGBColor(0x59, 0x59, 0x59); st.paragraph_format.left_indent = Cm(1)
    d.styles['Normal'].font.name = 'Times New Roman'; d.styles['Normal'].font.size = Pt(13); d.styles['Normal'].element.rPr.rFonts.set(qn('w:eastAsia'), 'Times New Roman')
    d.add_heading('Kiểu tùy chỉnh và đánh số', 1); d.add_paragraph('Đoạn theo kiểu Normal Times 13.'); d.add_paragraph('Đoạn theo kiểu tùy chỉnh "Ghi chú kỹ thuật".', style='Ghi chú kỹ thuật')
    for s in ['Heading 1', 'Heading 2', 'Heading 3', 'Title', 'Subtitle', 'Quote', 'Intense Quote', 'List Paragraph', 'Caption']:
        d.add_paragraph(f'Kiểu {s}', style=s)
    d.add_heading('Đánh số nhiều cấp', 2)
    for i, lv in enumerate([0, 1, 1, 2, 0, 1]):
        q = d.add_paragraph(f'Mục cấp {lv + 1}', style='List Number')
        ilvl = OxmlElement('w:ilvl'); ilvl.set(qn('w:val'), str(lv)); numid = OxmlElement('w:numId'); numid.set(qn('w:val'), '1')
        numpr = OxmlElement('w:numPr'); numpr.append(ilvl); numpr.append(numid); q._p.get_or_add_pPr().append(numpr)
    q = d.add_paragraph('Tab dừng:\tcột 1\tcột 2\tcột 3'); q.paragraph_format.tab_stops.add_tab_stop(Cm(4)); q.paragraph_format.tab_stops.add_tab_stop(Cm(8)); q.paragraph_format.tab_stops.add_tab_stop(Cm(12))
    q2 = d.add_paragraph('Giữ cùng đoạn sau, không ngắt giữa dòng'); q2.paragraph_format.keep_with_next = True; q2.paragraph_format.keep_together = True; q2.paragraph_format.page_break_before = False
    q3 = d.add_paragraph('Đoạn có viền và nền'); pb = OxmlElement('w:pBdr')
    for side in ['top', 'left', 'bottom', 'right']:
        b = OxmlElement(f'w:{side}'); b.set(qn('w:val'), 'single'); b.set(qn('w:sz'), '6'); b.set(qn('w:color'), '1F4E79'); pb.append(b)
    q3._p.get_or_add_pPr().append(pb); sh = OxmlElement('w:shd'); sh.set(qn('w:fill'), 'FFF2CC'); sh.set(qn('w:val'), 'clear'); q3._p.get_or_add_pPr().append(sh)
    d.save(p('d06_kieu_danh_so.docx'))

def d07_long(pages=60, name='d07_van_ban_dai.docx'):
    d = Document(); d.add_heading('Văn bản dài', 0)
    for i in range(pages):
        d.add_heading(f'Chương {i+1}', 1)
        for j in range(9): d.add_paragraph(f'{i+1}.{j+1}. ' + LOREM * 2)
    d.save(p(name))

def d08_vi_official():
    d = Document(); s = d.sections[0]; s.left_margin = Cm(3); s.right_margin = Cm(2); s.top_margin = Cm(2); s.bottom_margin = Cm(2)
    d.styles['Normal'].font.name = 'Times New Roman'; d.styles['Normal'].font.size = Pt(14)
    t = d.add_table(rows=1, cols=2); t.autofit = False
    a, b = t.cell(0, 0), t.cell(0, 1); a.width = Cm(7); b.width = Cm(9)
    a.paragraphs[0].text = 'UBND TỈNH ABC\nSỞ THÔNG TIN VÀ TRUYỀN THÔNG'; a.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
    b.paragraphs[0].text = 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\nĐộc lập – Tự do – Hạnh phúc'; b.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER; b.paragraphs[0].runs[0].bold = True
    a.add_paragraph('Số: 123/SCT-VP').alignment = WD_ALIGN_PARAGRAPH.CENTER; q = b.add_paragraph('ABC, ngày 15 tháng 12 năm 2026'); q.alignment = WD_ALIGN_PARAGRAPH.CENTER; q.runs[0].italic = True
    q = d.add_paragraph(); q.alignment = WD_ALIGN_PARAGRAPH.CENTER; r = q.add_run('\nV/v triển khai phần mềm văn phòng P.Office'); r.bold = True
    q = d.add_paragraph('Kính gửi: Các phòng, đơn vị trực thuộc.'); q.alignment = WD_ALIGN_PARAGRAPH.CENTER; q.paragraph_format.space_before = Pt(12)
    for i in range(4):
        q = d.add_paragraph(f'{i+1}. ' + LOREM * 2); q.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY; q.paragraph_format.first_line_indent = Cm(1.27); q.paragraph_format.line_spacing = 1.3; q.paragraph_format.space_after = Pt(6)
    t2 = d.add_table(rows=1, cols=2); x, y = t2.cell(0, 0), t2.cell(0, 1)
    x.paragraphs[0].text = 'Nơi nhận:'; x.paragraphs[0].runs[0].bold = True; x.paragraphs[0].runs[0].italic = True; x.add_paragraph('- Như trên;'); x.add_paragraph('- Lưu: VT.')
    y.paragraphs[0].text = 'GIÁM ĐỐC'; y.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER; y.paragraphs[0].runs[0].bold = True; y.add_paragraph('\n\n\nNguyễn Văn A').alignment = WD_ALIGN_PARAGRAPH.CENTER
    d.save(p('d08_cong_van_nd30.docx'))

def d09_comments_textbox():
    d = Document(); d.add_heading('Nhận xét, hộp văn bản, hình vẽ', 1)
    q = d.add_paragraph('Câu này có nhận xét. ' + LOREM); d.add_comment(q.runs, text='Đề nghị làm rõ số liệu.', author='Lê Chi', initials='LC')
    q2 = d.add_paragraph('Câu thứ hai có nhận xét khác.'); d.add_comment(q2.runs, text='Đồng ý.', author='Dũng', initials='D')
    # hộp văn bản (wps) và hình chữ nhật – P.Office hiển thị nội dung, giữ nguyên khi lưu
    tb = ('<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
          '<w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
          '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>3600000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>'
          '<wp:extent cx="2160000" cy="720000"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapSquare wrapText="bothSides"/><wp:docPr id="7" name="Hộp văn bản 1"/>'
          '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2160000" cy="720000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFF2CC"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="BF9000"/></a:solidFill></a:ln></wps:spPr>'
          '<wps:txbx><w:txbxContent><w:p><w:r><w:t>Nội dung trong hộp văn bản</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr wrap="square" rtlCol="0"><a:spAutoFit/></wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>')
    from docx.oxml import parse_xml
    q3 = d.add_paragraph('Đoạn có hộp văn bản nổi bên phải. ' + LOREM * 2); q3._p.append(parse_xml(tb))
    d.add_paragraph(LOREM * 3)
    d.save(p('d09_nhan_xet_hop_van_ban.docx'))

def d10_track_changes():
    d = Document(); d.add_heading('Theo dõi thay đổi', 1)
    q = d.add_paragraph('Văn bản gốc giữ nguyên, ')
    ins = OxmlElement('w:ins'); ins.set(qn('w:id'), '1'); ins.set(qn('w:author'), 'Lê Chi'); ins.set(qn('w:date'), '2026-12-15T10:00:00Z')
    r = OxmlElement('w:r'); t = OxmlElement('w:t'); t.set(qn('xml:space'), 'preserve'); t.text = 'phần chèn thêm, '; r.append(t); ins.append(r); q._p.append(ins)
    dl = OxmlElement('w:del'); dl.set(qn('w:id'), '2'); dl.set(qn('w:author'), 'Lê Chi'); dl.set(qn('w:date'), '2026-12-15T10:01:00Z')
    r2 = OxmlElement('w:r'); dt = OxmlElement('w:delText'); dt.set(qn('xml:space'), 'preserve'); dt.text = 'phần bị xóa, '; r2.append(dt); dl.append(r2); q._p.append(dl)
    q.add_run('và phần cuối.')
    for i in range(3): d.add_paragraph(LOREM)
    # bật theo dõi thay đổi trong settings
    settings = d.settings.element; tr = OxmlElement('w:trackRevisions'); settings.append(tr)
    d.save(p('d10_theo_doi_thay_doi.docx'))

# ============================ PPTX ============================
def p01_basic():
    pr = Presentation(); s = pr.slides.add_slide(pr.slide_layouts[0]); s.shapes.title.text = 'Bài trình bày cơ bản'; s.placeholders[1].text = 'Phụ đề tiếng Việt'
    s2 = pr.slides.add_slide(pr.slide_layouts[1]); s2.shapes.title.text = 'Nội dung nhiều cấp'; tf = s2.placeholders[1].text_frame; tf.text = 'Cấp 1'
    for lv, txt in [(1, 'Cấp 2 a'), (1, 'Cấp 2 b'), (2, 'Cấp 3'), (0, 'Cấp 1 khác')]:
        para = tf.add_paragraph(); para.text = txt; para.level = lv
    s3 = pr.slides.add_slide(pr.slide_layouts[3]); s3.shapes.title.text = 'Hai nội dung'; s3.placeholders[1].text = 'Trái'; s3.placeholders[2].text = 'Phải'
    s4 = pr.slides.add_slide(pr.slide_layouts[2]); s4.shapes.title.text = 'Đầu mục phần'; s5 = pr.slides.add_slide(pr.slide_layouts[5]); s5.shapes.title.text = 'Chỉ tiêu đề'
    s6 = pr.slides.add_slide(pr.slide_layouts[6]); tb = s6.shapes.add_textbox(PInches(1), PInches(1), PInches(6), PInches(1)); tb.text_frame.text = 'Trang trống có hộp văn bản'
    pr.slides.add_slide(pr.slide_layouts[8]).shapes.title.text = 'Ảnh có chú thích'
    pr.save(p('p01_co_ban.pptx'))

def p02_shapes():
    pr = Presentation(); pr.slide_width = PInches(13.333); pr.slide_height = PInches(7.5)
    s = pr.slides.add_slide(pr.slide_layouts[6])
    for i, (shp, col) in enumerate([(MSO_SHAPE.RECTANGLE, 'C00000'), (MSO_SHAPE.ROUNDED_RECTANGLE, '0070C0'), (MSO_SHAPE.OVAL, '00B050'), (MSO_SHAPE.ISOSCELES_TRIANGLE, 'FFC000'), (MSO_SHAPE.RIGHT_ARROW, '7030A0'), (MSO_SHAPE.STAR_5_POINT, 'FF6600'), (MSO_SHAPE.DIAMOND, '808080'), (MSO_SHAPE.HEXAGON, '00B0F0')]):
        sh = s.shapes.add_shape(shp, PInches(0.5 + (i % 4) * 3.1), PInches(0.5 + (i // 4) * 3.2), PInches(2.6), PInches(2.4))
        sh.fill.solid(); sh.fill.fore_color.rgb = PRGB.from_string(col); sh.line.color.rgb = PRGB(0x33, 0x33, 0x33); sh.line.width = PPt(2)
        sh.text_frame.text = f'Hình {i+1}'; sh.text_frame.paragraphs[0].runs[0].font.size = PPt(20); sh.text_frame.paragraphs[0].runs[0].font.bold = True
        if i == 2: sh.rotation = 30
    ln = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, PInches(0.5), PInches(7), PInches(12.8), PInches(7)); ln.line.color.rgb = PRGB(0xC0, 0, 0); ln.line.width = PPt(3)
    s2 = pr.slides.add_slide(pr.slide_layouts[6]); g = s2.shapes.add_group_shape()
    a = g.shapes.add_shape(MSO_SHAPE.RECTANGLE, PInches(1), PInches(1), PInches(2), PInches(1)); a.text_frame.text = 'Trong nhóm 1'
    b = g.shapes.add_shape(MSO_SHAPE.OVAL, PInches(3.5), PInches(1), PInches(2), PInches(1)); b.text_frame.text = 'Trong nhóm 2'
    tb = s2.shapes.add_textbox(PInches(1), PInches(3), PInches(8), PInches(2)); tf = tb.text_frame; tf.word_wrap = True; tf.text = 'Hộp văn bản có nhiều đoạn, màu, cỡ chữ khác nhau.'
    q = tf.add_paragraph(); r = q.add_run(); r.text = 'Đoạn 2 màu xanh 28pt'; r.font.color.rgb = PRGB(0, 0x70, 0xC0); r.font.size = PPt(28)
    q2 = tf.add_paragraph(); r2 = q2.add_run(); r2.text = 'Đoạn 3 nghiêng, gạch chân'; r2.font.italic = True; r2.font.underline = True; q2.alignment = 2
    pr.save(p('p02_hinh_khoi.pptx'))

def p03_images():
    pr = Presentation(); s = pr.slides.add_slide(pr.slide_layouts[5]); s.shapes.title.text = 'Ảnh'
    s.shapes.add_picture(DOT, PInches(0.5), PInches(1.8), width=PInches(3)); pic = s.shapes.add_picture(DOT, PInches(4), PInches(1.8), width=PInches(4), height=PInches(2)); pic.rotation = 15
    pic2 = s.shapes.add_picture(DOT, PInches(0.5), PInches(5), width=PInches(2)); pic2.crop_left = 0.2; pic2.crop_right = 0.2
    s2 = pr.slides.add_slide(pr.slide_layouts[8]); s2.shapes.title.text = 'Ảnh trong chỗ giữ chỗ'; s2.placeholders[1].insert_picture(DOT); s2.placeholders[2].text = 'Chú thích ảnh'
    pr.save(p('p03_anh.pptx'))

def p04_tables_charts():
    pr = Presentation(); s = pr.slides.add_slide(pr.slide_layouts[5]); s.shapes.title.text = 'Bảng'
    t = s.shapes.add_table(4, 4, PInches(0.5), PInches(1.8), PInches(9), PInches(2.5)).table
    for c, h in enumerate(['Chỉ tiêu', 'Q1', 'Q2', 'Q3']): t.cell(0, c).text = h
    for r in range(1, 4):
        t.cell(r, 0).text = f'Chỉ tiêu {r}'
        for c in range(1, 4): t.cell(r, c).text = str(r * c * 10)
    t.cell(3, 1).merge(t.cell(3, 3)); t.cell(3, 1).text = 'Ô gộp'
    s2 = pr.slides.add_slide(pr.slide_layouts[5]); s2.shapes.title.text = 'Biểu đồ cột và tròn'
    cd = CategoryChartData(); cd.categories = ['T1', 'T2', 'T3', 'T4']; cd.add_series('Miền Bắc', (20, 35, 30, 40)); cd.add_series('Miền Nam', (25, 30, 45, 38))
    ch = s2.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, PInches(0.3), PInches(1.5), PInches(5), PInches(4.5), cd).chart; ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.BOTTOM; ch.has_title = True; ch.chart_title.text_frame.text = 'Doanh thu'
    cd2 = CategoryChartData(); cd2.categories = ['A', 'B', 'C']; cd2.add_series('Cơ cấu', (50, 30, 20))
    s2.shapes.add_chart(XL_CHART_TYPE.PIE, PInches(5.5), PInches(1.5), PInches(4), PInches(4.5), cd2)
    s3 = pr.slides.add_slide(pr.slide_layouts[5]); s3.shapes.title.text = 'Đường và thanh'
    cd3 = CategoryChartData(); cd3.categories = [f'T{i}' for i in range(1, 7)]; cd3.add_series('Xu hướng', (1, 3, 2, 5, 4, 6))
    s3.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, PInches(0.3), PInches(1.5), PInches(4.5), PInches(4.5), cd3)
    s3.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, PInches(5), PInches(1.5), PInches(4.5), PInches(4.5), cd)
    pr.save(p('p04_bang_bieu_do.pptx'))

def p05_notes_hidden():
    pr = Presentation()
    for i in range(6):
        s = pr.slides.add_slide(pr.slide_layouts[1]); s.shapes.title.text = f'Trang {i+1}'; s.placeholders[1].text = LOREM
        s.notes_slide.notes_text_frame.text = f'Ghi chú người thuyết trình cho trang {i+1}. ' + LOREM
        if i in (2, 4): s._element.set('show', '0')
    # chân trang: số trang + ngày + chữ
    pr.save(p('p05_ghi_chu_trang_an.pptx'))

def p06_4x3_many(n=60, name='p06_4x3_nhieu_trang.pptx'):
    pr = Presentation(); pr.slide_width = PInches(10); pr.slide_height = PInches(7.5)
    for i in range(n):
        s = pr.slides.add_slide(pr.slide_layouts[1 if i % 7 else 0]); s.shapes.title.text = f'Trang {i+1} / {n}'
        if i % 7: s.placeholders[1].text = '\n'.join(f'Ý {j+1}: {LOREM[:60]}' for j in range(4))
        else: s.placeholders[1].text = 'Phần mới'
    pr.save(p(name))

def p07_vi_links():
    pr = Presentation(); s = pr.slides.add_slide(pr.slide_layouts[1]); s.shapes.title.text = 'Tiếng Việt – phông và liên kết'
    tf = s.placeholders[1].text_frame; tf.text = 'Times New Roman 24'; tf.paragraphs[0].runs[0].font.name = 'Times New Roman'; tf.paragraphs[0].runs[0].font.size = PPt(24)
    q = tf.add_paragraph(); r = q.add_run(); r.text = 'Liên kết tới trang web'; r.hyperlink.address = 'https://example.com'
    q2 = tf.add_paragraph(); r2 = q2.add_run(); r2.text = 'Arial đậm màu'; r2.font.name = 'Arial'; r2.font.bold = True; r2.font.color.rgb = PRGB(0x9D, 0x17, 0x4D)
    q3 = tf.add_paragraph(); q3.text = 'Ký tự: ©®™ €£ 😀 ∑ 中文'
    s2 = pr.slides.add_slide(pr.slide_layouts[6]); bg = s2.background.fill; bg.solid(); bg.fore_color.rgb = PRGB(0x1F, 0x4E, 0x79)
    tb = s2.shapes.add_textbox(PInches(1), PInches(2), PInches(8), PInches(2)); tb.text_frame.text = 'Nền xanh đậm, chữ trắng'; tb.text_frame.paragraphs[0].runs[0].font.color.rgb = PRGB(0xFF, 0xFF, 0xFF); tb.text_frame.paragraphs[0].runs[0].font.size = PPt(40)
    pr.save(p('p07_tieng_viet_lien_ket.pptx'))

def p08_smartart_like():
    pr = Presentation(); s = pr.slides.add_slide(pr.slide_layouts[5]); s.shapes.title.text = 'Sơ đồ quy trình (hình + nối)'
    prev = None
    for i in range(4):
        sh = s.shapes.add_shape(MSO_SHAPE.CHEVRON if i else MSO_SHAPE.PENTAGON, PInches(0.5 + i * 2.3), PInches(3), PInches(2.2), PInches(1.2)); sh.text_frame.text = f'Bước {i+1}'
        sh.fill.solid(); sh.fill.fore_color.rgb = PRGB(0x3C, 0x81, 0xB5)
        if prev is not None:
            c = s.shapes.add_connector(MSO_CONNECTOR.ELBOW, PInches(0.5 + (i - 1) * 2.3 + 2.2), PInches(3.6), PInches(0.5 + i * 2.3), PInches(3.6)); c.line.color.rgb = PRGB(0x33, 0x33, 0x33)
        prev = sh
    s2 = pr.slides.add_slide(pr.slide_layouts[5]); s2.shapes.title.text = 'Phân cấp'
    top = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, PInches(3.5), PInches(1.8), PInches(3), PInches(0.9)); top.text_frame.text = 'Giám đốc'
    for i, nm in enumerate(['Phòng A', 'Phòng B', 'Phòng C']):
        b = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, PInches(0.8 + i * 3), PInches(4), PInches(2.6), PInches(0.9)); b.text_frame.text = nm
        s2.shapes.add_connector(MSO_CONNECTOR.ELBOW, PInches(5), PInches(2.7), PInches(2.1 + i * 3), PInches(4))
    pr.save(p('p08_so_do.pptx'))

# ============================ LibreOffice ============================
def lo_resave(names):
    """Lưu lại bằng LibreOffice để có hương vị LibreOffice (lo_*.xlsx/docx/pptx)."""
    tmp = os.path.join(OUT, '_lo'); os.makedirs(tmp, exist_ok=True)
    fmt = {'.xlsx': 'xlsx:Calc MS Excel 2007 XML', '.docx': 'docx:MS Word 2007 XML', '.pptx': 'pptx:Impress MS PowerPoint 2007 XML'}
    for n in names:
        ext = os.path.splitext(n)[1]
        subprocess.run(['soffice', '--headless', '--convert-to', fmt[ext], '--outdir', tmp, p(n)], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=180)
        shutil.move(os.path.join(tmp, n), p('lo_' + n))
    shutil.rmtree(tmp, ignore_errors=True)

if __name__ == '__main__':
    os.makedirs(OUT, exist_ok=True)
    for f in [x01_basic_types, x02_styles, x03_multi_sheets, x04_tables_filters, x05_cond_format_validation, x06_charts, x07_images_comments, x08_large_formulas, x09_print_setup, x10_protection_outline, x11_unicode_wide, x12_empty_odd,
              d01_basic, d02_tables, d03_images, d04_sections, d05_toc_links, d06_styles_numbering, d07_long, d08_vi_official, d09_comments_textbox, d10_track_changes,
              p01_basic, p02_shapes, p03_images, p04_tables_charts, p05_notes_hidden, p06_4x3_many, p07_vi_links, p08_smartart_like]:
        f(); print('✓', f.__name__)
    if '--no-lo' not in sys.argv:
        lo_resave(['x02_dinh_dang.xlsx', 'x04_bang_va_loc.xlsx', 'x06_bieu_do.xlsx', 'x09_thiet_lap_in.xlsx', 'd01_co_ban.docx', 'd02_bang.docx', 'd04_section_dau_chan_trang.docx', 'd06_kieu_danh_so.docx', 'p01_co_ban.pptx', 'p02_hinh_khoi.pptx', 'p04_bang_bieu_do.pptx', 'p07_tieng_viet_lien_ket.pptx'])
        print('✓ LibreOffice lưu lại 12 tệp')
    print('Tổng:', len([f for f in os.listdir(OUT) if f.endswith(('.xlsx', '.docx', '.pptx'))]), 'tệp trong', OUT)
