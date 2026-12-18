"""Tệp Office 97–2003 cho kiểm thử bộ đọc .xls/.doc/.ppt: dựng bằng openpyxl/python-docx/python-pptx rồi LibreOffice lưu sang định dạng cũ.
Chạy: python3 make_legacy.py (cần soffice). Kết quả: legacy/sample.xls (… .doc, .ppt)."""
import os, subprocess, tempfile, shutil
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment

here = os.path.dirname(os.path.abspath(__file__)); out = os.path.join(here, 'legacy'); os.makedirs(out, exist_ok=True)
tmp = tempfile.mkdtemp()

wb = Workbook(); ws = wb.active; ws.title = 'Tổng hợp'
ws['A1'] = 'BẢNG DỰ TOÁN'; ws['A1'].font = Font(name='Times New Roman', size=14, bold=True, color='C00000'); ws.merge_cells('A1:D1')
ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
thin = Side(style='thin'); bd = Border(left=thin, right=thin, top=thin, bottom=thin)
for i, h in enumerate(['STT', 'Nội dung', 'Số lượng', 'Thành tiền']):
    c = ws.cell(row=3, column=i + 1, value=h); c.font = Font(bold=True); c.fill = PatternFill('solid', fgColor='D9D9D9'); c.border = bd
for r in range(4, 14):
    ws.cell(row=r, column=1, value=r - 3); ws.cell(row=r, column=2, value=f'Hạng mục {r - 3}'); ws.cell(row=r, column=3, value=(r - 3) * 1.5)
    ws.cell(row=r, column=4, value=f'=C{r}*\'Đơn giá\'!$B$2')
    for c in range(1, 5): ws.cell(row=r, column=c).border = bd
ws['C14'] = 'Tổng'; ws['D14'] = '=SUM(D4:D13)'; ws['D14'].number_format = '#,##0'
ws['E4'] = '=IF(D4>100,"Lớn","Nhỏ")'; ws['E5'] = '=ROUND(D5/3,2)'; ws['E6'] = '=VLOOKUP(2,A4:D13,4,FALSE)'; ws['E7'] = '=CONCATENATE(B4," - ",B5)'
ws['E8'] = '=SUMIF(C4:C13,">5",D4:D13)'; ws['E9'] = '=COUNTIF(C4:C13,">5")'; ws['E10'] = '=Tong_cong*2'
ws.column_dimensions['B'].width = 30; ws.row_dimensions[1].height = 30; ws.freeze_panes = 'B4'
ws2 = wb.create_sheet('Đơn giá'); ws2['A2'] = 'Đơn giá'; ws2['B2'] = 1250000
from openpyxl.workbook.defined_name import DefinedName
wb.defined_names['Tong_cong'] = DefinedName('Tong_cong', attr_text="'Tổng hợp'!$D$14")
p = os.path.join(tmp, 'sample.xlsx'); wb.save(p)

# Word: đề mục, chữ đậm/màu, bảng viền, danh sách số, ảnh, chân trang, trang ngang
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.section import WD_ORIENT
from PIL import Image
d = Document()
d.add_heading('THUYẾT MINH DỰ ÁN', level=1)
d.add_heading('Mục tiêu', level=2)
pp = d.add_paragraph('Đoạn văn có '); r = pp.add_run('chữ đậm màu đỏ'); r.bold = True; r.font.color.rgb = RGBColor(0xC0, 0, 0); pp.add_run(' và chữ thường.')
for t in ['Bước một', 'Bước hai', 'Bước ba']: d.add_paragraph(t, style='List Number')
tb = d.add_table(rows=2, cols=3); tb.style = 'Table Grid'
for i, h in enumerate(['STT', 'Nội dung', 'Ghi chú']): tb.cell(0, i).text = h
tb.cell(1, 0).text = '1'; tb.cell(1, 1).text = 'Máy chủ'; tb.cell(1, 2).text = 'Đã có'
img = os.path.join(tmp, 'a.png'); Image.new('RGB', (120, 60), (30, 120, 200)).save(img)
d.add_picture(img, width=Cm(4))
d.sections[0].footer.paragraphs[0].text = 'Chân trang thử'
s2 = d.add_section(); s2.orientation = WD_ORIENT.LANDSCAPE; s2.page_width, s2.page_height = s2.page_height, s2.page_width
d.add_paragraph('Trang ngang')
pd = os.path.join(tmp, 'sample.docx'); d.save(pd)

# PowerPoint: trang tiêu đề, gạch đầu dòng nhiều cấp, hình màu có chữ, ảnh, nền màu
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor as PRGB
from pptx.enum.shapes import MSO_SHAPE
pr = Presentation(); pr.slide_width, pr.slide_height = Inches(10), Inches(7.5)
s1 = pr.slides.add_slide(pr.slide_layouts[0]); s1.shapes.title.text = 'BÁO CÁO DỰ ÁN'; s1.placeholders[1].text = 'Chuyển đổi số 2026'
s2 = pr.slides.add_slide(pr.slide_layouts[1]); s2.shapes.title.text = 'Nội dung chính'
tf = s2.placeholders[1].text_frame; tf.text = 'Hiện trạng hệ thống'
for t, l in [('Hạ tầng máy chủ', 1), ('Phần mềm nghiệp vụ', 1), ('Giải pháp đề xuất', 0)]:
    q = tf.add_paragraph(); q.text = t; q.level = l
s3 = pr.slides.add_slide(pr.slide_layouts[6])
bx = s3.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1), Inches(1), Inches(3), Inches(1.5)); bx.fill.solid(); bx.fill.fore_color.rgb = PRGB(0x1F, 0x4E, 0x79)
bx.text_frame.text = 'Khối xử lý'; r0 = bx.text_frame.paragraphs[0].runs[0]; r0.font.bold = True; r0.font.size = Pt(24); r0.font.color.rgb = PRGB(255, 255, 255)
el = s3.shapes.add_shape(MSO_SHAPE.OVAL, Inches(5), Inches(1), Inches(2), Inches(2)); el.fill.solid(); el.fill.fore_color.rgb = PRGB(0xC0, 0, 0)
s3.shapes.add_picture(img, Inches(1), Inches(4), Inches(3))
tb = s3.shapes.add_textbox(Inches(5), Inches(4), Inches(4), Inches(1)); tb.text_frame.text = 'Chữ nghiêng xanh'; rr = tb.text_frame.paragraphs[0].runs[0]; rr.font.italic = True; rr.font.color.rgb = PRGB(0, 0x70, 0xC0); rr.font.size = Pt(20)
s3.background.fill.solid(); s3.background.fill.fore_color.rgb = PRGB(0xFF, 0xF2, 0xCC)
pp2 = os.path.join(tmp, 'sample.pptx'); pr.save(pp2)

for src, fmt in [(p, 'xls'), (pd, 'doc'), (pp2, 'ppt')]:
    subprocess.run(['soffice', '--headless', '--convert-to', fmt, '--outdir', out, src], check=True, capture_output=True, timeout=180)
shutil.rmtree(tmp)
print('ok', os.listdir(out))
