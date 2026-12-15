# -*- coding: utf-8 -*-
"""Sinh tệp PPTX mẫu nhiều thành phần để kiểm thử bộ đọc/ghi của P.Office Slide. Chạy: python3 make_pptx.py → sample1.pptx"""
import io, os
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.oxml.ns import qn
from lxml import etree
from PIL import Image, ImageDraw

HERE = os.path.dirname(os.path.abspath(__file__))
prs = Presentation()
prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
prs.core_properties.title = 'Bài trình chiếu mẫu'

# 1. trang tiêu đề
s1 = prs.slides.add_slide(prs.slide_layouts[0])
s1.shapes.title.text = 'BÁO CÁO TỔNG KẾT 2026'
s1.placeholders[1].text = 'P.OFFICE – bộ phần mềm văn phòng'
s1.notes_slide.notes_text_frame.text = 'Chào hỏi, giới thiệu mục tiêu.'

# 2. tiêu đề và nội dung (2 cấp), hình khối
s2 = prs.slides.add_slide(prs.slide_layouts[1])
s2.shapes.title.text = 'Kết quả chính'
tf = s2.placeholders[1].text_frame
tf.text = 'Hoàn thành khung giao diện'
p = tf.add_paragraph(); p.text = 'Ribbon đủ tab'; p.level = 1
p = tf.add_paragraph(); p.text = 'Gõ tiếng Việt ổn định'; p.level = 0
r = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(8.5), Inches(4.2), Inches(3.5), Inches(1.6))
r.fill.solid(); r.fill.fore_color.rgb = RGBColor(0xFB, 0xEA, 0xF1); r.line.color.rgb = RGBColor(0x9D, 0x17, 0x4D); r.line.width = Pt(2)
r.text_frame.text = 'Ghi chú nổi bật'; r.text_frame.paragraphs[0].runs[0].font.color.rgb = RGBColor(0x9D, 0x17, 0x4D)
e = s2.shapes.add_shape(MSO_SHAPE.OVAL, Inches(8.5), Inches(1.6), Inches(1.5), Inches(1.5)); e.fill.solid(); e.fill.fore_color.rgb = RGBColor(0x3C, 0x81, 0xB5); e.line.fill.background()
a = s2.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(10.3), Inches(1.8), Inches(2), Inches(1)); a.fill.solid(); a.fill.fore_color.rgb = RGBColor(0x0F, 0x76, 0x6E)
st = s2.shapes.add_shape(MSO_SHAPE.STAR_5_POINT, Inches(8.6), Inches(3.0), Inches(1.0), Inches(1.0)); st.fill.solid(); st.fill.fore_color.rgb = RGBColor(0xF5, 0x9E, 0x0B)
tb = s2.shapes.add_textbox(Inches(0.7), Inches(6.2), Inches(5), Inches(0.6)); tb.text_frame.text = 'Hộp văn bản tự do'
# chuyển tiếp đẩy từ phải, 0,8 s, tự chuyển sau 5 s
tr = etree.fromstring('<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14"><p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" spd="med" p14:dur="800" advTm="5000"><p:push dir="l"/></p:transition></mc:Choice><mc:Fallback><p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" spd="med" advTm="5000"><p:push dir="l"/></p:transition></mc:Fallback></mc:AlternateContent>')
s2._element.insert(list(s2._element).index(s2._element.find(qn('p:clrMapOvr'))) + 1, tr)

# 3. hai nội dung + ảnh + bảng
s3 = prs.slides.add_slide(prs.slide_layouts[3])
s3.shapes.title.text = 'Writer và Sheet'
s3.placeholders[1].text_frame.text = 'Mục lục tự cập nhật'
s3.placeholders[2].text_frame.text = 'Khoảng 120 hàm'
img = Image.new('RGB', (320, 200), (60, 129, 181)); d = ImageDraw.Draw(img); d.ellipse([40, 20, 280, 180], fill=(255, 255, 255)); buf = io.BytesIO(); img.save(buf, 'PNG'); buf.seek(0)
s3.shapes.add_picture(buf, Inches(9.5), Inches(4.5), width=Inches(3))
tbl = s3.shapes.add_table(3, 3, Inches(0.7), Inches(4.5), Inches(6), Inches(1.8)).table
for ci, h in enumerate(['Hạng mục', 'Kế hoạch', 'Thực hiện']): tbl.cell(0, ci).text = h
tbl.cell(1, 0).text = 'Writer'; tbl.cell(1, 1).text = '100'; tbl.cell(1, 2).text = '95'
tbl.cell(2, 0).text = 'Sheet'; tbl.cell(2, 1).text = '100'; tbl.cell(2, 2).text = '90'

# 4. biểu đồ (giữ nguyên)
s4 = prs.slides.add_slide(prs.slide_layouts[5])
s4.shapes.title.text = 'Biểu đồ tiến độ'
cd = CategoryChartData(); cd.categories = ['Q1', 'Q2', 'Q3', 'Q4']; cd.add_series('Tiến độ', (20, 45, 70, 95))
s4.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1.5), Inches(8), Inches(5), cd)

# 5. ẩn
s5 = prs.slides.add_slide(prs.slide_layouts[1])
s5.shapes.title.text = 'Trang dự phòng (ẩn)'
s5.placeholders[1].text_frame.text = 'Không chiếu'
s5._element.set('show', '0')

# 6. đầu mục phần
s6 = prs.slides.add_slide(prs.slide_layouts[2])
s6.shapes.title.text = 'Kế hoạch 2027'
s6.placeholders[1].text_frame.text = 'Phát hành bản 1.0'

# phần (section): Mở đầu [1], Kết quả [2-5], Định hướng [6]
ids = [sld.rId for sld in prs.slides._sldIdLst]
sid = [int(sld.get('id')) for sld in prs.slides._sldIdLst]
def sec(name, idlist, n):
    return f'<p14:section xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" name="{name}" id="{{A1B2C3D4-0000-0000-0000-00000000000{n}}}"><p14:sldIdLst>' + ''.join(f'<p14:sldId id="{i}"/>' for i in idlist) + '</p14:sldIdLst></p14:section>'
ext = etree.fromstring('<p:extLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">' + sec('Mở đầu', sid[:1], 1) + sec('Kết quả', sid[1:5], 2) + sec('Định hướng', sid[5:], 3) + '</p14:sectionLst></p:ext></p:extLst>')
prs.part._element.append(ext)
prs.save(os.path.join(HERE, 'sample1.pptx'))
print('ok sample1.pptx')
