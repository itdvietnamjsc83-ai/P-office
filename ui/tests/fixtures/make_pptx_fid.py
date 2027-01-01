"""Tệp PowerPoint kiểm thử độ trung thực (giữ định dạng gốc): chữ nhiều định dạng, dấu đầu dòng nhiều cấp,
nền trang, hộp văn bản, hình theo kiểu chủ đề (tô chuyển sắc, chữ trắng theo fontRef), nhóm hình, ảnh cắt, đường có mũi tên."""
import sys, io
from pptx import Presentation
from pptx.util import Pt, Inches
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from lxml import etree
from PIL import Image

out = sys.argv[1]
prs = Presentation()
prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
s = prs.slides.add_slide(prs.slide_layouts[0])
s.shapes.title.text = 'Báo cáo tổng kết năm 2026'
s.placeholders[1].text = 'Phòng Kế hoạch – Tài chính'
s = prs.slides.add_slide(prs.slide_layouts[1])
s.shapes.title.text = 'Kết quả chính'
tf = s.placeholders[1].text_frame
tf.text = 'Doanh thu tăng 18% so với năm trước'
p = tf.add_paragraph(); p.text = 'Miền Bắc: 42%'; p.level = 1
p = tf.add_paragraph(); p.text = 'Miền Nam: 35%'; p.level = 1
p = tf.add_paragraph(); r = p.add_run(); r.text = 'Chi phí giảm '; r2 = p.add_run(); r2.text = '7%'; r2.font.bold = True; r2.font.color.rgb = RGBColor(0xC0, 0, 0); r3 = p.add_run(); r3.text = ' nhờ chuyển đổi số'
p = tf.add_paragraph(); p.text = 'Lợi nhuận đạt kế hoạch'; p.level = 0
s = prs.slides.add_slide(prs.slide_layouts[6])
bg = s.background.fill; bg.solid(); bg.fore_color.rgb = RGBColor(0x1F, 0x3A, 0x5F)
tb = s.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(1.5))
tb.text_frame.text = 'Trang nền tối, chữ trắng cỡ 40'
r = tb.text_frame.paragraphs[0].runs[0]; r.font.size = Pt(40); r.font.color.rgb = RGBColor(255, 255, 255)
sh = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1), Inches(3), Inches(4), Inches(2))
sh.text_frame.text = 'Hình bo góc có chữ'
sh2 = s.shapes.add_shape(MSO_SHAPE.CHEVRON, Inches(6), Inches(3), Inches(3), Inches(2))
# nhóm hai hình
g = s.shapes.add_group_shape()
g.shapes.add_shape(MSO_SHAPE.OVAL, Inches(10), Inches(1), Inches(1), Inches(1))
g.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE, Inches(11.2), Inches(1), Inches(1), Inches(1))
g.name = 'Nhóm thử'
# ảnh cắt 25% bên trái
buf = io.BytesIO(); im = Image.new('RGB', (200, 100), (0, 160, 80)); im.paste((220, 30, 30), (0, 0, 100, 100)); im.save(buf, 'PNG'); buf.seek(0)
pic = s.shapes.add_picture(buf, Inches(10), Inches(3), Inches(2), Inches(2))
pic.crop_left = 0.25
# đường có mũi tên
cx = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(1), Inches(6), Inches(9), Inches(6.5))
ln = cx.line._get_or_add_ln(); te = etree.SubElement(ln, '{http://schemas.openxmlformats.org/drawingml/2006/main}tailEnd'); te.set('type', 'triangle')
cx.line.width = Pt(3); cx.line.color.rgb = RGBColor(0xFF, 0xC0, 0x00)
prs.save(out)
