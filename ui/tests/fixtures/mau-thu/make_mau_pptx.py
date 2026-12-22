"""Tệp mẫu PowerPoint vận hành thử: tiêu đề, gạch đầu dòng nhiều cấp, nhiều phông, bảng dài, ảnh, hình vẽ,
biểu đồ, hộp chữ xoay, ghi chú người thuyết trình, số trang chiếu.
Chạy: python3 -I make_mau_pptx.py <thư-mục-ra>  →  07-trinh-chieu.pptx"""
import sys, os, io
from pptx import Presentation
from pptx.util import Cm, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from PIL import Image, ImageDraw

out = sys.argv[1] if len(sys.argv) > 1 else '.'
FONTS = ['Times New Roman', 'Arial', 'Calibri', 'Tahoma', 'Cambria', 'Courier New', 'Verdana', 'Segoe UI']


def png(w, h, rgb, label):
    im = Image.new('RGB', (w, h), rgb); d = ImageDraw.Draw(im)
    d.rectangle([4, 4, w - 5, h - 5], outline=(40, 40, 40), width=4); d.line([0, 0, w, h], fill=(90, 90, 90), width=3); d.text((w // 2 - 20, h // 2), label, fill=(0, 0, 0))
    b = io.BytesIO(); im.save(b, 'PNG'); b.seek(0); return b


prs = Presentation(); prs.slide_width, prs.slide_height = Cm(33.867), Cm(19.05)
L = prs.slide_layouts


def notes(s, t): s.notes_slide.notes_text_frame.text = t


# 1. Trang tiêu đề
s = prs.slides.add_slide(L[0]); s.shapes.title.text = 'MẪU 07 – TRÌNH CHIẾU VẬN HÀNH THỬ'
s.placeholders[1].text = 'Phông chữ, gạch đầu dòng, bảng, ảnh, hình vẽ, biểu đồ, ghi chú\nNgày 22/12/2026'
notes(s, 'Ghi chú trang 1: giới thiệu mục đích bộ tệp mẫu.')

# 2. Gạch đầu dòng nhiều cấp
s = prs.slides.add_slide(L[1]); s.shapes.title.text = 'Gạch đầu dòng nhiều cấp'
tf = s.placeholders[1].text_frame; tf.text = 'Cấp 1: Mục tiêu dự án chuyển đổi số'
for lv, t in [(1, 'Cấp 2: nâng cao hiệu quả quản lý'), (2, 'Cấp 3: kết nối, chia sẻ dữ liệu'), (3, 'Cấp 4: bảo đảm an toàn thông tin'),
              (4, 'Cấp 5: tiết kiệm chi phí'), (0, 'Cấp 1: Phạm vi triển khai'), (1, 'Cấp 2: 20 đơn vị trực thuộc'),
              (1, 'Cấp 2 dòng rất dài để kiểm tra xuống dòng và thụt lề treo của gạch đầu dòng khi chữ tràn sang dòng thứ hai'), (0, 'Cấp 1: Tiến độ')]:
    p = tf.add_paragraph(); p.text = t; p.level = lv
notes(s, 'Ghi chú: thử Tab / Shift+Tab đổi cấp.')

# 3. Nhiều phông chữ, cỡ, màu, định dạng
s = prs.slides.add_slide(L[5]); s.shapes.title.text = 'Phông chữ và định dạng ký tự'
tb = s.shapes.add_textbox(Cm(1.5), Cm(3.5), Cm(30), Cm(14)); tf = tb.text_frame; tf.word_wrap = True
for i, f in enumerate(FONTS):
    p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
    r = p.add_run(); r.text = f'{f} {14 + i * 2}pt – Tiếng Việt: Ăn quả nhớ kẻ trồng cây – ĐƯỜNG ĐI Ơ Ư Ỹ ỹ 0123 ©®™ € ±'
    r.font.name = f; r.font.size = Pt(14 + i * 2); r.font.bold = i % 2 == 0; r.font.italic = i % 3 == 0
    r.font.underline = i == 4; r.font.color.rgb = RGBColor(*[(0, 0, 0), (192, 0, 0), (0, 112, 192), (112, 48, 160)][i % 4])
    p.alignment = [PP_ALIGN.LEFT, PP_ALIGN.CENTER, PP_ALIGN.RIGHT, PP_ALIGN.JUSTIFY][i % 4]

# 4. Bảng dài nhiều chữ, mỗi cột một phông
s = prs.slides.add_slide(L[5]); s.shapes.title.text = 'Bảng nhiều hàng, nhiều phông'
rows, cols = 10, 5
t = s.shapes.add_table(rows, cols, Cm(1.5), Cm(3.3), Cm(30.8), Cm(14)).table
for j, (h, w) in enumerate(zip(['STT', 'Hạng mục', 'Mô tả', 'Số lượng', 'Thành tiền'], [2, 7, 12.8, 3.5, 5.5])):
    t.columns[j].width = Cm(w); t.cell(0, j).text = h
for i in range(1, rows):
    for j, v in enumerate([str(i), f'Hạng mục {i}', 'Mô tả kỹ thuật chi tiết, cấu hình, bảo hành ' * (1 + i % 2), str(i * 3), f'{i * 1234567:,}'.replace(',', '.')]):
        c = t.cell(i, j); c.text = v
        for p in c.text_frame.paragraphs:
            for r in p.runs: r.font.size = Pt(12); r.font.name = FONTS[j]
            if j >= 3: p.alignment = PP_ALIGN.RIGHT
t.cell(9, 0).merge(t.cell(9, 2)); t.cell(9, 0).text = 'TỔNG CỘNG (ô gộp)'

# 5. Ảnh và hình vẽ
s = prs.slides.add_slide(L[5]); s.shapes.title.text = 'Ảnh, hình vẽ, hộp chữ xoay'
s.shapes.add_picture(png(800, 500, (180, 210, 240), 'anh 1'), Cm(1.5), Cm(3.5), width=Cm(10))
s.shapes.add_picture(png(400, 400, (240, 220, 180), 'anh 2'), Cm(12.5), Cm(3.5), height=Cm(6))
for i, (shp, col) in enumerate([(MSO_SHAPE.ROUNDED_RECTANGLE, (68, 114, 196)), (MSO_SHAPE.OVAL, (237, 125, 49)), (MSO_SHAPE.RIGHT_ARROW, (112, 173, 71)),
                                (MSO_SHAPE.ISOSCELES_TRIANGLE, (255, 192, 0)), (MSO_SHAPE.STAR_5_POINT, (192, 0, 0)), (MSO_SHAPE.CHEVRON, (91, 155, 213))]):
    sh = s.shapes.add_shape(shp, Cm(1.5 + i * 5.2), Cm(11.5), Cm(4.6), Cm(3)); sh.fill.solid(); sh.fill.fore_color.rgb = RGBColor(*col)
    sh.text_frame.text = f'Hình {i + 1}'; sh.line.color.rgb = RGBColor(0, 0, 0)
tb = s.shapes.add_textbox(Cm(21), Cm(4), Cm(10), Cm(3)); tb.text_frame.text = 'Hộp chữ xoay 15°'; tb.rotation = 15
tb.text_frame.paragraphs[0].runs[0].font.size = Pt(24); tb.fill.solid(); tb.fill.fore_color.rgb = RGBColor(226, 239, 218)
ln = s.shapes.add_connector(1, Cm(21), Cm(9), Cm(31), Cm(10.5)); ln.line.width = Pt(3); ln.line.color.rgb = RGBColor(192, 0, 0)

# 6. Biểu đồ cột và tròn
s = prs.slides.add_slide(L[5]); s.shapes.title.text = 'Biểu đồ'
cd = CategoryChartData(); cd.categories = ['Q1', 'Q2', 'Q3', 'Q4']; cd.add_series('Kế hoạch', (120, 150, 170, 210)); cd.add_series('Thực hiện', (110, 160, 150, 220))
ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Cm(1.5), Cm(3.5), Cm(16), Cm(13), cd).chart; ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.BOTTOM
cd2 = CategoryChartData(); cd2.categories = ['Phần cứng', 'Phần mềm', 'Dịch vụ', 'Khác']; cd2.add_series('Cơ cấu', (45, 30, 20, 5))
ch2 = s.shapes.add_chart(XL_CHART_TYPE.PIE, Cm(18), Cm(3.5), Cm(14), Cm(13), cd2).chart; ch2.has_legend = True

# 7. Hai cột nội dung + chữ dài tự co
s = prs.slides.add_slide(L[3]); s.shapes.title.text = 'Hai nội dung so sánh'
s.placeholders[1].text = 'Phương án 1\nĐầu tư mới toàn bộ\nChi phí cao, chủ động'
s.placeholders[2].text = 'Phương án 2\nThuê dịch vụ\nChi phí thấp ban đầu, phụ thuộc nhà cung cấp, cần điều khoản bảo đảm chất lượng dịch vụ và an toàn dữ liệu'

# 8. Trang trống chỉ tiêu đề, nhiều đoạn chữ dài
s = prs.slides.add_slide(L[1]); s.shapes.title.text = 'Đoạn văn dài trong khung nội dung'
s.placeholders[1].text = ('Dự án chuyển đổi số được triển khai nhằm nâng cao hiệu quả quản lý, điều hành và cung cấp dịch vụ công trực tuyến '
                          'cho người dân, doanh nghiệp; bảo đảm kết nối, chia sẻ dữ liệu giữa các hệ thống thông tin. ') * 3
notes(s, 'Ghi chú dài: ' + 'nội dung thuyết trình chi tiết. ' * 20)

os.makedirs(out, exist_ok=True)
prs.save(os.path.join(out, '07-trinh-chieu.pptx')); print('ok', os.path.join(out, '07-trinh-chieu.pptx'))
