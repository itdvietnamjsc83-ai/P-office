# -*- coding: utf-8 -*-
"""Sổ mẫu 2: ảnh, biểu đồ Excel, chia cửa sổ, nhóm cột, ô TRUE/FALSE. Chạy: python3 make_xlsx2.py → sample2.xlsx"""
import io, os
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.chart import BarChart, Reference
from openpyxl.worksheet.views import Pane
from PIL import Image, ImageDraw

HERE = os.path.dirname(os.path.abspath(__file__))
wb = Workbook(); ws = wb.active; ws.title = 'Báo cáo'
ws.append(['Hạng mục', 'Q1', 'Q2', 'Q3', 'Q4', 'Xong'])
rows = [['Writer', 20, 45, 70, 95, True], ['Sheet', 15, 40, 65, 90, False], ['Slide', 10, 30, 55, 80, True], ['Center', 5, 20, 40, 60, False]]
for r in rows: ws.append(r)
ws.column_dimensions['A'].width = 18
ws.column_dimensions.group('B', 'C', outline_level=1)
img = Image.new('RGB', (240, 160), (15, 118, 110)); d = ImageDraw.Draw(img); d.rectangle([30, 30, 210, 130], fill=(255, 255, 255)); buf = io.BytesIO(); img.save(buf, 'PNG'); buf.seek(0)
pic = XLImage(buf); pic.anchor = 'H2'; ws.add_image(pic)
ch = BarChart(); ch.title = 'Tiến độ'; ch.add_data(Reference(ws, min_col=2, min_row=1, max_col=5, max_row=5), titles_from_data=True); ch.set_categories(Reference(ws, min_col=1, min_row=2, max_row=5))
ws.add_chart(ch, 'A8')
# chia cửa sổ tại C3 (hàng 2, cột 2): xSplit/ySplit tính bằng 1/20 pt kể cả tiêu đề (40px, 24px) → px*15
ws.sheet_view.pane = Pane(xSplit=(40 + 18 * 7 + 64) * 15, ySplit=(24 + 20 * 2) * 15, topLeftCell='C3', activePane='bottomRight', state='split')
ws.sheet_view.selection[0].pane = 'bottomRight'
ws2 = wb.create_sheet('Ghi chú'); ws2['A1'] = 'Trang thứ hai'
wb.save(os.path.join(HERE, 'sample2.xlsx'))
print('ok sample2.xlsx')
