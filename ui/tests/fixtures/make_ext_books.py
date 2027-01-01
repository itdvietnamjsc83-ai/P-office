"""Hai sổ để thử liên kết giữa các tệp: sổ đơn giá (nguồn) và sổ dự toán (đích)."""
import sys
from openpyxl import Workbook
a = Workbook(); s = a.active; s.title = 'Bang gia'
for i, v in enumerate((100, 200, 300, 400), 1): s['A%d' % i] = 'Vat tu %d' % i; s['B%d' % i] = v
s['C1'] = '=B1*2'; a.save(sys.argv[1])
b = Workbook(); b.active.title = 'Du toan'; b.active['A1'] = 5; b.save(sys.argv[2])
