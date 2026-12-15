# -*- coding: utf-8 -*-
"""Sinh tệp đo hiệu năng (Mục 9): bảng tính 100.000 ô, văn bản 100 trang, bài 100 trang chiếu.
Không đưa vào kho (tests/fixtures/perf/*.xlsx|docx|pptx trong .gitignore); perf.spec.cjs tự sinh khi thiếu.
Chạy: python3 -I make_perf.py"""
import os, sys, random
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, '..', 'compat'))
import make_compat as mc  # noqa: E402
from openpyxl import Workbook  # noqa: E402

mc.OUT = HERE
random.seed(9)

def xlsx_100k():
    """1.000 hàng × 100 cột = 100.000 ô: 1 cột chữ, 89 cột số, 10 cột công thức."""
    wb = Workbook(); ws = wb.active; ws.title = 'Dữ liệu'
    ws.append(['Mã'] + [f'C{c}' for c in range(2, 91)] + [f'F{c}' for c in range(91, 101)])
    for r in range(2, 1002):
        row = [f'D{r:04d}'] + [random.randint(1, 9999) for _ in range(89)]
        row += [f'=SUM(B{r}:CL{r})', f'=AVERAGE(B{r}:CL{r})', f'=MAX(B{r}:CL{r})', f'=MIN(B{r}:CL{r})', f'=B{r}*2+C{r}', f'=IF(CM{r}>450000,"Cao","Thấp")', f'=COUNTIF(B{r}:CL{r},">5000")', f'=ROUND(CN{r},1)', f'=CM{r}/CO{r}', f'=CM{r}-CP{r}']
        ws.append(row)
    wb.save(os.path.join(HERE, 'perf_100k_o.xlsx'))

if __name__ == '__main__':
    xlsx_100k(); print('✓ perf_100k_o.xlsx')
    mc.d07_long(100, 'perf_100_trang.docx'); print('✓ perf_100_trang.docx')
    mc.p06_4x3_many(100, 'perf_100_slide.pptx'); print('✓ perf_100_slide.pptx')
