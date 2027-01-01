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

def xlsx_formulas():
    """Sổ nhiều công thức liên kết chéo (~125.000 công thức): Dữ liệu 20.000 hàng; Tính 20.000 hàng × 6 công thức
    (tham chiếu trang khác, nhân, cộng dồn nối chuỗi 20.000 ô, VLOOKUP chính xác, IF, SUMIF trên 20.000 hàng); Tổng hợp 50 hàng."""
    wb = Workbook(); d = wb.active; d.title = 'Dữ liệu'
    N = 20000
    d.append(['Mã', 'SL', 'Đơn giá', 'Nhóm'])
    for r in range(2, N + 2):
        d.append([f'SP{r:05d}', random.randint(1, 50), random.randint(1000, 99000), f'N{random.randint(1, 50):02d}'])
    t = wb.create_sheet('Tính')
    t.append(['Mã', 'Thành tiền', 'Cộng dồn', 'Đơn giá tra', 'Xếp loại', 'Tổng nhóm'])
    for r in range(2, N + 2):
        t.append([f"='Dữ liệu'!A{r}", f"='Dữ liệu'!B{r}*'Dữ liệu'!C{r}", f'=C{r-1}+B{r}' if r > 2 else f'=B{r}',
                  f"=VLOOKUP(A{r},'Dữ liệu'!$A$2:$C${N+1},3,FALSE)", f'=IF(B{r}>2000000,"Lớn","Nhỏ")',
                  f"=SUMIF('Dữ liệu'!$D$2:$D${N+1},'Dữ liệu'!D{r},'Dữ liệu'!$B$2:$B${N+1})"])
    s = wb.create_sheet('Tổng hợp')
    s.append(['Nhóm', 'Số dòng', 'Tổng SL', 'Tổng tiền'])
    for g in range(1, 51):
        r = g + 1
        s.append([f'N{g:02d}', f"=COUNTIF('Dữ liệu'!$D$2:$D${N+1},A{r})", f"=SUMIF('Dữ liệu'!$D$2:$D${N+1},A{r},'Dữ liệu'!$B$2:$B${N+1})", f"=SUMPRODUCT(('Dữ liệu'!$D$2:$D${N+1}=A{r})*'Tính'!$B$2:$B${N+1})"])
    s.append(['Cộng', '=SUM(B2:B51)', '=SUM(C2:C51)', f"=SUM('Tính'!B2:B{N+1})"])
    wb.save(os.path.join(HERE, 'perf_cong_thuc.xlsx'))

if __name__ == '__main__':
    xlsx_formulas(); print('✓ perf_cong_thuc.xlsx')
    xlsx_100k(); print('✓ perf_100k_o.xlsx')
    mc.d07_long(100, 'perf_100_trang.docx'); print('✓ perf_100_trang.docx')
    mc.p06_4x3_many(100, 'perf_100_slide.pptx'); print('✓ perf_100_slide.pptx')
