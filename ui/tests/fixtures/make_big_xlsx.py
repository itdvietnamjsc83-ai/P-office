"""Sổ Excel lớn để vận hành thử Sheet (S31, 17/12/2026): 4 trang tính, ~5.000 hàng giao dịch trong Bảng Excel (tblGD)
có cột tính toán dùng tham chiếu có cấu trúc, tên vùng, VLOOKUP/INDEX-MATCH theo cả cột, SUMIFS/COUNTIFS/AVERAGEIFS theo
ngày, TEXT, EOMONTH, ROUND, SUBTOTAL, SUMPRODUCT; định dạng số/ngày/phần trăm, gộp ô, cố định ngăn, lọc, xác thực dữ liệu,
định dạng có điều kiện, nhận xét, siêu liên kết, nhóm hàng, thiết lập trang, biểu đồ.

Chạy: python3 make_big_xlsx.py <out.xlsx>
Sinh kèm <out>.expect.json: chữ HIỂN THỊ mong đợi (định dạng Việt Nam như Excel tiếng Việt) của các ô mẫu, tính bằng Python
từ chính dữ liệu sinh ra (độc lập với P.Office) + giá trị sau khi sửa đơn giá; và kiểm chéo bằng LibreOffice (tính lại công thức)
nếu có soffice.
"""
import json, random, sys, os, subprocess, tempfile, shutil, datetime as dt
from decimal import Decimal, ROUND_HALF_UP
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.comments import Comment
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.chart import BarChart, Reference

OUT = sys.argv[1] if len(sys.argv) > 1 else '/tmp/bigx/big.xlsx'
N_SP, N_GD = 200, 5000
GROUPS = ['Phần cứng', 'Phần mềm', 'Dịch vụ', 'Mạng', 'Bảo mật']
WORDS = ['Máy chủ', 'Gói', 'Bản quyền', 'Thiết bị', 'Dịch vụ', 'Giải pháp', 'Bộ', 'Mô-đun']
ADJ = ['lưu trữ', 'tường lửa', 'văn phòng', 'giám sát', 'sao lưu', 'chuyển mạch', 'định danh', 'phân tích', 'hội nghị', 'quản trị']
rnd = random.Random(20261217)

def r0(x):  # làm tròn kiểu Excel (nửa lên, xa số 0)
    return int(Decimal(x).quantize(Decimal(1), rounding=ROUND_HALF_UP))
def rk(x, k):  # ROUND(x, -k)
    q = Decimal(10) ** k
    return int((Decimal(x) / q).quantize(Decimal(1), rounding=ROUND_HALF_UP) * q)
def f_int(v):  # #,##0 theo vi-VN
    v = r0(v); s = f'{abs(v):,}'.replace(',', '.')
    return ('-' if v < 0 else '') + s
def f_pct1(v):
    d = Decimal(str(v * 100)).quantize(Decimal('0.1'), rounding=ROUND_HALF_UP)
    return f'{d}'.replace('.', ',') + '%'
def f_pct0(v):
    return f'{r0(v * 100)}%'
def f_date(d):
    return d.strftime('%d/%m/%Y')
def f_month(d):
    return d.strftime('%m/%Y')

# ---------- dữ liệu ----------
sp = []
for i in range(N_SP):
    g = GROUPS[i % len(GROUPS)]
    name = f'{rnd.choice(WORDS)} {rnd.choice(ADJ)} {i + 1:03d}'
    price = rnd.choice([1, 2, 3, 5, 8, 12, 15, 25, 40, 60, 75]) * 1_000_000 + rnd.randrange(0, 1000) * 1000
    day = dt.date(2020, 1, 1) + dt.timedelta(days=rnd.randrange(0, 2000))
    sp.append({'ma': f'SP{i + 1:03d}', 'ten': name, 'nhom': g, 'gia': price, 'ngay': day, 'ban': 'Có' if rnd.random() < 0.85 else 'Không'})
gd = []
for i in range(N_GD):
    d = dt.date(2026, 1, 1) + dt.timedelta(days=rnd.randrange(0, 365))
    p = rnd.randrange(N_SP)
    gd.append({'ngay': d, 'sp': p, 'sl': rnd.randrange(1, 31)})
CK = 0.05

def compute(prices):
    rows = []
    for g in gd:
        s = sp[g['sp']]; gia = prices[g['sp']]
        tt = g['sl'] * gia
        ck = tt * CK if tt >= 20_000_000 else 0
        thu = rk(tt - ck, 3)
        rows.append({'ten': s['ten'], 'nhom': s['nhom'], 'gia': gia, 'tt': tt, 'ck': ck, 'thu': thu, 'thang': f_month(g['ngay'])})
    summ = {}
    for grp in GROUPS:
        idx = [k for k, g in enumerate(gd) if sp[g['sp']]['nhom'] == grp]
        n = len(idx); sl = sum(gd[k]['sl'] for k in idx); dtu = sum(rows[k]['tt'] for k in idx); thu = sum(rows[k]['thu'] for k in idx)
        summ[grp] = {'n': n, 'sl': sl, 'dt': dtu, 'thu': thu, 'tb': dtu / n if n else 0}
    tot = {k: sum(v[k] for v in summ.values()) for k in ['n', 'sl', 'dt', 'thu']}
    month = {}
    for m in range(1, 13):
        for grp in GROUPS:
            month[(m, grp)] = sum(rows[k]['tt'] for k, g in enumerate(gd) if g['ngay'].month == m and sp[g['sp']]['nhom'] == grp)
    return rows, summ, tot, month

prices0 = [s['gia'] for s in sp]
rows, summ, tot, month = compute(prices0)

# ---------- sổ ----------
wb = Workbook()
thin = Side(style='thin', color='999999')
hdr_fill = PatternFill('solid', fgColor='1F4E79'); hdr_font = Font(bold=True, color='FFFFFF')

ws = wb.active; ws.title = 'Danh mục'
ws.append(['Mã SP', 'Tên sản phẩm', 'Nhóm', 'Đơn giá', 'Ngày ra mắt', 'Còn bán'])
for c in ws[1]: c.fill = hdr_fill; c.font = hdr_font; c.alignment = Alignment(horizontal='center')
for s in sp:
    ws.append([s['ma'], s['ten'], s['nhom'], s['gia'], s['ngay'], s['ban']])
for r in range(2, N_SP + 2):
    ws.cell(r, 4).number_format = '#,##0'; ws.cell(r, 5).number_format = 'dd/mm/yyyy'
ws.column_dimensions['A'].width = 9; ws.column_dimensions['B'].width = 30; ws.column_dimensions['C'].width = 13; ws.column_dimensions['D'].width = 14; ws.column_dimensions['E'].width = 12
ws.freeze_panes = 'A2'
ws.auto_filter.ref = f'A1:F{N_SP + 1}'
dv = DataValidation(type='list', formula1='"' + ','.join(GROUPS) + '"', allow_blank=False); dv.add(f'C2:C{N_SP + 1}'); ws.add_data_validation(dv)
ws.conditional_formatting.add(f'D2:D{N_SP + 1}', CellIsRule(operator='greaterThan', formula=['50000000'], fill=PatternFill('solid', bgColor='FFC7CE'), font=Font(color='9C0006')))
ws['A1'].comment = Comment('Mã sản phẩm dùng để tra cứu ở trang Giao dịch', 'P.Office')

wg = wb.create_sheet('Giao dịch')
cols = ['Ngày', 'Mã SP', 'Tên SP', 'Nhóm', 'SL', 'Đơn giá', 'Thành tiền', 'Chiết khấu', 'Thực thu', 'Tháng']
wg.append(cols)
for k, g in enumerate(gd):
    r = k + 2
    wg.append([g['ngay'], sp[g['sp']]['ma'],
               '=VLOOKUP(tblGD[[#This Row],[Mã SP]],DanhMuc,2,FALSE)',
               f"=INDEX('Danh mục'!$C$2:$C${N_SP + 1},MATCH(B{r},'Danh mục'!$A$2:$A${N_SP + 1},0))",
               g['sl'],
               f"=VLOOKUP(B{r},'Danh mục'!$A:$D,4,FALSE)",
               '=tblGD[[#This Row],[SL]]*tblGD[[#This Row],[Đơn giá]]',
               f'=IF(G{r}>=20000000,G{r}*TyLeCK,0)',
               f'=ROUND(G{r}-H{r},-3)',
               f'=TEXT(A{r},"mm/yyyy")'])
    wg.cell(r, 1).number_format = 'dd/mm/yyyy'
    for c in (6, 7, 8, 9): wg.cell(r, c).number_format = '#,##0'
t = Table(displayName='tblGD', ref=f'A1:J{N_GD + 1}')
t.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True)
wg.add_table(t)
for col, w in zip('ABCDEFGHIJ', [11, 8, 30, 12, 6, 13, 15, 13, 15, 9]): wg.column_dimensions[col].width = w
wg.freeze_panes = 'A2'
wg.conditional_formatting.add(f'G2:G{N_GD + 1}', CellIsRule(operator='greaterThan', formula=['500000000'], font=Font(bold=True, color='C00000')))
wg.conditional_formatting.add(f'E2:E{N_GD + 1}', ColorScaleRule(start_type='min', start_color='FFFFFF', end_type='max', end_color='63BE7B'))

wt = wb.create_sheet('Tổng hợp')
wt['A1'] = 'BÁO CÁO TỔNG HỢP GIAO DỊCH NĂM 2026'; wt.merge_cells('A1:G1')
wt['A1'].font = Font(bold=True, size=16, color='1F4E79'); wt['A1'].alignment = Alignment(horizontal='center')
wt['A3'] = 'Tỷ lệ chiết khấu'; wt['B3'] = CK; wt['B3'].number_format = '0%'
wt['D3'] = 'Xem chi tiết giao dịch'; wt['D3'].hyperlink = "#'Giao dịch'!A1"; wt['D3'].font = Font(color='0563C1', underline='single')
heads = ['Nhóm', 'Số giao dịch', 'Tổng SL', 'Doanh thu', 'Thực thu', 'Tỷ trọng', 'TB mỗi GD']
for j, h in enumerate(heads): c = wt.cell(5, j + 1, h); c.font = Font(bold=True); c.fill = PatternFill('solid', fgColor='DDEBF7'); c.border = Border(bottom=thin)
for k, grp in enumerate(GROUPS):
    r = 6 + k
    wt.cell(r, 1, grp)
    wt.cell(r, 2, f'=COUNTIFS(tblGD[Nhóm],A{r})')
    wt.cell(r, 3, f'=SUMIFS(tblGD[SL],tblGD[Nhóm],A{r})')
    wt.cell(r, 4, f'=SUMIFS(tblGD[Thành tiền],tblGD[Nhóm],A{r})')
    wt.cell(r, 5, f'=SUMIFS(tblGD[Thực thu],tblGD[Nhóm],A{r})')
    wt.cell(r, 6, f'=D{r}/$D$11')
    wt.cell(r, 7, f'=AVERAGEIFS(tblGD[Thành tiền],tblGD[Nhóm],A{r})')
r = 11
wt.cell(r, 1, 'Tổng cộng').font = Font(bold=True)
for j, col in enumerate('BCDE'): wt.cell(r, j + 2, f'=SUM({col}6:{col}10)').font = Font(bold=True)
wt.cell(r, 6, '=SUM(F6:F10)'); wt.cell(r, 7, '=D11/B11')
for rr in range(6, 12):
    for c in (2, 3, 4, 5, 7): wt.cell(rr, c).number_format = '#,##0'
    wt.cell(rr, 6).number_format = '0.0%'
wt['A13'] = 'Kiểm tra SUMPRODUCT'; wt['D13'] = '=SUMPRODUCT(tblGD[SL],tblGD[Đơn giá])'; wt['D13'].number_format = '#,##0'
wt['A14'] = 'Giao dịch lớn nhất'; wt['D14'] = '=MAX(tblGD[Thành tiền])'; wt['D14'].number_format = '#,##0'
wt['A15'] = 'Tổng theo lọc (SUBTOTAL)'; wt['D15'] = '=SUBTOTAL(109,tblGD[Thành tiền])'; wt['D15'].number_format = '#,##0'
wt['A16'] = 'Số sản phẩm còn bán'; wt['D16'] = "=COUNTIF('Danh mục'!F2:F201,\"Có\")"
wt.column_dimensions['A'].width = 26
for col in 'BCDEFG': wt.column_dimensions[col].width = 16
for rr in range(6, 11): wt.row_dimensions[rr].outlineLevel = 1
wt.page_setup.orientation = 'landscape'; wt.page_setup.fitToWidth = 1; wt.page_setup.fitToHeight = 0; wt.sheet_properties.pageSetUpPr.fitToPage = True
wt.print_title_rows = '5:5'
ch = BarChart(); ch.title = 'Doanh thu theo nhóm'; ch.add_data(Reference(wt, min_col=4, min_row=5, max_row=10), titles_from_data=True); ch.set_categories(Reference(wt, min_col=1, min_row=6, max_row=10))
wt.add_chart(ch, 'I3')

wm = wb.create_sheet('Theo tháng')
wm['A1'] = 'Tháng'
for j, grp in enumerate(GROUPS): wm.cell(1, j + 2, grp)
wm.cell(1, len(GROUPS) + 2, 'Cộng')
for c in wm[1]: c.font = Font(bold=True)
for m in range(1, 13):
    rr = m + 1
    wm.cell(rr, 1, dt.date(2026, m, 1)).number_format = 'mm/yyyy'
    for j in range(len(GROUPS)):
        col = chr(ord('B') + j)
        wm.cell(rr, j + 2, f'=SUMIFS(tblGD[Thành tiền],tblGD[Nhóm],{col}$1,tblGD[Ngày],">="&$A{rr},tblGD[Ngày],"<="&EOMONTH($A{rr},0))').number_format = '#,##0'
    wm.cell(rr, len(GROUPS) + 2, f'=SUM(B{rr}:F{rr})').number_format = '#,##0'
wm.cell(14, 1, 'Cộng').font = Font(bold=True)
for j in range(len(GROUPS) + 1):
    col = chr(ord('B') + j); wm.cell(14, j + 2, f'=SUM({col}2:{col}13)').number_format = '#,##0'
wm.column_dimensions['A'].width = 10
for j in range(len(GROUPS) + 1): wm.column_dimensions[chr(ord('B') + j)].width = 16
wm.freeze_panes = 'B2'

wb.defined_names['DanhMuc'] = DefinedName('DanhMuc', attr_text=f"'Danh mục'!$A$2:$D${N_SP + 1}")
wb.defined_names['TyLeCK'] = DefinedName('TyLeCK', attr_text="'Tổng hợp'!$B$3")
wb.active = 2  # mở ở trang Tổng hợp
os.makedirs(os.path.dirname(os.path.abspath(OUT)), exist_ok=True)
wb.save(OUT)

# ---------- chữ hiển thị mong đợi ----------
def exp_for(rows, summ, tot, month):
    e = {'Danh mục': {}, 'Giao dịch': {}, 'Tổng hợp': {}, 'Theo tháng': {}}
    for k in [0, 1, 2, 99, 199]:
        r = k + 2; s = sp[k]
        e['Danh mục'][f'A{r}'] = s['ma']; e['Danh mục'][f'B{r}'] = s['ten']; e['Danh mục'][f'D{r}'] = f_int(s['gia']); e['Danh mục'][f'E{r}'] = f_date(s['ngay'])
    for k in [0, 1, 2, 3, 4, 999, 2499, 4998, 4999]:
        r = k + 2; g = gd[k]; x = rows[k]
        d = e['Giao dịch']
        d[f'A{r}'] = f_date(g['ngay']); d[f'B{r}'] = sp[g['sp']]['ma']; d[f'C{r}'] = x['ten']; d[f'D{r}'] = x['nhom']; d[f'E{r}'] = str(g['sl'])
        d[f'F{r}'] = f_int(x['gia']); d[f'G{r}'] = f_int(x['tt']); d[f'H{r}'] = f_int(x['ck']); d[f'I{r}'] = f_int(x['thu']); d[f'J{r}'] = x['thang']
    d = e['Tổng hợp']
    d['A1'] = 'BÁO CÁO TỔNG HỢP GIAO DỊCH NĂM 2026'; d['B3'] = f_pct0(CK)
    for k, grp in enumerate(GROUPS):
        r = 6 + k; v = summ[grp]
        d[f'A{r}'] = grp; d[f'B{r}'] = f_int(v['n']); d[f'C{r}'] = f_int(v['sl']); d[f'D{r}'] = f_int(v['dt']); d[f'E{r}'] = f_int(v['thu'])
        d[f'F{r}'] = f_pct1(v['dt'] / tot['dt']); d[f'G{r}'] = f_int(v['tb'])
    d['B11'] = f_int(tot['n']); d['C11'] = f_int(tot['sl']); d['D11'] = f_int(tot['dt']); d['E11'] = f_int(tot['thu']); d['F11'] = f_pct1(1.0); d['G11'] = f_int(tot['dt'] / tot['n'])
    d['D13'] = f_int(sum(gd[k]['sl'] * rows[k]['gia'] for k in range(N_GD))); d['D14'] = f_int(max(x['tt'] for x in rows)); d['D15'] = f_int(tot['dt'])
    d['D16'] = str(sum(1 for s in sp if s['ban'] == 'Có'))
    d = e['Theo tháng']
    for m in range(1, 13):
        r = m + 1; d[f'A{r}'] = f'{m:02d}/2026'
        for j, grp in enumerate(GROUPS): d[f'{chr(ord("B") + j)}{r}'] = f_int(month[(m, grp)])
        d[f'G{r}'] = f_int(sum(month[(m, g)] for g in GROUPS))
    for j, grp in enumerate(GROUPS): d[f'{chr(ord("B") + j)}14'] = f_int(sum(month[(m, grp)] for m in range(1, 13)))
    d['G14'] = f_int(tot['dt'])
    return e

expect = {'n_sp': N_SP, 'n_gd': N_GD, 'groups': GROUPS, 'cells': exp_for(rows, summ, tot, month)}
# sau khi sửa đơn giá SP001 (Danh mục!D2) → giá mới
new_price = 99_000_000
p2 = list(prices0); p2[0] = new_price
rows2, summ2, tot2, month2 = compute(p2)
e2 = exp_for(rows2, summ2, tot2, month2)
expect['edit'] = {'addr': 'D2', 'value': new_price, 'group': sp[0]['nhom'], 'cells': {'Tổng hợp': e2['Tổng hợp'], 'Theo tháng': e2['Theo tháng']},
                  'first_row_sp001': next(k + 2 for k, g in enumerate(gd) if g['sp'] == 0)}
expect['edit']['gd_row'] = {f'F{expect["edit"]["first_row_sp001"]}': f_int(new_price),
                            f'G{expect["edit"]["first_row_sp001"]}': f_int(new_price * gd[expect['edit']['first_row_sp001'] - 2]['sl'])}
# đếm theo nhóm (lọc)
expect['filter'] = {g: sum(1 for x in gd if sp[x['sp']]['nhom'] == g) for g in GROUPS}
expect['filter_sum'] = {g: f_int(summ[g]['dt']) for g in GROUPS}
# Thay thế "Gói" → "Bộ gói" ở tên sản phẩm (Danh mục) → cột Tên SP (VLOOKUP) ở Giao dịch đổi theo
gk = next(k for k, g in enumerate(gd) if 'Gói' in sp[g['sp']]['ten'])
expect['replace'] = {'find': 'Gói', 'repl': 'Bộ gói', 'count': sum(1 for s in sp if 'Gói' in s['ten']), 'gd_addr': f'C{gk + 2}', 'gd_text': sp[gd[gk]['sp']]['ten'].replace('Gói', 'Bộ gói')}
# sắp xếp Danh mục theo Đơn giá giảm dần
top = max(range(N_SP), key=lambda k: (sp[k]['gia'], -k))
expect['sort'] = {'A2': sp[top]['ma'], 'D2': f_int(sp[top]['gia'])}
# thêm một giao dịch ở hàng ngay dưới bảng → bảng tự giãn, cột tính toán tự điền
expect['append'] = {'row': N_GD + 2, 'sp': 'SP002', 'sl': 3, 'G': f_int(3 * sp[1]['gia']), 'C': sp[1]['ten'], 'n_total': f_int(N_GD + 1)}
json.dump(expect, open(os.path.splitext(OUT)[0] + '.expect.json', 'w'), ensure_ascii=False, indent=1)

# ---------- kiểm chéo bằng LibreOffice (tính lại toàn bộ công thức) ----------
if shutil.which('soffice') and '--no-lo' not in sys.argv:
    tmp = tempfile.mkdtemp()
    subprocess.run(['soffice', '-env:UserInstallation=file:///tmp/lo-bigx-profile', '--headless', '--convert-to', 'xlsx:Calc MS Excel 2007 XML', '--outdir', tmp, OUT], capture_output=True, timeout=600)
    lo = load_workbook(os.path.join(tmp, os.path.basename(OUT)), data_only=True)
    bad = []
    def chk(sheet, addr, want):
        got = lo[sheet][addr].value
        if isinstance(want, float) or isinstance(got, float):
            if got is None or abs(float(got) - float(want)) > 1e-6 * max(1, abs(float(want))): bad.append((sheet, addr, want, got))
        elif got != want: bad.append((sheet, addr, want, got))
    for k in range(0, N_GD, 97):
        r = k + 2; x = rows[k]
        chk('Giao dịch', f'C{r}', x['ten']); chk('Giao dịch', f'D{r}', x['nhom']); chk('Giao dịch', f'F{r}', x['gia']); chk('Giao dịch', f'G{r}', x['tt'])
        chk('Giao dịch', f'H{r}', x['ck']); chk('Giao dịch', f'I{r}', x['thu']); chk('Giao dịch', f'J{r}', x['thang'])
    for k, grp in enumerate(GROUPS):
        r = 6 + k; v = summ[grp]
        chk('Tổng hợp', f'B{r}', v['n']); chk('Tổng hợp', f'C{r}', v['sl']); chk('Tổng hợp', f'D{r}', v['dt']); chk('Tổng hợp', f'E{r}', v['thu']); chk('Tổng hợp', f'G{r}', v['tb'])
    for m in range(1, 13):
        for j, grp in enumerate(GROUPS): chk('Theo tháng', f'{chr(ord("B") + j)}{m + 1}', month[(m, grp)])
    shutil.rmtree(tmp, ignore_errors=True)
    print('LibreOffice kiểm chéo:', 'khớp' if not bad else f'{len(bad)} ô lệch: {bad[:6]}')
print('Đã ghi', OUT)
