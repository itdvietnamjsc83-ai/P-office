"""Sổ Excel nặng để kiểm thử hiệu năng Sheet (góp ý 18/12/2026: trang định mức ít công thức mà mở mất 10 giây rồi treo).
Mô phỏng sổ dự toán thật: hàng chục nghìn tên vùng hỏng (#REF!, liên kết sổ ngoài), độ rộng cột đặt tới cột 16.147,
ẩn mọi cột sau vùng dữ liệu, công thức IF/AND lồng 5 tầng, SUMIFS/COUNTIFS/VLOOKUP/INDEX-MATCH/SUMPRODUCT theo cả cột,
tham chiếu chéo trang. Ghi kèm <tệp>.expect.json: giá trị mong đợi tính bằng Python.
Dùng: python3 make_heavy_xlsx.py out.xlsx"""
import json, random, sys
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName

out = sys.argv[1]
rnd = random.Random(7)
wb = Workbook()
E = {}

# ---- Dữ liệu: 6.000 dòng, 4 cột công thức mỗi dòng
d = wb.active; d.title = 'Dữ liệu'
d.append(['Mã', 'Nhóm', 'Số lượng', 'Đơn giá', 'Thành tiền', 'Thuế', 'Sau thuế', 'Xếp loại'])
N = 6000
rows = []
for i in range(N):
    r = i + 2
    g = 'N' + str(i % 40 + 1)
    q = rnd.randint(1, 50); p = rnd.randint(1, 900) * 1000
    rows.append((g, q, p))
    d.append([f'M{i+1:05d}', g, q, p, f'=C{r}*D{r}', f'=ROUND(E{r}*IF(B{r}="N1",0.05,0.1),0)',
              f'=E{r}+F{r}', f'=IF(G{r}>20000000,"A",IF(G{r}>5000000,"B",IF(G{r}>1000000,"C","D")))'])

def tax(g, e): return round(e * (0.05 if g == 'N1' else 0.1))

# ---- Định mức: 300 dòng, mỗi dòng 6 công thức IF/AND lồng 5 tầng như sổ thật
m = wb.create_sheet('Định mức')
thr = [10, 20, 40, 80, 160]
m['M3'] = 'Ngưỡng'
for k, v in enumerate(thr): m.cell(3, 14 + k, v)   # N3..R3
def nest(x, r, res):
    cols = ['N', 'O', 'P', 'Q', 'R']
    f = f'IF({x}{r}<=$N$3,{res("N", r)},'
    for a, b in zip(cols, cols[1:]):
        f += f'IF(AND({x}{r}>${a}$3,{x}{r}<=${b}$3),{res(b, r)},'
    f += res('S', r) + ')' * 5
    return '=' + f
def pick(x, vals):
    for k, t in enumerate(thr):
        if x <= t: return vals[k]
    return vals[5]
ME = {}
for i in range(300):
    r = 5 + i
    m.cell(r, 1, i + 1); m.cell(r, 2, f'Hạng mục {i+1}')
    dv = rnd.randint(1, 200); ev = rnd.randint(1, 200)
    m.cell(r, 4, dv); m.cell(r, 5, ev)
    vals = [rnd.randint(1, 99) for _ in range(6)]
    for k, v in enumerate(vals): m.cell(r, 14 + k, v)   # N..S
    m.cell(r, 6, nest('D', r, lambda c, rr: f'${c}{rr}'))
    m.cell(r, 7, nest('E', r, lambda c, rr: f'${c}{rr}'))
    m.cell(r, 8, nest('D', r, lambda c, rr: f'${c}$3' if c != 'S' else '$R$3*2'))
    m.cell(r, 9, f'=F{r}*G{r}/100+H{r}')
    m.cell(r, 10, f"=SUMIFS('Dữ liệu'!$E:$E,'Dữ liệu'!$B:$B,\"N{i % 40 + 1}\")/1000000")
    m.cell(r, 11, f'=ROUND(I{r}*J{r},2)')
    f_ = pick(dv, vals); g_ = pick(ev, vals); h_ = pick(dv, thr + [thr[-1] * 2])
    i_ = f_ * g_ / 100 + h_
    ME[r] = (f_, g_, h_, i_, vals, dv)
# độ rộng cột đặt tới cột 16.147 như tệp thật (bản sao trang cũ)
for c in list(range(1, 22)) + list(range(16100, 16148)):
    m.column_dimensions[get_column_letter(c)].width = 12 + c % 7

# ---- Tổng hợp: 40 nhóm × tra cứu theo cả cột
t = wb.create_sheet('Tổng hợp')
t.append(['Nhóm', 'Tổng thành tiền', 'Số dòng', 'Mã đầu', 'Đơn giá mã đầu', 'Tích có điều kiện', 'Lớn nhất'])
for k in range(40):
    r = k + 2; g = f'N{k+1}'
    t.append([g, f"=SUMIFS('Dữ liệu'!E:E,'Dữ liệu'!B:B,A{r})", f"=COUNTIFS('Dữ liệu'!B:B,A{r})",
              f"=INDEX('Dữ liệu'!A:A,MATCH(A{r},'Dữ liệu'!B:B,0))", f"=VLOOKUP(D{r},'Dữ liệu'!A:D,4,FALSE)",
              f"=SUMPRODUCT(('Dữ liệu'!B2:B{N+1}=A{r})*('Dữ liệu'!C2:C{N+1}>25)*'Dữ liệu'!E2:E{N+1})",
              f"=MAXIFS('Dữ liệu'!G:G,'Dữ liệu'!B:B,A{r})"])
TE = {}
for k in range(40):
    g = f'N{k+1}'
    idx = [i for i, x in enumerate(rows) if x[0] == g]
    TE[g] = dict(sum=sum(rows[i][1] * rows[i][2] for i in idx), cnt=len(idx), first=f'M{idx[0]+1:05d}', price=rows[idx[0]][2],
                 prod=sum(rows[i][1] * rows[i][2] for i in idx if rows[i][1] > 25),
                 mx=max(rows[i][1] * rows[i][2] + tax(g, rows[i][1] * rows[i][2]) for i in idx))

# ---- Ẩn cột: ẩn mọi cột sau vùng dữ liệu (W:XFD) như nhiều sổ dự toán
h = wb.create_sheet('Ẩn cột')
for r in range(1, 31):
    for c in range(1, 23): h.cell(r, c, f'=ROW()*{c}' if c > 1 else r)
cd = h.column_dimensions['W']; cd.min = 23; cd.max = 16384; cd.hidden = True

# ---- 30.000 tên vùng: phần lớn hỏng (#REF!) hoặc trỏ sổ ngoài – kiểu tệp sao chép qua nhiều đời
for k in range(30000):
    nm = f'\\{k:05d}' if k % 3 else f'_ten{k}'
    v = '#REF!' if k % 2 else (f"'[{k % 300 + 1}]PNT-QUOT-#3'!#REF!" if k % 5 else f"'Dữ liệu'!$C$2:$C${N+1}")
    wb.defined_names[nm] = DefinedName(nm, attr_text=v)
wb.defined_names['NguongDau'] = DefinedName('NguongDau', attr_text="'Định mức'!$N$3")

wb.save(out)
r = 5
E['dm'] = {f'F{r}': ME[r][0], f'G{r}': ME[r][1], f'H{r}': ME[r][2], f'I{r}': ME[r][3]}
E['dm_rows'] = {str(k): {'vals': v[4], 'd': v[5]} for k, v in list(ME.items())[:50]}
E['thr'] = thr
E['th'] = TE
E['n'] = N
E['rows0'] = rows[:3]
json.dump(E, open(out.replace('.xlsx', '.expect.json'), 'w'), ensure_ascii=False)
