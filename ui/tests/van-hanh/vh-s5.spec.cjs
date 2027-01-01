const kb = require('./lib/kb.cjs'), ks = require('./lib/kbs.cjs');
const D = '/tmp/kb/d/', S = 'td[data-a]', PY = 'import openpyxl,sys,json,zipfile,re\n', J = JSON.stringify;
const N = (x) => +(x || '').replace(/[.\s₫đ%]/g, '').replace(',', '.');
module.exports = kb({
  s01: async (t) => {
    const { page, H } = t, s = ks(t); await t.go('sheet'); await page.keyboard.press('Shift+F11');
    await s.rows('A', 1, [['1.234.567,89'], ['12,5%'], ['24/12/2026'], ['01/02/2026'], ['8:30'], ['1.234,5']]);
    await s.rows('C', 1, [['=A1*1'], ['=A2*8'], ['=YEAR(A3)*10000+MONTH(A3)*100+DAY(A3)'], ['=MONTH(A4)'], ['=A5*48+0,5'], ['=A6*2']]);
    const v = []; for (let i = 1; i <= 6; i++) v.push(await s.see('C' + i)); t.ok(N(v[0]) === 1234567.89 && v[1] === '100,00%' && N(v[2]) === 20261224 && N(v[3]) === 2 &&  N(v[5]) === 2469, 'Nhập kiểu VN', v);
    await s.rows('E', 1, [['1.250,5;24/12/2026;15,5%'], ['2.000;01/02/2026;7%'], ['0,75;31/01/2026;100%'], ['1.234.567,89;05/06/2025;0,25%']]);
    await s.go('E1:E4'); await t.tab('Dữ liệu'); await t.btn('Văn bản thành cột'); await page.waitForSelector('.ttc-prev'); await s.ok();
    const g = []; for (const r of [1, 2, 3, 4]) { const o = []; for (const c of 'EFG') o.push(await s.see(c + r)); g.push(o.join('|')); } t.note(g);
    await s.rows('I', 1, [['=E1+E2+E3+E4'], ['=DATEDIF(F2;F1;"d")'], ['=MONTH(F2)*100+DAY(F2)'], ['=G1+G2+G3+G4'], ['=NETWORKDAYS(F2;F1)'], ['=TEXT(EDATE(F3;1);"dd/mm/yyyy")'], ['=VALUE("1.250,5")+VALUE("15,5%")'], ['=TEXT(E4;"#.##0,00")'], ['=TEXT(F2;"dd/mm/yyyy")'], ['=DATEVALUE("01/02/2026")-F2'], ['=VALUE("24/12/2026")-F1']]);
    const w = []; for (let i = 1; i <= 11; i++) w.push(await s.see('I' + i)); t.note(w);
    t.ok(Math.abs(N(w[0]) - 1237819.14) < 0.02 && N(w[1]) === 326 && N(w[2]) === 201, 'Tách cột ra số, ngày', w.slice(0, 3)); t.ok(w[4] === '234' && w[5] === '28/02/2026' && Math.abs(N(w[6]) - 1250.655) < 0.01 && w[7] === '1.234.567,89' && w[8] === '01/02/2026' && /^(0|00.01.1900)$/.test(w[9]) && /^(0|00.01.1900)$/.test(w[10]), 'NETWORKDAYS, EDATE, TEXT, VALUE ngày', w);
    await s.rows('K', 1, [['-1000000'], ['250000,5'], ['300000'], ['-50000'], ['420000'], ['390000,25']]);
    await s.rows('L', 1, [['=IRR(K1:K6)'], ['=NPV(0,085;K2:K6)+K1'], ['=PMT(12%/12;24;-1234567,89)'], ['=PMT(8,5%/12;360;500000000;0;1)'], ['=FV(1%;12;-100)'], ['=XNPV(0,1;K1:K6;M1:M6)'], ['=RATE(24;-50000;1000000)']]);
    await s.rows('M', 1, [['01/01/2026'], ['01/03/2026'], ['30/06/2026'], ['01/01/2027'], ['01/02/2027'], ['24/12/2027']]);
    const f = await t.save('/tmp/kb/s01.xlsx'); const r = JSON.parse(t.py(PY + `import datetime as d
s=[x for x in openpyxl.load_workbook(sys.argv[1],data_only=True) if x['K1'].value==-1000000][0]
c=[s['K%d'%i].value for i in range(1,7)]
f=lambda r:sum(v/(1+r)**i for i,v in enumerate(c))
lo,hi=-.5,1
for _ in range(200):
  m=(lo+hi)/2
  if f(m)>0: lo=m
  else: hi=m
def pmt(r,n,pv,t=0): return -pv*r/(1-(1+r)**-n)/(1+r*t)
ds=[s['M%d'%i].value for i in range(1,7)]
x=sum(v/1.1**((e-ds[0]).days/365) for v,e in zip(c,ds))
lo2,hi2=0,1
g=lambda r:50000*(1-(1+r)**-24)/r-1000000
a,b=1e-9,1
for _ in range(200):
  m=(a+b)/2
  if g(m)>0:a=m
  else:b=m
E=[lo,f(.085),pmt(.01,24,-1234567.89),pmt(.085/12,360,5e8,1),100*(1.01**12-1)/.01,x,a]
G=[s['L%d'%i].value for i in range(1,8)]
print(json.dumps([[abs(p-q)/max(1,abs(q)) for p,q in zip(G,E)],G,E,[[str(s[k+str(i)].value) for k in 'EFG'] for i in range(1,5)],[s['F1'].number_format,s['G1'].number_format]]))`, f)); t.note(r); t.ok(r[0].every((x) => x < 1e-8), 'Hàm tài chính sai số < 1e-8', r[0]); t.ok(r[3][1][1].startsWith('2026-02-01'), 'Tệp lưu ngày 01/02 đúng', r[3]);
    const lo = s.lo(f); const q = JSON.parse(t.py(PY + `k=lambda p:[x for x in openpyxl.load_workbook(p,data_only=True) if x['K1'].value==-1000000][0]
a,b=k(sys.argv[1]),k(sys.argv[2]);bad=[]
for row in a.iter_rows():
  for c in row:
    v,w=c.value,b[c.coordinate].value
    if v is None and w is None: continue
    if isinstance(v,(int,float)) and isinstance(w,(int,float)):
      if abs(v-w)>1e-8*max(1,abs(v)): bad.append([c.coordinate,v,w])
    elif c.coordinate!='I8' and v!=w: bad.append([c.coordinate,str(v),str(w)])
print(json.dumps(bad))`, f, lo)); t.ok(!q.length, 'LibreOffice tính lại như nhau', q); await t.shot('');
  },
  s02: async (t) => {
    t.page.setDefaultTimeout(60000); const { page, H } = t, s = ks(t);
    t.py(PY + `import random
random.seed(5);b=openpyxl.Workbook();s=b.active;s.title='Dữ liệu';s.append(['Đơn vị','Mã','SL','Ghi chú','Đơn giá','Thành tiền']);U=['Sở Y tế','Sở Tài chính','Sở Xây dựng','Sở Nội vụ','Sở Công Thương','UBND quận 1','UBND quận 3','Văn phòng']
rows=[[random.choice(U),'M%05d'%i,random.randint(1,50),'ẩn',random.randint(1,900)*1000] for i in range(10000)];rows.sort(key=lambda r:U.index(r[0]))
for i,r in enumerate(rows): s.append(r+[f'=C{i+2}*E{i+2}'])
s.append(['Cộng',None,'=SUBTOTAL(9,C2:C10001)',None,None,'=SUBTOTAL(9,F2:F10001)']);s.column_dimensions['D'].hidden=True
s['H1']='Ghi chú chung';s.merge_cells('H1:J3');s.merge_cells('H5:J6')
b.save('/tmp/kb/d/s02.xlsx')`); await t.open(D + 's02.xlsx', S, 900);
    const TP = '.dlg[aria-label="Tổng phụ"]'; await s.go('A1:F10001'); await t.tab('Dữ liệu'); let t0 = Date.now(); await t.btn('Tổng phụ'); await page.waitForSelector(TP); await page.selectOption(`${TP} select[aria-label="Tại mỗi thay đổi trong"]`, { label: 'Đơn vị' }); for (const l of await page.locator(`${TP} [aria-label="Thêm tổng phụ vào"] label`).all()) { const on = ['Thành tiền', 'SL'].includes((await l.textContent()).trim()), b = l.locator('input'); if ((await b.isChecked()) !== on) await b.click(); } await page.click(`${TP} button:text-is("Đồng ý")`); await page.waitForTimeout(600); t.note(['tổng phụ ms', Date.now() - t0 - 600]);
    await page.locator(H + ' .cells th.corner .ol-lvl').nth(1).click(); await page.waitForTimeout(400); await t.shot('-m2'); await page.keyboard.press('Control+Home'); const vis = await page.$$eval(H + ' .cells tbody tr', (x) => x.slice(0, 14).map((r) => r.innerText.replace(/\s+/g, ' ').slice(0, 60))); t.note(vis);
    // lọc 3 đơn vị khi đang thu gọn mức 2, chép trực tiếp
    const last = 10011, U3 = ['Sở Y tế', 'Sở Nội vụ', 'Văn phòng']; await page.locator(H + ' .cells th.corner .ol-lvl').last().click(); await page.waitForTimeout(300); await s.go('A1:F' + last); await t.tab('Dữ liệu'); await t.btn('Lọc'); await page.waitForTimeout(300); await s.go('A1'); await page.keyboard.press('Alt+ArrowDown'); await page.waitForSelector('.flt-pop'); await t.shot('-loc'); const ck = (x) => page.locator('.flt-pop .flt-list label').filter({ hasText: x.startsWith('(') ? x : new RegExp('^\\s*' + x + '\\s*$') }).first().locator('input'); await ck('(Chọn tất cả)').uncheck(); for (const u of U3) { await ck(u).check(); await ck('Tổng ' + u).check(); } await page.click('.flt-pop button.primary'); await page.waitForTimeout(500);
    const E = JSON.parse(t.py(PY + `s=openpyxl.load_workbook(sys.argv[1]).active;d={}
for r in s.iter_rows(min_row=2,max_row=10001,values_only=True):
  x=d.setdefault(r[0],[0,0,0]);x[0]+=1;x[1]+=r[2];x[2]+=r[2]*r[4]
print(json.dumps(d))`, D + 's02.xlsx')); const n3 = U3.reduce((a, u) => a + E[u][0], 0), sl3 = U3.reduce((a, u) => a + E[u][1], 0), tt3 = U3.reduce((a, u) => a + E[u][2], 0); t.note([n3, sl3, tt3]);
    await s.put('L1', '=SUBTOTAL(9;F2:F10011)'); await s.put('M1', '=SUBTOTAL(109;C2:C10011)'); await s.put('N1', '=L1&""'); const E3v = +(await s.txt('N1')); t.ok(Math.abs(E3v - tt3) < 1 && N(await s.txt('M1')) === sl3, 'SUBTOTAL chỉ cộng hàng hiện', [await s.txt('L1'), await s.txt('M1'), E3v]);
    const cnt = async (name, addN) => { const f = await t.save('/tmp/kb/s02.xlsx'); return JSON.parse(t.py(PY + `s=openpyxl.load_workbook(sys.argv[1],data_only=True)[sys.argv[2]];R=[r for r in s.iter_rows(max_col=8,values_only=True) if any(x is not None for x in r)]
print(json.dumps([len(R),sorted(set(str(r[0]) for r in R[1:])),sum(r[2] for r in R[1:] if r[0] and not str(r[0]).startswith('Tổng') and isinstance(r[2],(int,float))),R[:2],R[-1],[str(m) for m in s.merged_cells.ranges]]))`, f, name)); };
    await s.go('A1:F' + last); await page.keyboard.press('Control+c'); await page.keyboard.press('Shift+F11'); await page.waitForTimeout(300); await s.go('A1'); let t1 = Date.now(); await page.keyboard.press('Control+v'); await page.waitForTimeout(600); t.note(['dán ms', Date.now() - t1 - 600]); const nm = (await s.sheets()).find((x) => x !== 'Dữ liệu'); const r1 = await cnt(nm); t.note(r1); t.ok(r1[1].every((x) => U3.some((u) => x.includes(u))) && r1[2] === sl3 && r1[0] === n3 + 1 + 3, 'Ctrl+C khi đang lọc: chỉ hàng hiện', r1.slice(0, 3));
    // Đi tới đặc biệt › Chỉ ô đang hiện: bỏ cả cột ẩn; dán đặc biệt Giá trị + Nhân + Bỏ qua ô trống + Chuyển vị
    await s.sheet('Dữ liệu'); await page.locator(H + ' .cells th.corner .ol-lvl').nth(1).click(); await page.waitForTimeout(300); await s.go('A1:F' + last); await t.tab('Trang đầu'); await page.keyboard.press('Control+g'); await page.locator('.dlg button:has-text("Đặc biệt")').click(); await page.locator('.dlg label').filter({ hasText: 'Chỉ ô đang hiện' }).locator('input').check(); await s.ok(); t.note(await t.toast()); t.note(await page.evaluate(() => document.activeElement.className + document.activeElement.tagName)); await page.keyboard.press('Control+c'); t.note(await t.toast()); await page.waitForTimeout(200); await page.keyboard.press('Shift+F11'); await page.waitForTimeout(300); await s.rows('A', 1, [['1,1', '1,1', '1,1', '1,1'], ['1,1', '1,1', '1,1', '1,1'], ['1,1', '1,1', '1,1', '1,1'], ['1,1', '1,1', '1,1', '1,1'], ['1,1', '1,1', '1,1', '1,1']]);
    await s.go('A1'); await page.keyboard.press('Control+Alt+v'); await page.waitForSelector('.dlg[aria-label="Dán đặc biệt"]'); for (const [x, k] of [['Giá trị', 0], ['Nhân', 0], ['Bỏ qua ô trống', 0], ['Chuyển', 0]]) await page.locator('.dlg label').filter({ hasText: x }).nth(k).locator('input').check(); await t.shot('-ps'); await s.ok(); await page.waitForTimeout(300); const g = []; for (let r = 1; r <= 6; r++) { const o = []; for (const c of 'ABCDEF') o.push(await s.see(c + r)); g.push(o); } t.note(g); await t.shot('-dan');
    t.ok(!g.flat().includes('ẩn') && Math.abs(N(g[2][1]) - E['Sở Y tế'][1] * 1.1) < 0.2 && g[1][1] === '1,1', 'Dán chuyển vị + nhân 1,1 + giữ ô trống', g);
    // điều kiện lọc mới
    await s.sheet('Dữ liệu'); await s.go('C1'); await page.keyboard.press('Alt+ArrowDown'); await page.selectOption('.flt-pop select', '>='); await page.fill('.flt-pop input[aria-label="Giá trị điều kiện"]', '49'); await page.click('.flt-pop button.primary'); await page.waitForTimeout(400); await page.locator(H + ' .cells th.corner .ol-lvl').last().click(); await page.waitForTimeout(300); t.note(await page.$$eval(H + ' .cells tbody tr', (x) => x.slice(0, 6).map((r) => r.innerText.replace(/\s+/g, ' ').slice(0, 60))));
  },
  s04: async (t) => {
    const { page, H } = t, s = ks(t); await t.open(D + 'mh4.xlsx', S, 700);
    const npv = -1000 + [...Array(10)].reduce((a, _, i) => a + 180 * 1.05 ** i / 1.1 ** (i + 1), 0); const near = (x, y, e = 0.006) => Math.abs(N(x) - y) < e;
    const v = [await s.see('B1'), await s.see('B2'), await s.see('B3'), await s.see('B4')]; t.ok(near(v[0], npv, 0.01) && near(v[1], npv + 1, 0.01) && N(v[2]) === 1001, 'Tên phạm vi sổ/trang tính đúng', [v, npv]);
    await s.sheet('Kết quả'); t.ok(near(await s.see('B3'), npv * 2, 0.02) && N(await s.see('B2')) === 1000, 'Tên riêng của trang', [await s.see('B3'), await s.see('B2')]);
    // sửa giả định → dây chuyền qua tên riêng
    await s.sheet('Giả định'); await s.put('B3', '0'); await s.sheet('Tổng hợp'); const n0 = -1000 + [...Array(10)].reduce((a, _, i) => a + 180 / 1.1 ** (i + 1), 0); t.ok(near(await s.see('B1'), n0, 0.01), 'Đổi ô qua tên phạm vi trang: tính lại', [await s.see('B1'), n0]);
    // vòng
    await s.put('A10', '=B10+1'); await s.put('B10', '=C10*2'); await s.put('C10', "=A10+'Kết quả'!B2"); const ts = await t.toast(); t.ok(/C10|A10/.test(ts) && /vòng/.test(ts), 'Báo tham chiếu vòng có địa chỉ', ts); t.note([await s.see('A10'), await s.see('B10')]); await t.tab('Công thức'); await t.btn('Kiểm tra lỗi').catch((e) => t.note(String(e).slice(0, 80))); await page.waitForTimeout(300); t.note((await page.locator('.dlg').innerText().catch(() => 'không hộp thoại')).slice(0, 300)); await t.shot('-loi'); await page.keyboard.press('Escape');
    await s.put('C10', '5'); t.ok(await s.see('A10') === '11', 'Sửa hết vòng', await s.see('A10'));
    // goal seek khác trang: ô đổi nằm trang Giả định; Excel yêu cầu cùng trang → lập ô ở Giả định
    await s.sheet('Giả định'); await s.put('A6', "='Kết quả'!B1"); await s.go('A6'); await t.tab('Dữ liệu'); await t.btn('Phân tích What-If'); await t.item('Tìm mục tiêu'); const g = '.dlg[aria-label="Tìm mục tiêu"]', st = '.dlg[aria-label="Trạng thái tìm mục tiêu"]'; await page.waitForSelector(g); await page.fill(`${g} input[aria-label="Tới giá trị"]`, '0'); await page.fill(`${g} input[aria-label="Bằng cách đổi ô"]`, 'B1'); await page.click(`${g} button:text-is("OK")`); await page.waitForSelector(st); t.note(await page.textContent(st)); await page.locator(`${st} button.primary`).click(); await page.waitForTimeout(200);
    const f = await t.save('/tmp/kb/s04.xlsx'); const r = JSON.parse(t.py(PY + `b=openpyxl.load_workbook(sys.argv[1],data_only=True);w=openpyxl.load_workbook(sys.argv[1]);x=b['Giả định']['B1'].value
lo,hi=0,1
F=lambda r:-1000+sum(180/(1+r)**i for i in range(1,11))
for _ in range(200):
  m=(lo+hi)/2
  if F(m)>0:lo=m
  else:hi=m
print(json.dumps([x,lo,b['Kết quả']['B1'].value,b['Tổng hợp']['B4'].value,list(w.defined_names.keys()),[[s.title,{k:v.attr_text for k,v in s.defined_names.items()}] for s in w]]))`, f)); t.note(r); t.ok(Math.abs(r[0] - r[1]) < 1e-6 && Math.abs(r[2]) < 1e-6, 'Goal Seek sai số < 1e-6', r.slice(0, 3)); t.ok(J(r[5]).includes('He_so') && r[4].length === 2, 'Lưu giữ phạm vi tên', r.slice(4)); const lo = s.lo(f); t.note(t.py(PY + `b=openpyxl.load_workbook(sys.argv[1],data_only=True);print([[c.coordinate,c.value] for s in b for r in s.iter_rows() for c in r if isinstance(c.value,str) and c.value.startswith('#')][:5], b['Tổng hợp']['B2'].value, b['Kết quả']['B3'].value)`, lo));
    // đổi tên trang có tên riêng, xóa trang
    await s.sheet('Kết quả'); await page.locator(`${H} .sheet-tabs button`).filter({ hasText: 'Kết quả' }).first().dblclick(); await page.waitForTimeout(200); await page.keyboard.press('Control+a'); await page.keyboard.type('KQ mới'); await page.keyboard.press('Enter'); await page.waitForTimeout(300); await s.sheet('Tổng hợp'); t.ok(N(await s.see('B2')) === 1 , 'Đổi tên trang: tên riêng theo', [await s.see('B2'), await s.raw('B2')]);
    await t.tab('Công thức'); await t.btn('Quản lý tên'); await page.waitForSelector('.nm-table'); t.note((await page.innerText('.nm-table')).replace(/\s+/g, ' ')); t.note(await page.$$eval('.nm-table input', (x) => x.map((e) => e.value))); await t.shot('-ten'); await page.keyboard.press('Escape');
    // truy vết + hiện công thức
    await s.go('B1'); await t.tab('Công thức'); await t.btn('Truy vết ô tham chiếu'); await page.waitForTimeout(200); await t.shot('-tv'); t.ok(await page.locator(H + ' .trace-svg .far').count() === 1, 'Truy vết sang trang khác có biểu tượng'); await page.locator(H + ' .trace-svg .ico').click(); await page.waitForTimeout(300); t.ok((await page.locator(H + ' .sheet-tabs button.on, ' + H + ' .sheet-tabs button.active').first().textContent()).includes('KQ'), 'Bấm biểu tượng sang ô nguồn'); await t.btn('Truy vết ô phụ thuộc'); t.note(await t.toast()); await t.shot('-tv2'); await s.sheet('Tổng hợp'); const w = () => page.$$eval(H + ' .cells col, ' + H + ' .cells thead th', (x) => x.slice(0, 8).map((e) => Math.round(e.getBoundingClientRect().width)).join()); const w0 = await w(); await t.btn('Hiện công thức'); await page.waitForTimeout(200); const w1 = await w(); await t.shot('-ct'); await t.btn('Hiện công thức'); await page.waitForTimeout(200); t.ok(await w() === w0 && w1 !== w0, 'Tắt Hiện công thức về đúng độ rộng', [w0, w1, await w()]);
  },
});
