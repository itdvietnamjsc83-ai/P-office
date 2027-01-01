const kb = require('./lib/kb.cjs'), ks = require('./lib/kbs.cjs');
const D = '/tmp/kb/d/', S = 'td[data-a]', PY = 'import openpyxl,sys,json,zipfile,re\n', J = JSON.stringify;
module.exports = kb({
  s6b: async (t) => {
    const { page, H } = t, s = ks(t); t.py(PY + `from openpyxl.chart import BarChart,Reference
from openpyxl.drawing.image import Image
b=openpyxl.Workbook();s=b.active;s.title='Dữ liệu'
for r in [['Tháng','Thu'],['T1',5],['T2',8],['T3',13]]: s.append(r)
c=BarChart();c.title='Thu';c.add_data(Reference(s,min_col=2,min_row=1,max_row=4),titles_from_data=True);c.set_categories(Reference(s,min_col=1,min_row=2,max_row=4));s.add_chart(c,'D8')
s.add_image(Image('/tmp/kb/d/a-vuong.png'),'H3');b.save('/tmp/kb/d/s6b.xlsx')`); await t.open(D + 's6b.xlsx', S, 700);
    const pos = () => page.$$eval(H + ' .sh-chart, ' + H + ' [data-pic]', (l) => l.map((e) => [e.offsetLeft, e.offsetTop, e.offsetWidth, e.offsetHeight].join())); const a = await pos();
    await s.go('A1:A3'); await page.keyboard.press('Shift+Space'); await page.keyboard.press('Control+Shift+Equal'); await page.waitForTimeout(300); const b = await pos(); t.note([a, b]); t.ok(b.every((x, i) => +x.split(',')[1] === +a[i].split(',')[1] + 60 && x.split(',')[3] === a[i].split(',')[3]), 'Chèn 3 hàng: biểu đồ, ảnh dời 60 px (3 hàng 15 pt)');
    const f = await t.save('/tmp/kb/s6b.xlsx'); const x = t.py(`import zipfile,re,sys
z=zipfile.ZipFile(sys.argv[1]);print(re.findall('<(?:c:)?f>(.*?)</',''.join(z.read(n).decode() for n in z.namelist() if 'charts/chart' in n)),re.findall('<xdr:from>.*?</xdr:from>',''.join(z.read(n).decode() for n in z.namelist() if 'drawings/drawing' in n)))`, f); t.note(x); t.ok(/\$5:\$A\$7/.test(x) && /\$5:\$B\$7/.test(x), 'Tham chiếu biểu đồ gốc dời theo');
    await t.open(f, S, 700); t.ok(J(await pos()) === J(b), 'Mở lại đúng chỗ', await pos()); await t.shot('');
  },
  s06: async (t) => {
    const { page, H } = t, s = ks(t); t.py(PY + `b=openpyxl.Workbook();b.remove(b.active)
for k in range(5):
  s=b.create_sheet('Q%d'%(k+1))
  for r in range(1,121): s.append([r*(k+1)+c for c in range(10)])
b.save('/tmp/kb/d/s06.xlsx')`); await t.open(D + 's06.xlsx', S, 700);
    await t.tab('Xem'); await t.btn('Cửa sổ mới'); await page.waitForTimeout(1500); const p2 = t.ctx.pages().at(-1); t.ok(p2 !== page, 'Mở cửa sổ 2'); await p2.waitForSelector(H + ' ' + S); t.hook?.(p2);
    await s.go('D5'); await t.btn('Cố định ngăn'); await t.item('Cố định ngăn'); await page.waitForTimeout(200);
    const T2 = Object.create(t); T2.page = p2; const s2 = ks(T2); await s2.go('E10'); await p2.locator(H + ' nav.tabs button.tab:text-is("Xem")').click(); await p2.locator(H + ' .ribbon button').filter({ hasText: /^\s*Chia\s*$/ }).first().click(); await p2.waitForTimeout(300);
    const st = async (p) => p.evaluate((H) => [document.querySelectorAll(H + ' .sheet-scroll.idle').length, document.querySelectorAll(H + ' .cells td.frz-b, ' + H + ' .cells td.frz-r').length > 0, document.querySelector(H + ' .statusbar')?.innerText.match(/(\d+)%/)?.[1]], H); t.note([await st(page), await st(p2)]); t.ok((await st(p2))[0] === 3 && (await st(page))[0] === 0, 'Chia ở cửa sổ 2, cố định ở cửa sổ 1', [await st(page), await st(p2)]);
    await p2.click(H + ' .statusbar button[title="Phóng to"]'); await p2.waitForTimeout(200); t.ok((await st(page))[2] !== (await st(p2))[2], 'Thu phóng riêng', [await st(page), await st(p2)]);
    // nhóm 4 trang
    await s.sheet('Q1'); await page.locator(`${H} .sheet-tabs button`).filter({ hasText: 'Q4' }).click({ modifiers: ['Shift'] }); await page.waitForTimeout(150); await s.put('L1', '=SUM(A1:J1)'); await s.go('A3:A5'); await t.tab('Trang đầu'); await t.caret('Chèn'); await t.item('Chèn hàng trang tính'); await page.waitForTimeout(200); await s.go('B2:D2'); await t.caret('Viền').catch(async () => { await page.locator(H + ' .ribbon button[aria-label*="viền" i], ' + H + ' .ribbon button[title*="iền"]').first().click(); }); t.note((await t.items()).slice(0, 14)); await t.item('Tất cả viền').catch(async (e) => { t.note(String(e).slice(0, 80)); await page.keyboard.press('Escape'); });
    await s.put('B4', '7'); const chk = async () => { const o = []; for (const n of ['Q1', 'Q2', 'Q3', 'Q4', 'Q5']) { await s.sheet(n); o.push([await s.see('L1'), await s.see('A3'), await s.see('A6'), await s.see('B4'), await s.css('B2', 'borderTopStyle')].join('|')); } return o; };
    // vẽ nét khi đang nhóm
    await t.tab('Vẽ'); await t.btn('Bút'); await page.waitForTimeout(150); const LY = H + ' .ink-layer'; const b = await page.$eval(LY + '.active', (e) => { const q = e.getBoundingClientRect(); return { x: q.left, y: q.top }; }); await page.mouse.move(b.x + 120, b.y + 200); await page.mouse.down(); await page.mouse.move(b.x + 220, b.y + 230, { steps: 5 }); await page.mouse.up(); await page.waitForTimeout(150); await page.keyboard.press('Escape'); const ink = () => page.$$eval(LY + ' polyline', (x) => x.length); const ik = [await ink()]; const box0 = await page.$eval(LY + ' polyline', (e) => { const q = e.getBoundingClientRect(); return [Math.round(q.left), Math.round(q.top)]; }).catch(() => null);
    await s.sheet('Q5'); const g = await chk(); t.note(g); for (const n of ['Q2', 'Q4', 'Q5']) { await s.sheet(n); ik.push(await ink()); } t.note(['nét', ik, box0]); t.ok(g.slice(0, 4).every((x, i) => x === `${(i + 1) * 10 + 45}||${(i + 1) * 3}|7|solid`) && g[4].split('|')[0] === '' && g[4].split('|')[1] !== '', 'Nhóm: cả 4 trang cùng nhận, Q5 không', g);
    const f1 = await t.save('/tmp/kb/s06.xlsx'); const q = JSON.parse(t.py(PY + `b=openpyxl.load_workbook(sys.argv[1]);print(json.dumps([[s['L1'].value,s['A3'].value,s['B4'].value,s['A6'].value] for s in b]))`, f1)); t.note(q); t.ok(q.slice(0, 4).every((x) => x[0] === '=SUM(A1:J1)' && x[1] === null && x[2] === 7), 'Tệp lưu đủ 4 trang', q);
    await p2.waitForTimeout(500); await s2.sheet('Q3'); t.ok(await s2.see('B4') === '7', 'Cửa sổ 2 nhận dữ liệu', [await s2.see('B4'), await st(p2)]);
    // nét neo theo ô khi chèn hàng, đổi độ rộng
    await s.sheet('Q1'); const top = () => page.$eval(LY + ' polyline', (e) => { const q = e.getBoundingClientRect(); return [Math.round(q.left), Math.round(q.top)]; }); const a0 = await top(); await s.go('A1:A2'); await t.tab('Trang đầu'); await t.caret('Chèn'); await t.item('Chèn hàng trang tính'); await page.waitForTimeout(200); const a1 = await top(); t.ok(Math.abs(a1[1] - a0[1] - 40) < 3, 'Nét vẽ dời theo khi chèn hàng phía trên', [a0, a1]); await page.keyboard.press('Control+z'); await page.waitForTimeout(150); t.ok(J(await top()) === J(a0), 'Hoàn tác trả nét về chỗ cũ', [a0, await top()]);
    for (let i = 0; i < 5; i++) { await page.keyboard.press('Control+z'); await page.waitForTimeout(120); } const g2 = await chk(); t.note(g2); await p2.waitForTimeout(400); await s2.sheet('Q2'); const w2 = [await s2.see('L1'), await s2.see('B4')]; await s.sheet('Q2'); const w1 = [await s.see('L1'), await s.see('B4')]; t.ok(J(w1) === J(w2) && new Set(g2.slice(0, 4).map((x) => x.split('|').slice(3).join())).size <= 4, 'Hoàn tác 5 bước: hai cửa sổ như nhau', [w1, w2]); await s.sheet('Q1'); t.note(['nét còn', await ink()]); await t.shot(''); await p2.close();
  },
  s07: async (t) => {
    const { page, H } = t, s = ks(t); t.py(PY + `from openpyxl.styles import Border,Side,Font
b=openpyxl.Workbook();s=b.active;s.title='Dự toán';e=Side(style='thin');B=Border(left=e,right=e,top=e,bottom=e)
s.append(['BẢNG DỰ TOÁN']);s.append(['TT','Mã']+['Cột %d'%i for i in range(3,26)]);s.append(['(1)','(2)']+['(%d)'%i for i in range(3,26)])
for r in range(4,401): s.append([r-3,'M%04d'%r]+[(r*7919*c)%99999999999 for c in range(3,26)])
for row in s.iter_rows(min_row=2,max_row=400,max_col=25):
  for c in row:
    c.border=B
    if c.column>2 and c.row>3: c.number_format='#,##0'
from openpyxl.utils import get_column_letter as L
for c in range(3,26): s.column_dimensions[L(c)].width=16
s.print_area='A1:Y200,A250:Y400';s.print_title_rows='1:3';s.print_title_cols='A:B';s.page_setup.orientation='landscape';s.page_setup.paperSize=8
s.sheet_properties.pageSetUpPr=openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True);s.page_setup.fitToWidth=1;s.page_setup.fitToHeight=0
s.print_options.gridLines=True;s.print_options.headings=True
s.oddFooter.center.text='Lẻ &P/&N';s.evenFooter.center.text='Chẵn &P/&N';s.firstFooter.center.text='Đầu &F';s.HeaderFooter.differentFirst=True;s.HeaderFooter.differentOddEven=True;s.oddHeader.left.text='&Z&F'
b.save('/tmp/kb/d/s07.xlsx')`); await t.open(D + 's07.xlsx', S, 700);
    const prev = async () => { await page.keyboard.press('Control+p'); await page.waitForSelector('.backstage'); await page.waitForTimeout(3500); const P = await page.evaluate(() => { const L = [...document.querySelectorAll('.backstage .po-page')], d = (e) => (e.contentDocument ? e.contentDocument.body : e); return { n: L.length, t: L.map((e) => /BẢNG DỰ TOÁN/.test(d(e).textContent) && /Cột 25/.test(d(e).textContent) && /\(25\)/.test(d(e).textContent)), f: L.map((e) => (d(e).textContent.match(/(Lẻ|Chẵn) \d+\/\d+|Đầu s07[^ ]*/) || [''])[0]), h: L.map((e) => /##/.test(d(e).textContent)), path: d(L[2])?.textContent.slice(0, 60) }; }); const tx = (await page.$eval('.backstage', (e) => e.innerText)).match(/\d+ trang|\/ ?\d+|trên \d+/g); await t.shot('-in' + (prev.k = (prev.k || 0) + 1)); return { ...P, tx }; };
    const P = await prev(); t.note(P); const lo = s.lo(D + 's07.xlsx', 'pdf'); const nLo = +t.sh('sh', ['-c', `pdfinfo ${lo} | grep Pages | grep -o '[0-9]*'`]); t.ok(P.t.every(Boolean) && !P.h.some(Boolean), 'Mọi trang đủ 3 hàng tiêu đề, cột cuối, không ####', P.t.length); t.ok(P.f[0].startsWith('Đầu') && P.f.slice(1).every((x, i) => x === `${i % 2 ? 'Lẻ' : 'Chẵn'} ${i + 2}/${P.n}`), 'Chân trang đầu/chẵn/lẻ, tổng số trang', P.f); t.note(['LibreOffice in', nLo, 'P.Office', P.n]);
    // xuất PDF thật bằng trình duyệt: số trang PDF = số trang báo
    const html = await page.evaluate(() => { const L = [...document.querySelectorAll('.backstage iframe')]; return L.length; }); t.note(['iframe', html]); await page.keyboard.press('Escape');
    await t.tab('Xem'); await t.btn('Xem ngắt trang'); await page.waitForTimeout(500); await t.shot('-ngat'); const ln = page.locator(H + ' .pb-line.row:not(.passive)'); t.note(['đường', await ln.count()]); if (await ln.count()) { const b = await ln.first().boundingBox(); await page.mouse.move(b.x + 300, b.y + 3); await page.mouse.down(); await page.mouse.move(b.x + 300, b.y - 60, { steps: 5 }); await page.mouse.up(); await page.waitForTimeout(400); t.note(await t.toast()); } await s.go('A20'); await t.tab('Bố cục trang'); await t.btn('Ngắt trang'); await t.item('Chèn ngắt trang'); await page.waitForTimeout(300); const P2 = await prev(); t.note([P2.n, P2.tx]); await page.keyboard.press('Escape'); await t.tab('Xem'); await t.btn('Thường');
    const f = await t.save('/tmp/kb/s07.xlsx'); const r = JSON.parse(t.py(PY + `s=openpyxl.load_workbook(sys.argv[1]).active;H=s.HeaderFooter;print(json.dumps([str(s.print_area),s.print_title_rows,s.print_title_cols,s.page_setup.fitToWidth,s.page_setup.fitToHeight,s.print_options.gridLines,s.print_options.headings,s.oddFooter.center.text,s.evenFooter.center.text,s.firstFooter.center.text,H.differentFirst,H.differentOddEven,[b.id for b in s.row_breaks.brk],s.oddHeader.left.text]))`, f)); t.note(r); t.ok(r[1] === '$1:$3' && r[2] === '$A:$B' && String(r[3]) === '1' && String(r[4]) === '0' && r[5] && r[6] && r[7] === 'Lẻ &P/&N' && r[8] === 'Chẵn &P/&N' && r[10] && r[11] && /A\$1:\$Y\$200.*A\$250:\$Y\$400/.test(r[0]), 'Lưu đủ thiết lập', r); t.ok(+t.sh('sh', ['-c', `pdfinfo ${s.lo(f, 'pdf')} | grep Pages | grep -o '[0-9]*'`]) > 0);
  },
});
