const kb = require('./lib/kb.cjs'), P = require('./lib/kbp.cjs');
const D = '/tmp/kb/d/', O = '/tmp/kb/out/';
const cellAt = (p, t, id, r, c) => t.page.locator(`${p.ST} [data-sh="${id}"] tr`).nth(r).locator('td').nth(c);
const grid = (t, p, id) => t.page.$$eval(`${p.ST} [data-sh="${id}"] tr`, (l) => l.map((r) => [...r.cells].map((c) => c.innerText.trim() + (c.colSpan > 1 ? '<' + c.colSpan : '') + (c.rowSpan > 1 ? '^' + c.rowSpan : '')).join('|')));
const SP = `
import sys,json
from pptx import Presentation
o=[]
for s in Presentation(sys.argv[1]).slides:
    for h in s.shapes:
        if h.has_table: o.append(['|'.join(c.text+('<%d'%c.span_width if c.is_merge_origin and c.span_width>1 else '')+('^%d'%c.span_height if c.is_merge_origin and c.span_height>1 else '') for c in r.cells if not c.is_spanned) for r in h.table.rows])
print(json.dumps(o))`;
module.exports = kb({
  '046': async (t) => {
    const { page, H } = t, p = P(t); await t.go('slide'); await t.caret('Trang mới', 'Tiêu đề và nội dung'); await page.waitForTimeout(80); await p.type('title', 'Số liệu'); await p.esc();
    await t.tab('Chèn'); await t.caret('Bảng', 'Bảng 4 × 4').catch(async () => { t.note(await t.items()); throw 1; }); await page.waitForTimeout(100); const tb = (await p.sh()).at(-1).id;
    const V = [['Hạng mục có tên rất dài để thử xuống dòng trong ô', 'Quý I', 'Quý II', 'Quý III'], ['Doanh thu', '1.250.000.000', '-350.000', '0'], ['Chi phí', '900.000.000', '1.200.000.000', '15'], ['Lãi', '350.000.000', '-1.200.350.000', '-15']];
    for (let r = 0; r < 4; r++) for (let c = 0; c < 4; c++) { await cellAt(p, t, tb, r, c).click(); await page.keyboard.press('Control+a'); await page.keyboard.insertText(V[r][c]); } await page.waitForTimeout(60);
    await cellAt(p, t, tb, 2, 1).click(); await t.tab('Bố cục bảng'); await t.btn('Chèn hàng dưới'); await page.waitForTimeout(60); let g = await grid(t, p, tb); t.ok(g.length === 5 && g[3] === '|||' && g[2].startsWith('Chi phí|900.000.000'), 'chèn hàng dưới ô đang chọn', g);
    await cellAt(p, t, tb, 0, 1).click(); await t.btn('Chèn cột trái'); await page.waitForTimeout(60); g = await grid(t, p, tb); t.ok(g[1] === 'Doanh thu||1.250.000.000|-350.000|0', 'chèn cột trái', g[1]);
    await cellAt(p, t, tb, 0, 1).click(); await t.btn('Xóa cột'); await cellAt(p, t, tb, 3, 0).click(); await t.btn('Xóa hàng'); await page.waitForTimeout(60); t.ok(JSON.stringify(await grid(t, p, tb)) === JSON.stringify(V.map((r) => r.join('|'))), 'xóa hàng, cột vừa chèn: bảng về như cũ', await grid(t, p, tb));
    await t.tab('Thiết kế bảng'); await sel(t, 'Cỡ chữ').selectOption('12'); await p.esc(); await t.shot('-bang');
    const b = await page.$eval(`${p.ST} [data-sh="${tb}"]`, (e) => [e.offsetHeight, e.querySelector('table').offsetHeight, e.offsetTop, e.offsetWidth]); t.note(b);
    // biểu đồ
    await t.tab('Trang đầu'); await t.caret('Trang mới', 'Chỉ tiêu đề'); await page.waitForTimeout(80); await t.tab('Chèn'); await t.btn('Biểu đồ'); await page.waitForSelector('.dlg table'); const DL = '.dlg'; const ti = page.locator(DL + ' table input');
    await page.locator(DL + ' button').filter({ hasText: /^\s*Hàng$/ }).first().click(); const cols = await page.locator(DL + ' thead th input').count(), rows = await page.locator(DL + ' tbody tr').count(); t.note(['hàng×chuỗi', rows, cols]);
    const cats = ['Ban Quản lý dự án đầu tư xây dựng khu vực số 1 thành phố', 'Trung tâm Giám sát điều hành thông minh', 'Sở Khoa học và Công nghệ', 'Quý IV', 'Quý V', 'Quý VI', 'Quý VII'];
    for (let i = 0; i < rows; i++) { const tr = page.locator(DL + ' tbody tr').nth(i); await tr.locator('th input').fill(cats[i]); for (let c = 0; c < cols; c++) { const x = tr.locator('td input').nth(c); await x.fill(String([1250000000, -350000000, 0, 87.5, -12, 5, 9][i] * (c + 1))); await x.blur(); } }
    await page.locator(DL + ' button.primary').click(); await page.waitForTimeout(150); const ch = (await p.sh()).at(-1).id; await t.shot('-bieudo');
    await t.tab('Thiết kế biểu đồ'); const types = await page.$$eval(H + ' .ribbon .gal-item', (l) => l.map((e) => e.innerText.trim())); const out = []; for (const ty of types) { await gal(t, ty); await page.waitForTimeout(50); out.push(ty + ':' + (await page.locator(`${p.ST} [data-sh="${ch}"] svg text`).count())); } t.note(out); t.ok(out.every((x) => +x.split(':')[1] > 2), 'mọi loại biểu đồ vẽ được với số âm');
    await gal(t, types[0]); for (const b of ['Nhãn dữ liệu', 'Đường lưới', 'Chú giải']) await t.btn(b); await page.waitForTimeout(80); await t.shot('-bieudo2');
    // nhãn trục chồng lấn?
    const ov = await page.$$eval(`${p.ST} [data-sh="${ch}"] svg text`, (l) => { const b = l.map((e) => [e.textContent, e.getBoundingClientRect()]); const o = []; for (let i = 0; i < b.length; i++) for (let j = i + 1; j < b.length; j++) { const [, a] = b[i], [, c] = b[j]; const w = Math.min(a.right, c.right) - Math.max(a.left, c.left), h = Math.min(a.bottom, c.bottom) - Math.max(a.top, c.top); if (w > 3 && h > 3) o.push([b[i][0], b[j][0], w | 0, h | 0]); } return o; }); t.ok(!ov.length, 'nhãn không chồng lấn', ov);
    const f = await t.save(O + '046.pptx'); const j = p.read(f); t.ok(j.sl[2].sh.some((x) => x.ch && x.ch[1][0][1][1] === -350000000), 'tệp: số liệu biểu đồ đúng', j.sl[2].sh.map((x) => x.ch)); await p.open(f); await p.pick(2); await t.shot('-lai'); const tb2 = (await p.sh()).at(-1).id; t.ok(JSON.stringify(await grid(t, p, tb2)) === JSON.stringify(V.map((r) => r.join('|'))), 'mở lại: bảng đúng');
  },
  '047': async (t) => {
    const { page, H } = t, p = P(t);
    t.py(`
import sys
from pptx import Presentation
from pptx.util import Inches
from pptx.chart.data import CategoryChartData
pr=Presentation(); s=pr.slides.add_slide(pr.slide_layouts[6])
tb=s.shapes.add_table(5,5,0,Inches(1),Inches(10),Inches(3)).table
for r in range(5):
    for c in range(5): tb.cell(r,c).text='%d%d'%(r,c)
def m(a,b,t):
    tb.cell(*a).merge(tb.cell(*b))
    for r in range(a[0],b[0]+1):
        for c in range(a[1],b[1]+1): tb.cell(r,c).text=''
    tb.cell(*a).text=t
m((1,0),(3,0),'Nhóm'); m((0,1),(0,3),'Đầu mục'); m((3,3),(4,4),'Khối')
s=pr.slides.add_slide(pr.slide_layouts[6]); d=CategoryChartData(); d.categories=['A','B','C']
for i in range(4): d.add_series('Chuỗi %d'%(i+1),(i+1.5,-(i+2),i*3))
from pptx.enum.chart import XL_CHART_TYPE as X
s.shapes.add_chart(X.COLUMN_CLUSTERED,Inches(1),Inches(1),Inches(8),Inches(5),d)
pr.save(sys.argv[1])`, D + 'gop.pptx'); await p.open(D + 'gop.pptx'); const id = (await p.sh())[0].id; const g0 = await grid(t, p, id); t.note(g0);
    const at = (r, c) => cellAt(p, t, id, r, c).click({ position: { x: 8, y: 8 } });
    await at(2, 0); await t.tab('Bố cục bảng'); await t.btn('Chèn hàng dưới'); await page.waitForTimeout(80); let g = await grid(t, p, id); t.ok(g[1].startsWith('Nhóm^4') && g[3] === '|||', 'chèn hàng giữa vùng gộp: vùng nới thêm một hàng', g);
    await at(0, 1); await t.btn('Chèn cột phải'); await page.waitForTimeout(80); g = await grid(t, p, id); t.ok(g[0] === '00|Đầu mục<4|04', 'chèn cột giữa vùng gộp ngang', g);
    const a = g; const f = await t.save(O + '047a.pptx'); const x = JSON.parse(t.py(SP, f))[0]; t.ok(JSON.stringify(x) === JSON.stringify(a), 'tệp: ô gộp đúng như đang hiện', x); await t.shot('-gop');
    await at(1, 0); await t.btn('Xóa hàng'); await at(0, 1); await t.btn('Xóa cột'); await page.waitForTimeout(80); g = await grid(t, p, id); t.ok(g[1].startsWith('Nhóm^3') && g[0] === '00|Đầu mục<3|04', 'xóa hàng/cột chứa ô gốc: chữ còn, vùng thu lại', g); const f2 = await t.save(O + '047b.pptx'); const y = JSON.parse(t.py(SP, f2))[0]; t.ok(JSON.stringify(y) === JSON.stringify(g), 'tệp sau xóa đúng', y);
    await p.k('Control+z', 'Control+z', 'Control+z', 'Control+z'); t.ok(JSON.stringify(await grid(t, p, id)) === JSON.stringify(g0), 'hoàn tác hết: bảng về như cũ', await grid(t, p, id));
    await p.pick(2); const c = (await p.sh())[0].id; await p.click(c); await t.tab('Thiết kế biểu đồ'); await t.btn('Sửa dữ liệu'); await page.waitForSelector('.dlg table'); const i0 = page.locator('.dlg tbody tr').nth(1).locator('td input').first(); t.ok(/-2/.test(await i0.inputValue()), 'hộp dữ liệu có số âm'); await i0.fill('-7,25'); await i0.blur(); await page.locator('.dlg button').filter({ hasText: /^\s*Chuỗi$/ }).first().click(); await page.locator('.dlg button.primary').click(); await page.waitForTimeout(100);
    const ty = await page.$$eval(H + ' .ribbon .gal-item', (l) => l.map((e) => e.innerText.trim())); await gal(t, ty.find((q) => /Đường/.test(q))); await t.btn('Nhãn dữ liệu'); await t.btn('Đường lưới'); await t.shot('-bieudo'); const f3 = await t.save(O + '047c.pptx'); const j = p.read(f3); const q = j.sl[1].sh[0].ch; t.ok(/LINE/.test(q[0]) && q[1].length === 5 && q[1][0][1][1] === -7.25 && q[1][3][1][2] === 9, 'tệp: đổi loại, sửa số, thêm chuỗi', q);
    await p.open(f3); await p.pick(2); await t.shot('-lai');
  },
  '049': async (t) => {
    const { page, H } = t, p = P(t); await p.open(D + 'anim.pptx'); const sh = () => p.sh(); const A = await sh(); const L = Object.fromEntries(A.map((x) => [x.t, x.id]));
    await p.empty(); const seq = []; for (let i = 0; i < 7; i++) { await p.k('Tab'); seq.push((await sh()).find((x) => x.sel)?.t); } t.ok(seq.slice(0, 7).join('') === 'ABCDEFA', 'Tab đi vòng qua 6 hình', seq); await p.k('Shift+Tab'); t.ok((await sh()).find((x) => x.sel)?.t === 'F', 'Shift+Tab lùi');
    let a = (await sh()).find((x) => x.t === 'F'); await p.k('ArrowRight', 'ArrowDown'); let b = (await sh()).find((x) => x.t === 'F'); const st = [b.x - a.x, b.y - a.y]; await p.k('Control+ArrowRight'); const c = (await sh()).find((x) => x.t === 'F'); t.ok(st[0] > 0 && st[1] > 0 && c.x - b.x > 0 && c.x - b.x < st[0], 'mũi tên dời theo bước, Ctrl dời nhỏ', [st, c.x - b.x]);
    await p.k('Alt+ArrowRight'); t.ok(/15/.test((await sh()).find((x) => x.t === 'F').r), 'Alt+→ xoay 15°', (await sh()).find((x) => x.t === 'F').r); await p.k('Shift+ArrowUp'); t.ok((await sh()).find((x) => x.t === 'F').h > c.h, 'Shift+↑ to thêm');
    const n0 = (await sh()).length, f0 = (await sh()).find((x) => x.t === 'F'); await p.k('Control+d'); const aa = await sh(); t.ok(aa.length === n0 + 1 && JSON.stringify({ ...aa.find((x) => x.id === f0.id), sel: 0 }) === JSON.stringify({ ...f0, sel: 0 }), 'Ctrl+D: bản gốc giữ nguyên'); await p.k('Delete');
    // lớp: hình A nằm dưới B; đưa A lên trên cùng rồi xuống dưới cùng
    { const b = await page.locator(`${p.ST} [data-sh="${L.A}"]`).boundingBox(); await page.mouse.click(b.x + 8, b.y + 8, { button: 'right' }); await page.waitForTimeout(80); await t.item('Thứ tự lớp'); }; const mi = await t.items().catch(() => []); if (mi?.length) { t.note(mi); await page.locator('.pop-menu button').filter({ hasText: /lên trên cùng|Lên trên cùng/ }).last().click().catch(() => 0); } await page.waitForTimeout(80); t.note((await sh()).map((x) => x.t).join('')); t.ok((await sh()).at(-1).t === 'A', 'menu chuột phải: A lên trên cùng', (await sh()).map((x) => x.t));
    await p.pick(1); await p.click(L.B); await page.keyboard.down('Shift'); await p.click(L.D); await page.keyboard.up('Shift'); await p.k('Control+g'); t.ok((await sh()).length === n0 - 1, 'nhóm bằng Ctrl+G'); await p.k('Control+Shift+g'); t.ok((await sh()).length === n0, 'bỏ nhóm'); 
    await t.shot('-a');
    // kéo ngăn trang và ghi chú
    const w0 = await page.$eval(H + ' .thumbs', (e) => e.offsetWidth); const tb = await page.locator(H + ' .thumbs').boundingBox(); await p.drag(tb.x + tb.width + 1, 500, 90, 0); const w1 = await page.$eval(H + ' .thumbs', (e) => e.offsetWidth); t.ok(w1 > w0 + 60 && await p.n() === 2, 'kéo rộng ngăn trang, không mất trang', [w0, w1]);
    const nb = await page.locator(H + ' .thumb').first().boundingBox(); t.note(nb.width | 0); const na = await page.locator(H + ' textarea').first().boundingBox(); await p.drag(700, na.y - 5, 0, -120); const nc = await page.locator(H + ' textarea').first().boundingBox(); t.ok(nc.height > na.height + 60, 'kéo cao ngăn ghi chú', [na.height, nc.height]); await t.shot('-b');
    // hình tí hon chọn được
    await t.tab('Trang đầu');
  },
  '050': async (t) => {
    const { page, H, ctx } = t, p = P(t);
    t.py(`
import sys
from pptx import Presentation
from pptx.util import Inches
pr=Presentation(); S=[]
for i in range(40):
    s=pr.slides.add_slide(pr.slide_layouts[5]); s.shapes.title.text='Trang %d'%(i+1); s.notes_slide.notes_text_frame.text='Lời nói trang %d'%(i+1); S.append(s)
b=S[1].shapes.add_textbox(Inches(1),Inches(3),Inches(3),Inches(1)); b.text='Tới 30'; b.click_action.target_slide=S[29]
r=S[1].shapes.add_textbox(Inches(5),Inches(3),Inches(3),Inches(1)).text_frame.paragraphs[0].add_run(); r.text='Mở web'; r.hyperlink.address='https://example.com/a'
pr.save(sys.argv[1])`, D + 'chieu40.pptx'); await p.open(D + 'chieu40.pptx', 900); await page.evaluate(() => { window.__o = []; window.open = (u) => { window.__o.push(u); return null; }; });
    const num = () => page.evaluate(() => document.querySelector('.show-slide [data-ph="title"]')?.innerText.trim() ?? document.querySelector('.show-end')?.innerText); 
    await p.k('F5'); await page.waitForSelector('.show-slide'); t.ok(await num() === 'Trang 1', 'F5 từ đầu'); t.ok(!(await page.locator('.show').innerText()).includes('Lời nói'), 'màn khán giả không có ghi chú');
    await p.k('ArrowRight', ' ', 'PageDown', 'Enter'); t.ok(await num() === 'Trang 5', 'các phím sang trang', await num()); await p.k('ArrowLeft', 'PageUp', 'Backspace'); t.ok(await num() === 'Trang 2', 'các phím lùi'); await p.k('2', '7', 'Enter'); t.ok(await num() === 'Trang 27', 'gõ 27 Enter'); await p.k('End'); t.ok(await num() === 'Trang 40', 'End'); await p.k('Home'); t.ok(await num() === 'Trang 1', 'Home'); await p.k('9', 'ArrowRight', 'Enter'); t.ok(await num() === 'Trang 3', 'số gõ dở bị bỏ khi bấm phím khác', await num()); await p.k('ArrowLeft');
    const tx = (s) => page.locator('.show-slide').getByText(s, { exact: true }).first(); await tx('Mở web').click(); await page.waitForTimeout(80); t.ok((await page.evaluate(() => window.__o)).some((u) => /example/.test(u)) && await num() === 'Trang 2', 'liên kết web trong chữ mở trình duyệt, không sang trang', [await page.evaluate(() => window.__o), await num()]);
    if (await num() !== 'Trang 2') await p.k('2', 'Enter'); await tx('Tới 30').click(); await page.waitForTimeout(80); t.ok(await num() === 'Trang 30', 'liên kết nội bộ tới 30', await num());
    await p.k('g'); await page.waitForSelector('.sg-item'); t.ok(await page.locator('.sg-item').count() === 40, 'lưới đủ 40'); await t.shot('-luoi'); await page.locator('.sg-item').nth(11).click(); t.ok(await num() === 'Trang 12', 'chọn trên lưới');
    await p.k('b'); t.ok(await page.locator('.show-screen.black').count() === 1, 'B màn đen'); await p.k('b'); await p.k('w'); t.ok(await page.locator('.show-screen.white').count() === 1, 'W màn trắng'); await p.k('w'); t.ok(await num() === 'Trang 12', 'vẫn ở trang 12');
    await p.k('Control+l'); await page.mouse.move(500, 400); await page.mouse.move(520, 420); t.ok(await page.locator('.laser').count() === 1, 'laser'); await p.k('Control+p'); await p.drag(400, 500, 200, 40); const ink = () => page.$$eval('.show-slide svg path, .show-slide svg polyline', (l) => l.length); const i1 = await ink(); t.ok(i1 >= 1 && await num() === 'Trang 12', 'bút vẽ, không sang trang', i1); await p.k('Control+e'); await p.drag(490, 480, 20, 60); t.note(['nét sau tẩy', await ink()]); await p.k('Control+p'); await p.drag(300, 600, 300, 0); await t.shot('-but'); await p.k('Escape', 'Escape'); await page.locator('.show-ask button').filter({ hasText: 'Giữ' }).click(); await page.waitForTimeout(150); t.ok(!(await page.locator('.show').count()) && await p.cur() === 12, 'Esc thoát về trang 12', await p.cur()); t.ok((await p.sh()).length === 2, 'nét bút thành hình trên trang', await p.sh()); const f = await t.save(O + '050.pptx'); const j = p.read(f); t.ok(j.sl[11].sh.filter((x) => /Nét bút/.test(x.n)).length === 2, 'tệp giữ nét bút', j.sl[11].sh.map((x) => [x.n, x.t, x.b])); await p.open(f, 900); await p.pick(12); t.ok((await p.sh()).length === 2, 'mở lại còn nét bút'); await t.shot('-butlai');
    // người thuyết trình
    await t.tab('Trình chiếu'); await p.pick(12); await t.btn('Chế độ người thuyết trình'); await page.waitForSelector('.pv'); await page.waitForTimeout(100); const tt = await page.locator('.pv').innerText(); t.ok(/Lời nói trang 12/.test(tt) && await page.locator('.pv-side .slide').count() === 1, 'người thuyết trình thấy ghi chú và trang kế'); await p.k('ArrowRight'); t.ok(/Lời nói trang 13/.test(await page.locator('.pv').innerText()), 'ghi chú đi theo trang'); await t.shot('-nguoinoi'); await p.k('Escape'); await page.waitForTimeout(80); t.ok(!(await page.locator('.show').count()), 'Esc thoát');
  },
  '051': async (t) => {
    const { page, H } = t, p = P(t); await p.open(D + 'chieu40.pptx', 900); for (let i = 0; i < 5; i++) { await p.pick(40 + i); await t.tab('Trang đầu'); await t.btn('Trang mới'); await page.waitForTimeout(60); } t.ok(await p.n() === 45, '45 trang');
    await p.pick(5); const acts = [['first', 'Trang 1'], ['last', ''], ['prev', 'Trang 4'], ['next', 'Trang 6'], ['slide:20', 'Trang 20'], ['https://example.org/x', 'web']]; const ids = [];
    for (const [a] of acts) { await t.tab('Trang đầu'); await t.btn('Hình chữ nhật'); await page.keyboard.press('Enter'); await page.waitForTimeout(60); const id = (await p.sh()).at(-1).id; ids.push(id); await page.evaluate(() => 0); const k = ids.length - 1; const [x, y] = await p.c(id); const b = await page.locator(p.ST).boundingBox(); await p.drag(x, y, b.x + 90 + (k % 3) * 200 - x, b.y + 200 + (k > 2 ? 130 : 0) - y); await t.tab('Chèn'); await t.btn('Liên kết'); await page.waitForSelector('.dlg'); if (a.startsWith('http')) { await page.locator('.dlg input[type=radio]').nth(0).check(); await page.locator('.dlg input.indent').fill(a); } else if (a.startsWith('slide')) { await page.locator('.dlg input[type=radio]').nth(1).check(); await page.locator('.dlg select').selectOption(a.slice(6)); } else { await page.locator('.dlg input[type=radio]').nth(2).check(); await page.locator('.dlg select').selectOption(a); } await page.click('.dlg button.primary'); await page.waitForTimeout(40); }
    await t.shot('-a'); const run = async (tag) => { await page.evaluate(() => { window.__o = []; window.open = (u) => { window.__o.push(u); return null; }; }); await p.pick(5); const l = (await p.sh()).map((x) => x.id); await p.k('Shift+F5'); await page.waitForSelector('.show-slide'); const num = () => page.evaluate(() => document.querySelector('.show-slide [data-ph="title"]')?.innerText.trim() ?? ''); const got = []; for (let i = 0; i < 6; i++) { await p.k('5', 'Enter'); await page.locator(`.show-slide [data-sh="${l[i]}"]`).click(); await page.waitForTimeout(80); got.push(i === 5 ? (await page.evaluate(() => window.__o)).join() : await num()); } t.ok(got.slice(0, 5).join('|') === acts.slice(0, 5).map((x) => x[1]).join('|') && /example.org/.test(got[5]), tag + ': 6 liên kết đi đúng đích', got); await p.k('Escape'); };
    await run('mới tạo'); const f = await t.save(O + '051.pptx'); p.read(f); await p.open(f, 900); await run('mở lại');
    // in
    await p.k('Control+p'); await page.waitForSelector('select:has(option[value="h6"])'); const S = page.locator('select:has(option[value="h6"])'); const out = {}; for (const [k, n] of [['full', 45], ['notes', 45], ['outline', 0], ['h1', 45], ['h2', 23], ['h3', 15], ['h4', 12], ['h6', 8], ['h9', 5]]) { await S.selectOption(k); await page.waitForTimeout(500); const tx = await page.evaluate(() => [...document.querySelectorAll('.bs-main, .backstage, body')].map((e) => e.innerText.match(/(\d+)\s*(trang|tờ)|\/\s*(\d+)/g)).find(Boolean)); out[k] = [n, (tx ?? []).slice(0, 4).join(';')]; if (['notes', 'h3', 'h6', 'outline'].includes(k)) await t.shot('-' + k); } t.note(out);
  },
  '067': async (t) => {
    const { page } = t, p = P(t);
    t.py(`
import sys
from pptx import Presentation
from lxml import etree
pr=Presentation()
for i in range(50):
    s=pr.slides.add_slide(pr.slide_layouts[5]); s.shapes.title.text='Trang %d'%(i+1)
    tr=etree.SubElement(s._element,'{http://schemas.openxmlformats.org/presentationml/2006/main}transition'); tr.set('advTm','250'); s._element.insert(2,tr) if False else None
pr.save(sys.argv[1])`, D + 'tudong50.pptx'); await p.open(D + 'tudong50.pptx', 900); const num = () => page.evaluate(() => +(document.querySelector('.show-slide [data-ph="title"]')?.innerText.match(/\d+/)?.[0] ?? 0));
    await p.k('F5'); await page.waitForSelector('.show-slide'); await page.waitForTimeout(2000); await p.k('s'); const a = await num(); await page.waitForTimeout(900); t.ok(a > 4 && await num() === a, 'S dừng ở trang đang xem', a); await p.k('ArrowRight'); t.ok(await num() === a + 1, 'dừng: vẫn chuyển tay được'); await p.k('s'); await page.waitForTimeout(900); t.ok(await num() > a + 1, 'S chạy tiếp đúng vị trí', await num()); await p.k('Escape'); await page.waitForTimeout(100); const c = await p.cur(); t.ok(c > a + 1, 'thoát về trang đang xem', c); await p.k('Shift+F5'); await page.waitForSelector('.show-slide'); t.ok(await num() === c, 'chiếu lại từ trang hiện tại'); await page.waitForFunction(() => document.querySelector('.show-end'), null, { timeout: 25000 }); t.ok(true, 'chạy hết 50 trang rồi dừng ở màn kết thúc'); await p.k('Escape'); t.ok(!(await page.locator('.show').count()), 'thoát sau khi hết');
  },
  '068': async (t) => {
    const { page } = t, p = P(t); t.sh('bash', ['-c', `cd /tmp/kb/d && ([ -f v.mp4 ] || ffmpeg -loglevel error -f lavfi -i testsrc=s=320x240:d=3 -f lavfi -i sine=d=3 -shortest -pix_fmt yuv420p v.mp4)`]);
    t.py(`
import sys,zipfile,re
from pptx import Presentation
from pptx.util import Inches
pr=Presentation(); s=pr.slides.add_slide(pr.slide_layouts[5]); s.shapes.title.text='Có video'; s.shapes.add_movie(sys.argv[2],Inches(2),Inches(2),Inches(4),Inches(3),mime_type='video/mp4'); s2=pr.slides.add_slide(pr.slide_layouts[5]); s2.shapes.title.text='Trang sau'; pr.save('/tmp/kb/d/m0.pptx')
i=zipfile.ZipFile('/tmp/kb/d/m0.pptx'); o=zipfile.ZipFile(sys.argv[1],'w',zipfile.ZIP_DEFLATED); q=zipfile.ZipFile(sys.argv[3],'w',zipfile.ZIP_DEFLATED)
for n in i.namelist():
    d=i.read(n)
    if n.startswith('ppt/media/media'): q.writestr(n,d[:200]); continue
    q.writestr(n,d)
    if n.endswith('slides/_rels/slide1.xml.rels'): d=re.sub(rb'Target="../media/media1.mp4"',b'Target="file:///C:/Video/gioi-thieu.mp4" TargetMode="External"',d)
    o.writestr(n,d)
o.close(); q.close()`, D + 'thieu.pptx', D + 'v.mp4', D + 'hong.pptx');
    for (const f of ['thieu', 'hong']) { await p.open(D + f + '.pptx'); await page.waitForTimeout(600); await t.shot('-' + f); const l = await p.sh(); t.note([f, l, await t.toast().catch(() => '')]); await p.k('F5'); await page.waitForSelector('.show-slide'); await page.waitForTimeout(600); await t.shot('-chieu-' + f); await p.k('ArrowRight'); const s = await page.locator('.show').innerText(); t.ok(/Trang sau|Kết thúc/.test(s), f + ': bài vẫn chiếu tiếp được', s.slice(0, 60)); await p.k('Escape', 'Escape'); const g = await t.save(O + '068-' + f + '.pptx'); const x = t.py(`
import sys,zipfile;z=zipfile.ZipFile(sys.argv[1]);print(z.read('ppt/slides/_rels/slide1.xml.rels').decode())`, g); t.ok(f === 'hong' || /gioi-thieu/.test(x), f + ': lưu lại giữ đường dẫn video', x.slice(0, 600)); }
  },
  '068b': async (t) => {
    const { page, H } = t, p = P(t); await p.open(D + 'thieu.pptx'); const b = page.locator(p.ST + ' .sl-lost'); t.ok(/gioi-thieu\.mp4/.test(await b.innerText()), 'nhắc tên tệp thiếu', await b.innerText()); const [fc] = await Promise.all([page.waitForEvent('filechooser'), b.click()]); await fc.setFiles(D + 'v.mp4'); await page.waitForSelector(p.ST + ' .media-ov video', { state: 'attached' }); const l = await p.sh(); t.ok(l.length === 1 && l[0].x === 192 && l[0].w === 384 && !(await b.count()), 'gắn lại đúng chỗ', l); const f = await t.save(O + '068b.pptx'); p.read(f); await p.open(f); t.ok(await page.locator(p.ST + ' .media-ov video').count() === 1 && !(await b.count()), 'mở lại: video nằm trong bài'); await p.k('F5'); await page.waitForSelector('.show .media-show video'); await page.locator('.show .media-show').click(); await page.waitForFunction(() => { const v = document.querySelector('.show .media-show video'); return v.currentTime > 0.2; }, null, { timeout: 5000 }); t.ok(true, 'phát được khi trình chiếu'); await p.k('Escape');
  },
  '079': async (t) => {
    const { page, H } = t, p = P(t); await p.open(D + 'trinh80.pptx', 1000); await p.pick(2); await t.tab('Thiết kế'); await t.caret('Kích thước trang chiếu', 'Chuẩn (4:3)').catch(async () => { t.note(await t.items()); throw 1; }); await page.waitForTimeout(300); if (await page.locator('.dlg').count()) { t.note(await page.locator('.dlg').innerText()); await page.locator('.dlg button').filter({ hasText: /vừa|Đảm bảo/i }).first().click(); } await page.waitForTimeout(400);
    const off = await page.$$eval(H + ' .thumbs .thumb .slide', (l) => l.flatMap((s, i) => [...s.querySelectorAll('.sl-shape, .sl-ph')].filter((e) => e.offsetLeft < -2 || e.offsetTop < -2 || e.offsetLeft + e.offsetWidth > s.offsetWidth + 2 || e.offsetTop + e.offsetHeight > s.offsetHeight + 2).map(() => i + 1))); t.ok(!off.length, 'đổi sang 4:3 vừa khung: không đối tượng nào ra ngoài', off.slice(0, 10)); await p.pick(2); await page.locator(H + ' textarea').first().fill('Ghi chú trang hai để in phát tay'); await t.shot('-a');
    await p.k('Control+p'); await page.waitForSelector('select:has(option[value="h6"])'); const S = page.locator('select:has(option[value="h6"])'); for (const k of ['h2', 'h6', 'h9', 'notes']) { await S.selectOption(k); await page.waitForTimeout(700); await t.shot('-' + k); }
  },
});
function sel(t, l) { return t.page.locator(`${t.H} .ribbon select[aria-label="${l}"], ${t.H} .ribbon select[title^="${l}"]`).first(); }
function gal(t, l) { return t.page.locator(`${t.H} .ribbon .gal-item`).filter({ hasText: l }).first().click(); }
