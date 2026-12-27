const kb = require('./lib/kb.cjs'), P = require('./lib/kbp.cjs');
const D = '/tmp/kb/d/', O = '/tmp/kb/out/';
module.exports = kb({
  '037': async (t) => {
    const { page, H } = t, p = P(t);
    await t.go('slide'); await p.type('title', 'Báo cáo chuyên đề'); await p.type('body', 'Quý IV năm 2026'); await p.esc();
    await t.tab('Trang đầu');
    for (const [l, i] of [['Hai nội dung', 2], ['So sánh', 3], ['Trống', 4]]) { await t.caret('Trang mới', l); await page.waitForTimeout(120); t.ok(await p.n() === i, `Trang mới: ${l}`, await p.n()); }
    await p.pick(2); await p.type('title', 'Hai cột'); await p.type('body', 'Cột trái A\nCột trái B'); await p.type('body2', 'Cột phải'); await p.esc();
    await t.btn('Bố cục'); await t.item('Tiêu đề và nội dung'); await page.waitForTimeout(150);
    t.ok((await page.locator(p.ST).innerText()).includes('Cột phải'), 'đổi sang bố cục một khung: nội dung khung 2 không mất'); await t.shot('-a');
    await t.btn('Bố cục'); await t.item('So sánh'); await page.waitForTimeout(150);
    t.ok((await p.ph('body2').innerText()).trim() === 'Cột phải' && (await p.ph('body').innerText()).includes('Cột trái B'), 'đổi lại hai khung: nội dung đúng khung'); await t.shot('-b');
    await t.btn('Đặt lại'); t.ok((await p.ph('body').innerText()).includes('Cột trái A'), 'Đặt lại giữ nội dung');
    await p.open(D + 'trinh80.pptx', 1200);
    const T0 = await p.titles(); t.ok(T0.length === 80, 'mở 80 trang', T0.length);
    const sec = async (i, n) => { await p.pick(i); await t.btn('Phần'); await t.item('Thêm phần'); await page.locator('.dlg input').fill(n); await page.locator('.dlg button.primary').click(); await page.waitForTimeout(80); };
    const had = await page.locator(H + ' .thumbs .sec-h').count(); t.note('phần có sẵn: ' + had);
    if (!had) for (const [i, n] of [[1, 'Chương 1'], [21, 'Chương 2'], [41, 'Chương 3'], [61, 'Chương 4']]) await sec(i, n);
    const secs = () => page.$$eval(H + ' .thumbs .sec-h', (l) => l.map((e) => e.innerText.replace(/\s+/g, ' ').trim()));
    const s0 = await secs(); t.note(s0);
    await p.pick(21); await t.btn('Phần'); await t.item('Đổi tên phần'); await page.locator('.dlg input').fill('Chương II – đổi tên'); await page.locator('.dlg button.primary').click();
    await page.waitForTimeout(100); t.ok((await secs()).some((x) => x.startsWith('Chương II – đổi tên')), 'đổi tên phần', await secs());
    await p.pick(22); await t.btn('Phần'); await t.item('Di chuyển phần lên'); await page.waitForTimeout(150);
    let tt = await p.titles(); const [a, b] = [T0.slice(0, 14), T0.slice(14, 28)];
    t.ok(tt.length === 80 && JSON.stringify(tt) === JSON.stringify([...b, ...a, ...T0.slice(28)]), 'chuyển phần: đủ 80 trang, đúng thứ tự', tt.slice(0, 3));
    await t.btn('Phần'); await t.item('Thu gọn tất cả'); await page.waitForTimeout(150); t.ok(await p.n() === 0, 'thu gọn: ẩn hết hình thu nhỏ', await p.n());
    await t.btn('Phần'); await t.item('Mở rộng tất cả'); await page.waitForTimeout(200); t.ok(await p.n() === 80, 'mở rộng lại đủ 80');
    await p.pick(5); await p.k('Control+d'); tt = await p.titles(); t.ok(tt.length === 81 && tt[5] === tt[4], 'nhân bản trang 5 ngay sau trang gốc', tt.slice(3, 7));
    await p.pick(6); await p.k('Delete'); t.ok(await p.n() === 80 && await p.cur() === 6, 'xóa bản sao, chọn trang kế tiếp', [await p.n(), await p.cur()]);
    await p.pick(15); await p.k('Delete'); const s2 = await secs(); t.ok(s2.length === s0.length && s2[1]?.includes('(13)'), 'xóa trang đầu phần: phần còn, bớt 1 trang', s2);
    const f = await t.save(O + '037.pptx'); const j = p.read(f); t.ok(j.sl.length === 79, 'tệp có 79 trang', j.sl.length); t.ok(j.secn.length === s0.length && j.secn[1][1] === 13, 'phần trong tệp', j.secn);
    await p.open(f, 1000); t.ok(JSON.stringify(await secs()) === JSON.stringify(s2), 'mở lại: phần giữ nguyên', await secs());
    t.ok(JSON.stringify(await p.titles()) === JSON.stringify([...b, ...a.slice(1), ...T0.slice(28)]), 'mở lại: thứ tự tiêu đề đúng');
  },
  '077': async (t) => {
    const { page, H } = t, p = P(t);
    // 70 trang, 5 phần, 6 liên kết nội bộ
    t.py(`
import sys
from pptx import Presentation
from pptx.util import Inches
pr = Presentation(); pr.slide_width = Inches(13.333); pr.slide_height = Inches(7.5)
for i in range(70):
    s = pr.slides.add_slide(pr.slide_layouts[1]); s.shapes.title.text = 'T%d' % (i+1); s.placeholders[1].text = 'Nội dung %d' % (i+1)
for a, b in [(1,10),(1,30),(1,55),(12,3),(40,41),(70,1)]:
    x = pr.slides[a-1].shapes.add_shape(1, Inches(1+ (b%7)), Inches(6), Inches(1.4), Inches(.6)); x.text = 'Tới T%d' % b; x.click_action.target_slide = pr.slides[b-1]
pr.save(sys.argv[1])`, D + 'lk70.pptx');
    await p.open(D + 'lk70.pptx', 1200); await t.tab('Trang đầu');
    for (const [i, n] of [[1, 'A'], [15, 'B'], [29, 'C'], [43, 'D'], [57, 'E']]) { await p.pick(i); await t.btn('Phần'); await t.item('Thêm phần'); await page.locator('.dlg input').fill(n); await page.locator('.dlg button.primary').click(); await page.waitForTimeout(60); }
    // chọn 10, 30 (Ctrl) và dải 40–42 (Ctrl từng trang), kéo về trước trang 5
    await p.pick(10); for (const i of [30, 40, 41, 42]) await p.pick(i, 'Control');
    t.ok(await page.locator(H + ' .thumb.multi').count() === 5, 'Ctrl+bấm chọn 5 trang', await page.locator(H + ' .thumb.multi').count());
    const dt = await page.evaluateHandle(() => new DataTransfer());
    await p.th(30).dispatchEvent('dragstart', { dataTransfer: dt }); await p.th(5).scrollIntoViewIfNeeded(); const bx = await p.th(5).boundingBox();
    await p.th(5).dispatchEvent('dragover', { dataTransfer: dt, clientX: bx.x + 40, clientY: bx.y + 3 }); await p.th(5).dispatchEvent('drop', { dataTransfer: dt, clientX: bx.x + 40, clientY: bx.y + 3 }); await page.waitForTimeout(300);
    let tt = await p.titles(); t.ok(tt.slice(0, 11).join() === 'T1,T2,T3,T4,T10,T30,T40,T41,T42,T5,T6' && tt.length === 70, 'kéo 5 trang về trước T5, giữ thứ tự', tt.slice(0, 12));
    t.ok(await page.locator(H + ' .thumb.multi').count() === 5, 'các trang vừa kéo vẫn được chọn');
    // Shift chọn dải 20–24, cắt, dán cuối bài
    await p.pick(20); await p.pick(24, 'Shift'); t.ok(await page.locator(H + ' .thumb.multi').count() === 5, 'Shift+bấm chọn dải 5 trang');
    const mv = (await p.titles()).slice(19, 24); await t.btn('Sao chép'); await page.waitForTimeout(100);
    // chuyển phần B lên
    await p.pick(22); const sn = await page.locator(H + ' .statusbar').innerText().catch(() => ''); t.note(mv.join());
    await t.btn('Phần'); await t.item('Di chuyển phần lên'); await page.waitForTimeout(200);
    tt = await p.titles();
    const f = await t.save(O + '077.pptx'); const j = p.read(f);
    const links = j.sl.flatMap((s) => s.sh.filter((x) => typeof x.lk === 'number').map((x) => [x.tx, s.sh[0].tx, j.sl[x.lk - 1].sh[0].tx]));
    t.ok(links.length === 6 && links.every(([tx, , to]) => tx === 'Tới ' + to), 'liên kết trong tệp trỏ đúng trang', links);
    t.ok(j.sl.map((s) => s.sh[0].tx).join() === tt.join(), 'thứ tự trong tệp khớp màn hình'); t.note(j.secn);
    t.ok(j.secn.reduce((n, x) => n + x[1], 0) === 70 && j.secn.length === 5, 'đủ 5 phần, 70 trang', j.secn);
    // xóa trang đích của một liên kết, trình chiếu bấm liên kết còn lại
    const i10 = tt.indexOf('T10') + 1; await p.pick(i10); await p.k('Delete');
    const i1 = (await p.titles()).indexOf('T1') + 1; await p.pick(i1);
    const f2 = await t.save(O + '077b.pptx'); const j2 = p.read(f2); const l2 = j2.sl.flatMap((s) => s.sh.filter((x) => x.tx.startsWith('Tới')).map((x) => [x.tx, typeof x.lk === 'number' ? j2.sl[x.lk - 1].sh[0].tx : x.lk]));
    t.ok(l2.filter(([a, b]) => a === 'Tới ' + b).length === 5 && l2.find(([a]) => a === 'Tới T10')?.[1] !== 'T10', 'xóa trang đích: liên kết đó bỏ, 5 liên kết khác vẫn đúng', l2);
    await p.k('Shift+F5'); await page.waitForSelector('.show-slide'); await page.locator('.show-slide .sl-shape').filter({ hasText: 'Tới T55' }).click(); await page.waitForTimeout(500);
    t.ok((await page.locator('.show-slide [data-ph="title"]').innerText()).trim() === 'T55', 'trình chiếu: bấm liên kết tới T55', await page.locator('.show-slide [data-ph="title"]').innerText()); await p.k('Escape');
    await p.k('Control+z', 'Control+z'); await page.waitForTimeout(200); t.ok(await p.n() === 70, 'Hoàn tác xóa trang', await p.n());
  },
  '078': async (t) => {
    const { page, H } = t, p = P(t);
    t.py(`
import sys
from pptx import Presentation
from pptx.util import Inches, Emu
from pptx.dml.color import RGBColor
pr = Presentation(); pr.slide_width = Inches(13.333); pr.slide_height = Inches(7.5)
s = pr.slides.add_slide(pr.slide_layouts[6])
for i in range(28):
    x = s.shapes.add_shape(1 + i % 5, Inches(2 + i*.2), Inches(1 + i*.12), Inches(3), Inches(1.6)); x.name = 'Đối tượng'; x.text = 'Số %d' % (i+1); x.fill.solid(); x.fill.fore_color.rgb = RGBColor(40 + i*7, 120, 200 - i*5)
g = s.shapes.add_group_shape(); g.name = 'Nhóm sơ đồ'
for k in range(3): g.shapes.add_shape(1, Inches(8+k), Inches(5), Inches(.8), Inches(.5)).text = 'g%d' % k
h = s.shapes.add_shape(9, Inches(1), Inches(5), Inches(1), Inches(1)); h.name = 'Đang ẩn'; h._element.nvSpPr.cNvPr.set('hidden', '1')
pr.save(sys.argv[1])`, D + 'lop30.pptx');
    await p.open(D + 'lop30.pptx'); await t.tab('Trang đầu'); await t.btn('Ngăn Chọn'); const it = page.locator(H + ' .sel-pane .sel-item:not(.ph)');
    t.ok(await it.count() === 30, 'ngăn Chọn: 30 dòng', await it.count());
    const names = () => page.$$eval(H + ' .sel-pane .sel-item:not(.ph) input', (l) => l.map((e) => e.value));
    t.ok((await names())[0] === 'Đang ẩn' && await page.locator(H + ' .sel-item.off').count() === 1, 'đối tượng ẩn hiện mờ trong ngăn', (await names()).slice(0, 3));
    // chọn đối tượng bị che (dòng cuối = lớp dưới cùng) và đổi tên
    await it.nth(29).locator('input').click(); await page.waitForTimeout(80); let sel = (await p.sh()).filter((x) => x.sel); t.ok(sel.length === 1 && sel[0].t === 'Số 1', 'chọn đúng hình dưới cùng bị che', sel);
    await it.nth(29).locator('input').fill('Khối nền'); t.ok((await p.sh())[0].t === 'Số 1' && (await names())[29] === 'Khối nền', 'đổi tên');
    await it.nth(15).locator('.icon-btn').click(); t.ok((await p.sh()).length === 28, 'ẩn một hình: còn 28 hình hiện', (await p.sh()).length);
    await it.nth(15).locator('.icon-btn').click(); t.ok((await p.sh()).length === 29, 'hiện lại');
    await it.nth(29).locator('input').click(); await t.btn('Sắp xếp'); await t.item('Đưa lên trên cùng'); await page.waitForTimeout(80); t.ok((await names())[0] === 'Khối nền', 'đưa lên trên cùng');
    await page.locator(H + ' .sel-pane button[title="Đưa xuống một lớp"]').click(); t.ok((await names())[1] === 'Khối nền', 'đưa xuống một lớp');
    // chọn nhiều trong ngăn
    await it.nth(3).locator('input').click(); await it.nth(5).locator('input').click({ modifiers: ['Control'] }); await it.nth(7).locator('input').click({ modifiers: ['Control'] }); t.ok((await p.sh()).filter((x) => x.sel).length === 3, 'Ctrl trong ngăn: chọn 3', (await p.sh()).filter((x) => x.sel).length);
    // Tab đi qua mọi đối tượng hiện, không vào đối tượng ẩn
    await p.empty(); await page.locator(p.ST).click({ position: { x: 600, y: 20 } }); const seen = new Set(); for (let i = 0; i < 29; i++) { await p.k('Tab'); const x = (await p.sh()).find((k) => k.sel); if (x) seen.add(x.id); } t.ok(seen.size === 29, 'Tab lần lượt qua 29 đối tượng đang hiện', seen.size);
    const f = await t.save(O + '078.pptx'); const j = p.read(f); t.ok(j.sl[0].sh.length === 30 && j.sl[0].sh.at(-2).n === 'Khối nền' && j.sl[0].sh.find((x) => x.n === 'Nhóm sơ đồ')?.kids?.length === 3, 'tệp: 30 đối tượng, thứ tự lớp, nhóm còn 3 hình', j.sl[0].sh.slice(-3).map((x) => x.n));
    await p.open(f); await t.tab('Trang đầu'); await t.btn('Ngăn Chọn'); t.ok((await names())[1] === 'Khối nền' && (await it.count()) === 30, 'mở lại: tên, thứ tự giữ nguyên');
  },
});
