const kb = require('./lib/kb.cjs'), P = require('./lib/kbp.cjs');
const D = '/tmp/kb/d/', O = '/tmp/kb/out/', J = JSON.stringify;
const sel = (t, l) => t.page.locator(`${t.H} .ribbon select[aria-label="${l}"], ${t.H} .ribbon select[title^="${l}"]`).first();
const gal = (t, l) => t.page.locator(`${t.H} .ribbon .gal-item`).filter({ hasText: l }).first().click();
module.exports = kb({
  p01: async (t) => {
    const { page, H } = t, p = P(t);
    t.py(`
import sys
from pptx import Presentation
from pptx.util import Inches
from pptx.chart.data import CategoryChartData
pr=Presentation(); pr.slide_width=Inches(13.333); pr.slide_height=Inches(7.5)
for i in range(10):
    s=pr.slides.add_slide(pr.slide_layouts[1]); s.shapes.title.text='Tiêu đề trang %d'%(i+1); s.placeholders[1].text='\\n'.join('Dòng %d của trang %d'%(k+1,i+1) for k in range(5))
    if i==4: s.shapes.add_picture('/tmp/kb/d/a-vuong.png',Inches(9),Inches(3),Inches(2),Inches(2))
    if i==5:
        c=CategoryChartData(); c.categories=['A','B']; c.add_series('S',(1,2)); s.shapes.add_chart(51,Inches(7),Inches(2),Inches(4),Inches(3),c)
pr.save(sys.argv[1])`, D + 'p01.pptx'); await p.open(D + 'p01.pptx');
    await t.tab('Xem'); await t.btn('Slide Master'); await page.waitForTimeout(150); const nl = await page.locator(H + ' .mthumb:not(.root)').count();
    for (const n of ['Bố cục Một', 'Bố cục Hai']) { await t.btn('Chèn bố cục'); await page.waitForTimeout(80); await t.btn('Đổi tên'); await page.locator('.dlg input').fill(n); await page.click('.dlg button.primary'); await t.btn('Chèn chỗ giữ chỗ'); await t.item('Nội dung'); await page.waitForTimeout(60); }
    await page.locator(H + ' .mthumb.root').click(); await page.waitForTimeout(100); await t.shot('-master'); t.note(await page.$$eval(H + ' .ribbon button', (l) => l.map((e) => e.innerText.trim()).filter(Boolean)));
    for (const b of ['Dải màu nhấn', 'Logo']) await page.locator(H + ' .ribbon button').filter({ hasText: b }).first().click();
    await t.btn('Đóng chế độ xem mẫu'); await page.waitForTimeout(150);
    await p.pick(1); await p.pick(10, 'Shift'); await t.tab('Trang đầu'); await t.btn('Bố cục'); await t.item('Bố cục Một'); await page.waitForTimeout(300);
    const box = () => page.$$eval(p.ST + ' .sl-ph', (l) => l.map((e) => [e.dataset.ph, e.style.left, e.style.top, e.style.width, e.style.height, e.innerText.trim()].join('|')));
    await p.pick(4); const b4 = await box(); await p.pick(3); const b3 = await box();
    // trang 3: kéo lệch, đổi màu chữ, ẩn đồ họa nền
    const tb = await p.ph('title').boundingBox(); await page.mouse.click(tb.x + 60, tb.y + 20); await page.mouse.move(tb.x + tb.width * .3, tb.y + 1); await page.mouse.down(); await page.mouse.move(tb.x + tb.width * .3 + 60, tb.y + 70, { steps: 4 }); await page.mouse.up(); await page.waitForTimeout(100);
    await p.ph('title').click(); await page.keyboard.press('Control+a'); await t.tab('Trang đầu'); await t.btn('Màu phông'); await page.waitForTimeout(100); if (await page.locator('.pop-menu .pm-sw').count()) await page.locator('.pop-menu .pm-sw').nth(6).click(); await p.esc(); await t.tab('Thiết kế'); await t.btn('Ẩn đồ họa nền').catch(async () => { t.note(await page.$$eval(H + ' .ribbon button', (l) => l.map((e) => e.innerText.trim()).filter(Boolean))); });
    const b3b = await box(); t.ok(J(b3b) !== J(b3), 'trang 3 đã kéo lệch', b3b); await t.shot('-lech');
    // xóa bố cục đang dùng
    await t.tab('Xem'); await t.btn('Slide Master'); await page.waitForTimeout(150); const L = page.locator(H + ' .mthumb:not(.root)'); const used = L.nth(nl); await used.click(); await page.waitForTimeout(80); const db = page.locator(H + ' .ribbon button').filter({ hasText: 'Xóa bố cục' }); t.ok(await db.isDisabled(), 'nút Xóa bố cục khóa với bố cục đang dùng'); await used.click({ button: 'right' }); await page.waitForTimeout(100); t.note(await t.items()); await page.keyboard.press('Escape'); await used.click(); await page.keyboard.press('Delete'); await page.waitForTimeout(100); t.ok(await L.count() === nl + 2, 'phím Delete cũng không xóa', await L.count()); await L.nth(nl + 1).click(); await page.waitForTimeout(80); t.ok(!(await db.isDisabled()), 'bố cục không dùng thì xóa được'); await t.btn('Đóng chế độ xem mẫu'); await page.waitForTimeout(150);
    const geo = () => page.$$eval(H + ' .thumbs .thumb .slide', (l) => l.map((s) => { const W = s.offsetWidth, HH = s.offsetHeight; const o = []; for (const e of s.querySelectorAll('.sl-shape, .sl-ph, .sl-logo, .sl-bar')) { const tx = e.querySelector('.rt') ?? e; if (e.offsetLeft < -2 || e.offsetTop < -2 || e.offsetLeft + e.offsetWidth > W + 2 || e.offsetTop + e.offsetHeight > HH + 2) o.push([e.className, e.offsetLeft, e.offsetTop, e.offsetWidth, e.offsetHeight]); } return [W, HH, o]; }));
    const pic = async () => { await p.pick(5); return page.$eval(p.ST + ' .sl-shape', (e) => +(e.offsetWidth / e.offsetHeight).toFixed(3)); };
    const r0 = await pic();
    for (const [s, fit] of [['Chuẩn (4:3)', 'co'], ['A4', 'max'], ['Màn hình rộng (16:9)', 'co'], ['Chuẩn (4:3)', 'max']]) {
      await t.tab('Thiết kế'); await t.caret('Kích thước trang chiếu'); const it = await t.items(); await t.item(it.find((x) => x.startsWith(s)) ?? s); await page.waitForTimeout(250);
      if (await page.locator('.dlg').count()) { const B = page.locator('.dlg button, .dlg label'); await B.filter({ hasText: fit === 'co' ? /Vừa khít|Đảm bảo|vừa/i : /Phóng to hết|hết cỡ/i }).first().click(); await page.waitForTimeout(80); if (await page.locator('.dlg button.primary').count()) await page.locator('.dlg button.primary').click(); } await page.waitForTimeout(300);
      const g = await geo(); t.note([s, fit, g[0].slice(0, 2), g.map((x) => x[2]).flat().slice(0, 3)]); t.ok(Math.abs(await pic() - r0) < 0.02, s + ' ' + fit + ': ảnh không méo', [r0, await pic()]); if (fit === 'co') t.ok(g.every((x, i) => i === 2 || !x[2].length), s + ': không tràn trang (trừ trang 3 đã tự kéo lệch)'); await t.shot('-' + s.slice(0, 5).replace(/\W/g, '') + fit); }
    // tùy chỉnh
    await t.tab('Thiết kế'); await t.btn('Kích thước trang chiếu'); await page.waitForTimeout(150); if (await page.locator('.dlg').count()) { t.note(await page.locator('.dlg').innerText()); await page.keyboard.press('Escape'); } else await page.keyboard.press('Escape');
    await p.pick(4); const n4 = await box(); await p.pick(3); const txt = (await box()).map((x) => x.split('|')[5]); await t.tab('Trang đầu'); await t.btn('Đặt lại'); await page.waitForTimeout(150); const r3 = await box(); const cut = (l) => l.map((x) => x.split('|').slice(0, 5).join('|')); t.ok(J(cut(r3)) === J(cut(n4)), 'Đặt lại: khung về đúng bố cục', [r3, n4]); t.ok(J(r3.map((x) => x.split('|')[5])) === J(txt), 'Đặt lại: giữ nguyên chữ');
    const c3 = await page.$eval(p.ST + ' [data-ph="title"] .rt-p span', (e) => getComputedStyle(e).color).catch(() => ''); await p.pick(4); const c4 = await page.$eval(p.ST + ' [data-ph="title"] .rt-p span', (e) => getComputedStyle(e).color).catch(() => ''); t.ok(c3 === c4, 'Đặt lại: màu chữ về theo mẫu', [c3, c4]);
    const f = await t.save(O + 'p01.pptx'); const j = p.read(f); t.ok(j.sl.every((s) => s.lay === 'Bố cục Một'), 'tệp: 10 trang dùng bố cục mới'); await p.pick(3); const v = await box(); await p.open(f); await p.pick(3); t.ok(J(await box()) === J(v), 'mở lại giống hệt', [await box(), v]); await t.shot('-lai');
  },
  p02: async (t) => {
    const { page, H } = t, p = P(t);
    t.py(`
import sys
from pptx import Presentation
from pptx.util import Inches
pr=Presentation(); pr.slide_width=Inches(13.333); pr.slide_height=Inches(7.5); s=pr.slides.add_slide(pr.slide_layouts[6])
for i in range(20):
    x=s.shapes.add_shape(1,Inches(.4+i*.55),Inches(.4+(i%4)*1.5),Inches(1.4),Inches(1)); x.text='V%02d'%(i+1); x.name='Vật %02d'%(i+1)
for k in range(2,5):
    q=pr.slides.add_slide(pr.slide_layouts[1]); q.shapes.title.text='Trang %d'%k; q.placeholders[1].text='a\\nb'
pr.save(sys.argv[1])`, D + 'p02.pptx'); await p.open(D + 'p02.pptx'); await t.tab('Hiệu ứng'); const ids = (await p.sh()).map((x) => x.id);
    const at = async (i) => { const b = await page.locator(`${p.ST} [data-sh="${ids[i]}"]`).boundingBox(); await page.mouse.click(b.x + 6, b.y + 6); await page.waitForTimeout(40); };
    const ST = ['Khi bấm', 'Cùng hiệu ứng trước', 'Sau hiệu ứng trước'], DU = ['0,01', '0,50', '1,00', '3,00'];
    const opts = await sel(t, 'Thời lượng (giây)').locator('option').allTextContents().catch(() => []); t.note(opts);
    // vật 1: ba pha
    await at(0); await gal(t, 'Bay vào'); const add = async (n) => { await t.btn('Thêm hiệu ứng'); await page.waitForTimeout(80); await t.item(n); await page.waitForTimeout(80); }; await add('Phóng to').catch(async () => t.note(await t.items())); await add('Bay ra').catch(async () => t.note(await t.items()));
    for (let i = 1; i < 20; i++) { await at(i); await gal(t, ['Mờ dần', 'Bay vào', 'Thu phóng', 'Mờ dần'][i % 4]); await sel(t, 'Bắt đầu').selectOption({ label: ST[i % 3] }); const d = DU[i % 4]; await sel(t, 'Thời lượng (giây)').selectOption(d).catch(async () => { const x = page.locator(H + ' .ribbon input[aria-label="Thời lượng (giây)"]').first(); await x.fill(d); await x.press('Enter'); }); }
    await t.btn('Ngăn hiệu ứng'); await page.waitForTimeout(150); const pane = await page.$$eval(H + ' .pane.right [draggable], ' + H + ' .pane.right .anim-item', (l) => l.map((e) => e.innerText.replace(/\s+/g, ' ').trim())); t.ok(pane.length === 22, 'Ngăn hiệu ứng: 22 dòng', pane); await t.shot('-a');
    await p.pick(2); await t.tab('Hiệu ứng'); await p.ph('body').click(); await gal(t, 'Mờ dần'); await page.locator(H + ' .ribbon button').filter({ hasText: /Theo từng đoạn|Tùy chọn hiệu ứng/ }).first().click(); t.note(await t.items().catch(() => [])); await t.item('Theo từng đoạn').catch(() => page.keyboard.press('Escape')); await p.esc();
    const op = () => page.$$eval('.show-slide .sl-shape', (l) => l.map((e) => (+getComputedStyle(e).opacity > .5 && getComputedStyle(e).visibility !== 'hidden' ? 1 : 0)).join('')); const who = () => page.evaluate(() => document.querySelector('.show-end') ? 'hết' : (document.querySelector('.show-slide [data-ph="title"]')?.innerText.trim() ?? 'Trang 1'));
    await p.pick(1); await p.k('F5'); await page.waitForSelector('.show-slide'); await page.waitForTimeout(300); const s0 = [await op()]; let n = 0; while (await who() === 'Trang 1' && n < 30) { await page.keyboard.press('ArrowRight'); n++; await page.waitForTimeout(3800 * (n < 3)); if (await who() === 'Trang 1') s0.push(await op()); } t.note([n, s0]);
    // lùi về rồi bấm tới/lùi thật nhanh
    await page.keyboard.press('ArrowLeft'); await page.waitForTimeout(3500); t.ok(await who() === 'Trang 1', 'lùi về trang 1'); const end = await op(); t.ok(end === s0.at(-1) || end[0] === '0', 'lùi về: trạng thái cuối của trang', [end, s0.at(-1)]);
    for (let i = 0; i < 40; i++) await page.keyboard.press(i % 3 === 2 ? 'ArrowRight' : 'ArrowLeft'); await page.keyboard.press('Home'); await page.waitForTimeout(250); t.ok(await op() === s0[0], 'về đầu trang: như chưa chạy', [await op(), s0[0]]); 
    const seq = []; for (let i = 0; i < n - 1; i++) { await page.keyboard.press('ArrowRight'); await page.keyboard.press('ArrowLeft'); await page.keyboard.press('ArrowRight'); } await page.waitForTimeout(3800); t.ok(await who() === 'Trang 1' && await op() === end, 'bấm nhanh tới – lùi – tới: đúng trạng thái cuối, chưa sang trang', [await who(), await op(), end]); await page.keyboard.press('ArrowRight'); await page.waitForTimeout(200); t.ok(await who() === 'Trang 2', 'một lần bấm nữa sang đúng trang 2', await who()); await p.k('Escape');
    // tự chuyển 3 giây
    await p.pick(1); await t.tab('Chuyển tiếp'); await sel(t, 'Tự chuyển sau (giây)').selectOption('3'); await p.pick(2); await sel(t, 'Tự chuyển sau (giây)').selectOption('3'); await p.pick(1); await p.k('F5'); await page.waitForSelector('.show-slide'); const log = []; const T = Date.now(); let last = ''; while (Date.now() - T < 60000) { const w = await who(); if (w !== last) { log.push([w, Date.now() - T]); last = w; } if (w === 'Trang 3') break; await page.waitForTimeout(60); } t.note(log); t.ok(log.map((x) => x[0]).join() === 'Trang 1,Trang 2,Trang 3', 'tự chuyển lần lượt, không nhảy cóc', log); t.ok(log[1]?.[1] > 8000, 'hết hiệu ứng mới sang trang', log); await p.k('Escape');
    const f = await t.save(O + 'p02.pptx'); p.read(f); await p.open(f); await t.tab('Hiệu ứng'); await t.btn('Ngăn hiệu ứng'); await page.waitForTimeout(150); const pn2 = await page.$$eval(H + ' .pane.right [draggable], ' + H + ' .pane.right .anim-item', (l) => l.map((e) => e.innerText.replace(/\s+/g, ' ').trim())); const gon = (l) => J(l.map((x) => x.replace(/ Bắt đầu .*/, ''))); t.ok(gon(pn2) === gon(pane), 'mở lại: danh sách hiệu ứng như cũ', pane.map((x, i) => [x, pn2[i]]).filter((x) => x[0] !== x[1]));
  },
  p03: async (t) => {
    const { page, H } = t, p = P(t); t.sh('bash', ['-c', `cd /tmp/kb/d && ([ -f n.mp3 ] || ffmpeg -loglevel error -f lavfi -i sine=d=40 n.mp3) && ([ -f w.webm ] || ffmpeg -loglevel error -f lavfi -i testsrc=s=320x240:d=20 -f lavfi -i sine=d=20 -shortest w.webm)`]);
    t.py(`
import sys
from pptx import Presentation
from pptx.util import Inches
pr=Presentation(); pr.slide_width=Inches(13.333); pr.slide_height=Inches(7.5)
S=[]
for i in range(14):
    s=pr.slides.add_slide(pr.slide_layouts[5]); s.shapes.title.text='Trang %d'%(i+1); S.append(s)
def lk(a,b,n):
    x=S[a-1].shapes.add_shape(1,Inches(1),Inches(5.5),Inches(2),Inches(.8)); x.text=n; x.click_action.target_slide=S[b-1]
lk(12,5,'Về 5'); lk(5,1,'Về 1')
pr.save(sys.argv[1])`, D + 'p03.pptx'); await p.open(D + 'p03.pptx');
    const ins = async (b, f) => { await t.tab('Chèn'); await t.btn(b); await page.waitForTimeout(120); const it = await t.items().catch(() => []); const [fc] = await Promise.all([page.waitForEvent('filechooser'), it.length ? t.item(it[0]) : Promise.resolve()]); await fc.setFiles(f); await page.waitForTimeout(900); };
    await p.pick(1); await ins('Âm thanh', D + 'n.mp3'); await t.tab('Phát lại'); await t.btn('Phát ở nền'); const inp = async (l, v) => { const x = page.locator(H + ' .ribbon input[aria-label="' + l + '"], ' + H + ' .ribbon label:has-text("' + l + '") input').first(); await x.fill(v); await x.press('Enter'); await page.waitForTimeout(60); }; await inp('Mờ dần vào', '2,00').catch((e) => t.note(String(e).slice(0, 80))); await inp('Mờ dần ra', '2,00').catch(() => {}); await t.btn('Cắt âm thanh'); await page.waitForSelector('.dlg'); t.note(await page.$$eval('.dlg input', (l) => l.map((e) => [e.type, e.ariaLabel, e.value]))); const c = page.locator('.dlg input[type=text], .dlg input:not([type])').first(); await c.fill('10,00'); await c.press('Tab'); await t.shot('-cat'); await page.click('.dlg button.primary');
    await p.pick(5); await ins('Video', D + 'w.webm'); await t.tab('Phát lại'); for (const b of ['Phát toàn màn hình', 'Ẩn khi không phát', 'Tua lại sau khi phát']) await t.btn(b); await sel(t, 'Bắt đầu').selectOption({ label: 'Tự động' }).catch(async () => t.note(await sel(t, 'Bắt đầu').locator('option').allTextContents())); await t.shot('-video');
    const st = () => page.evaluate(() => ({ s: document.querySelector('.show-slide [data-ph="title"]')?.innerText.trim(), a: [...document.querySelectorAll('.show audio')].map((e) => [e.paused, +e.currentTime.toFixed(1), +e.volume.toFixed(2)]), v: [...document.querySelectorAll('.show video')].map((e) => [e.paused, +e.currentTime.toFixed(1), Math.round(e.getBoundingClientRect().width)]) }));
    await p.pick(1); await p.k('F5'); await page.waitForSelector('.show-slide'); await page.waitForTimeout(1200); const a = await st(); t.note(a); t.ok(a.a.length === 1 && !a.a[0][0] && a.a[0][1] >= 10 && a.a[0][2] < 1, 'nhạc nền phát từ giây 10, mờ dần vào', a);
    for (let i = 0; i < 4; i++) { await p.k('ArrowRight'); await page.waitForTimeout(250); } await page.waitForTimeout(1500); const b = await st(); t.note(b); t.ok(b.s === 'Trang 5' && b.a.length === 1 && !b.a[0][0] && b.a[0][1] > a.a[0][1] + 1.5, 'sang trang 5: nhạc phát tiếp, không phát lại từ đầu', b); if (b.v[0]?.[0]) { await p.k('ArrowRight'); await page.waitForTimeout(900); t.note(await st()); } const b2 = await st(); t.ok(b2.v.length === 1 && !b2.v[0][0] && b2.v[0][2] >= 1190, 'video phát, bung toàn màn hình', b2); await t.shot('-chieu');
    await p.k('g'); await page.waitForSelector('.show-grid'); await page.locator('.sg-item').nth(11).click(); await page.waitForTimeout(400); const c2 = await st(); t.ok(c2.s === 'Trang 12' && !c2.v.length && c2.a.length === 1 && !c2.a[0][0], 'lưới trang: sang 12, video dừng và gỡ khỏi trang', c2);
    await page.locator('.show-slide .sl-shape').filter({ hasText: 'Về 5' }).click(); await page.waitForTimeout(700); const d = await st(); t.ok(d.s === 'Trang 5' && d.v[0][1] < 1.2, 'liên kết về 5: video ở đầu', d); await page.keyboard.press('5'); await page.waitForTimeout(100); await p.k('g'); await page.locator('.sg-item').nth(0).click(); await page.waitForTimeout(500); const e = await st(); t.ok(e.s === 'Trang 1' && e.a.length === 1 && !e.a[0][0] && e.a[0][1] > d.a[0][1], 'về trang 1: vẫn một luồng nhạc, phát tiếp', e); await p.k('Escape'); await page.waitForTimeout(200); t.ok(await page.locator('.show audio, .show video').count() === 0, 'thoát: dừng hết');
    const f = await t.save(O + 'p03.pptx'); p.read(f); await p.open(f, 900); await p.pick(1); await p.k('F5'); await page.waitForSelector('.show-slide'); await page.waitForTimeout(1200); const g = await st(); t.ok(g.a.length === 1 && g.a[0][1] >= 10, 'mở lại: cắt, phát nền còn', g); await p.k('Escape');
  },
  p04: async (t) => {
    const { page, H } = t, p = P(t); await p.open(D + 'chieu40.pptx', 900); await page.evaluate(() => localStorage.setItem('poffice.showDual', '1')); await p.pick(4); await page.locator(H + ' .notes-pane .notes, ' + H + ' textarea.notes').first().fill('GHI CHÚ MẬT'); for (const n of [6, 9]) { await p.pick(n); await t.tab('Trình chiếu'); await t.btn('Ẩn trang'); }
    await p.pick(4); const [aud] = await Promise.all([page.context().waitForEvent('page'), p.k('Shift+F5')]); await aud.waitForSelector('.show .show-slide .slide', { timeout: 10000 }); await page.waitForSelector('.show.presenter .pv-notes'); t.ok(!(await aud.locator('body').innerText()).includes('MẬT') && (await page.locator('.pv-notes').innerText()).includes('MẬT'), 'ghi chú chỉ ở màn người thuyết trình'); const pt = () => page.$eval('.pv-top', (e) => e.innerText.match(/Trang (\d+)/)[1]); const ti = () => aud.evaluate(() => document.querySelector('.show-slide [data-ph="title"]')?.innerText.trim());
    await p.k('Control+p'); const b = await page.locator('.pv .show-slide').boundingBox(); await page.mouse.move(b.x + b.width * .25, b.y + b.height * .5); await page.mouse.down(); await page.mouse.move(b.x + b.width * .75, b.y + b.height * .6, { steps: 8 }); await page.mouse.up(); await page.waitForTimeout(300); const rel = (pg, q) => pg.evaluate((q) => { const s = document.querySelector('.show-slide').getBoundingClientRect(), e = document.querySelector(q)?.getBoundingClientRect(); return e && [(e.left - s.left) / s.width, (e.top - s.top) / s.height, (e.right - s.left) / s.width].map((x) => +x.toFixed(3)); }, q); const r1 = await rel(page, '.show-slide polyline, .show-slide svg path'), r2 = await rel(aud, '.show-slide polyline, .show-slide svg path'); t.ok(r1 && J(r1) === J(r2) || r1?.every((x, i) => Math.abs(x - r2[i]) < .004), 'nét bút trùng vị trí ở hai màn hình', [r1, r2]); await p.k('e'); await page.waitForTimeout(200); t.ok(!(await rel(aud, '.show-slide polyline')), 'E xóa hết nét');
    await p.k('Control+l'); await page.mouse.move(b.x + b.width * .4, b.y + b.height * .4); await page.waitForTimeout(200); const l1 = await rel(page, '.laser'), l2 = await rel(aud, '.laser'); t.ok(l1 && l1.every((x, i) => i === 2 || Math.abs(x - l2[i]) < .02), 'laser trùng vị trí', [l1, l2]);
    for (const [k, c] of [['b', 'black'], ['w', 'white']]) { await p.k(k); await aud.waitForSelector('.show-screen.' + c, { timeout: 3000 }); t.ok(await page.locator('.show-screen').count() === 0 && await page.locator('.pv-notes').isVisible() && await page.locator('.pv-screen.' + c).count() === 1, k + ': chỉ che khán giả'); if (k === 'b') await t.shot('-den'); await p.k(k); await aud.waitForSelector('.show-screen', { state: 'detached', timeout: 3000 }); }
    await p.k('Escape'); await p.k('6', 'Enter'); await page.waitForTimeout(250); t.ok(await pt() === '6' && /6/.test(await ti()), 'gõ 6 + Enter: vào trang ẩn', [await pt(), await ti()]); await p.k('ArrowRight'); t.ok(await pt() === '7', 'tiếp theo là 7', await pt()); await p.k('9', 'Enter'); await page.waitForTimeout(150); t.ok(await pt() === '9'); await p.k('ArrowLeft'); t.ok(await pt() === '8', 'lùi từ 9 về 8', await pt()); await p.k('g'); await page.waitForTimeout(200); t.ok(await page.locator('.sg-item').count() === 40 && await page.locator('.sg-item.hid').count() === 2, 'lưới: đủ 40 trang, trang ẩn mờ'); await t.shot('-luoi'); await p.k('Escape'); await p.k('Escape'); await page.waitForSelector('.show', { state: 'detached' }); await page.evaluate(() => localStorage.removeItem('poffice.showDual'));
  },
  p05: async (t) => {
    const { page, H } = t, p = P(t);
    t.py(`
import sys
from pptx import Presentation
from pptx.util import Inches,Pt
from pptx.dml.color import RGBColor
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
pr=Presentation(); pr.slide_width=Inches(13.333); pr.slide_height=Inches(7.5)
for k in range(7):
    s=pr.slides.add_slide(pr.slide_layouts[1 if k else 5]); s.background.fill.solid(); s.background.fill.fore_color.rgb=RGBColor(10,20,60); s.shapes.title.text='Trang tối %d'%(k+1); s.shapes.title.text_frame.paragraphs[0].runs[0].font.color.rgb=RGBColor(255,255,255)
    if k:
        tf=s.placeholders[1].text_frame; tf.text='Cấp một'; 
        for lv in (1,2): q=tf.add_paragraph(); q.text='Cấp %d'%(lv+1); q.level=lv
        for q in tf.paragraphs:
            for r in q.runs: r.font.color.rgb=RGBColor(255,255,255)
    s.notes_slide.notes_text_frame.text='Ghi chú trang %d'%(k+1)
s=pr.slides[0]; tb=s.shapes.add_table(4,3,Inches(.5),Inches(2),Inches(5),Inches(3)).table
for r in range(4):
    for c in range(3): tb.cell(r,c).text='%d-%d'%(r,c)
d=CategoryChartData(); d.categories=['T1','T2','T3','T4']; d.add_series('Thu',(4,7,-2,9)); d.add_series('Chi',(3,5,6,2)); ch=s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED,Inches(6),Inches(2),Inches(6.5),Inches(4.5),d).chart; ch.plots[0].has_data_labels=True; ch.has_legend=True
pr.save(sys.argv[1])`, D + 'p05.pptx'); await p.open(D + 'p05.pptx'); const id = (await p.sh()).at(-1).id; await p.click(id); await t.tab('Thiết kế biểu đồ'); const types = await page.$$eval(H + ' .ribbon .gal-item', (l) => l.map((e) => e.innerText.trim())); t.note(types); const svg = () => page.$eval(`${p.ST} [data-sh="${id}"] svg`, (e) => e.outerHTML.length + '|' + e.querySelectorAll('text').length);
    const data = async () => { await t.btn('Sửa dữ liệu').catch(async () => t.note(await page.$$eval(H + ' .ribbon button', (l) => l.map((e) => e.innerText.trim())))); await page.waitForSelector('.dlg table'); const d = await page.$$eval('.dlg table input', (l) => l.map((e) => e.value)); await page.keyboard.press('Escape'); await page.waitForTimeout(100); return d; }; const d0 = await data(), v0 = await svg();
    for (let k = 0; k < 3; k++) for (const ty of [...types, 'Tròn', 'Phân tán', 'Tròn']) await gal(t, ty); await page.waitForTimeout(100); t.ok(J(await data()) === J(d0), 'đổi 33 lần: bảng số liệu còn nguyên', await data()); await gal(t, 'Phân tán'); t.ok(J(await data()) === J(d0), 'ở Phân tán: số liệu còn'); await gal(t, types[0]); await page.waitForTimeout(80); t.ok(await svg() === v0, 'về Cột: giống ban đầu', [v0, await svg()]); await p.esc();
    await p.k('Control+p'); await page.waitForSelector('select:has(option[value="h6"])'); const S = page.locator('select:has(option[value="h6"])'); t.note(await page.$$eval('.backstage select', (l) => l.map((s) => [s.ariaLabel, ...[...s.options].map((o) => o.text)].join(' / ').slice(0, 200))));
    for (const m of ['mau', 'den']) { if (m === 'den') { await page.locator('[aria-label="Màu in"]').first().click(); await page.waitForTimeout(100); await page.getByText(/^In đen trắng|^Đen trắng/).first().click(); await page.waitForTimeout(100); } for (const k of ['full', 'h6', 'notes', 'outline']) { await S.selectOption(k); await page.waitForTimeout(600); await t.shot('-' + m + '-' + k); } }
    await page.keyboard.press('Escape'); const f = await t.save(O + 'p05.pptx'); const j = p.read(f); const c = j.sl[0].sh.find((x) => x.ch); t.ok(J(c.ch[1]) === J([['Thu', [4, 7, -2, 9]], ['Chi', [3, 5, 6, 2]]]), 'tệp: số liệu đủ', c.ch);
  },
});
