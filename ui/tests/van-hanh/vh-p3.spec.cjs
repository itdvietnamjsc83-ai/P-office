const kb = require('./lib/kb.cjs'), P = require('./lib/kbp.cjs');
const D = '/tmp/kb/d/', O = '/tmp/kb/out/';
const sel = (t, l) => t.page.locator(`${t.H} .ribbon select[aria-label="${l}"], ${t.H} .ribbon select[title^="${l}"]`).first();
const gal = (t, l) => t.page.locator(`${t.H} .ribbon .gal-item`).filter({ hasText: l }).first().click();
module.exports = kb({
  '040': async (t) => {
    const { page, H } = t, p = P(t);
    const run = async (first, tag) => {
      const css = (k) => page.evaluate(([S, k]) => { const e = document.querySelector(S + ` [data-ph="${k}"] .rt-p span`) ?? document.querySelector(S + ` [data-ph="${k}"] .rt-p`); const c = getComputedStyle(e); return [c.fontFamily.split(',')[0].replace(/"/g, ''), c.fontSize, c.color]; }, [p.ST, k]);
      const t0 = await css('title'), b0 = (await p.ph('body').innerText()).trim();
      await t.tab('Xem'); await t.btn('Slide Master'); await page.waitForTimeout(150); await page.locator(H + ' .mthumb.root').click();
      await page.locator(H + ' .ribbon select[title^="Phông tiêu đề"], ' + H + ' .ribbon select[aria-label="Phông tiêu đề"]').first().selectOption({ label: 'Georgia' }).catch(async () => page.locator(H + ' .ribbon select').first().selectOption({ label: 'Times New Roman' }));
      await t.btn('Màu nền'); await page.locator('.pop-menu .pm-sw').nth(4).click(); await page.waitForTimeout(100);
      // kéo tiêu đề của Master xuống 20 px
      const mph = page.locator(H + ' .slide-stage .mph').first(); const b = await mph.boundingBox(); await page.mouse.move(b.x + 80, b.y + 10); await page.mouse.down(); await page.mouse.move(b.x + 80, b.y + 22); await page.mouse.move(b.x + 80, b.y + 25); await page.mouse.up(); await page.waitForTimeout(80); await t.shot('-master' + tag);
      // bố cục: thêm, nhân bản, đổi tên, chèn chỗ giữ chỗ
      const n0 = await page.locator(H + ' .mthumb:not(.root)').count(); await t.btn('Chèn bố cục'); await page.waitForTimeout(80); await t.btn('Đổi tên'); await page.locator('.dlg input').fill('Bố cục của tôi'); await page.click('.dlg button.primary');
      await t.btn('Chèn chỗ giữ chỗ'); await t.item('Nội dung'); await page.waitForTimeout(60); await t.btn('Chèn chỗ giữ chỗ'); await t.item('Ảnh'); await page.waitForTimeout(60); t.ok(await page.locator(H + ' .slide-stage .mph').count() === 3, tag + 'bố cục mới có 3 chỗ giữ chỗ', await page.locator(H + ' .slide-stage .mph').count());
      await t.btn('Nhân bản bố cục'); await page.waitForTimeout(80); t.ok(await page.locator(H + ' .mthumb:not(.root)').count() === n0 + 2, tag + 'thêm + nhân bản bố cục');
      await t.btn('Đóng chế độ xem mẫu'); await page.waitForTimeout(200);
      const t1 = await css('title'); t.ok(t1[0] !== t0[0], tag + 'trang cũ đổi phông tiêu đề theo Master', [t0, t1]); t.ok((await p.ph('body').innerText()).trim() === b0, tag + 'nội dung trang cũ giữ nguyên');
      await t.tab('Trang đầu'); await t.caret('Trang mới', 'Bố cục của tôi'); await page.waitForTimeout(150); await p.type('title', 'Trang theo bố cục mới'); await p.type('body', 'Nội dung mới'); await p.esc(); const t2 = await css('title'); t.ok(t2[0] === t1[0] && t2[2] === t1[2], tag + 'trang mới kế thừa nhận diện', t2); t.ok(await page.locator(p.ST + ' .sl-pic').count() === 1, tag + 'có chỗ thêm ảnh');
      await p.pick(first); await t.btn('Bố cục'); await t.item('Bố cục của tôi'); await page.waitForTimeout(150); t.ok((await p.ph('body').innerText()).trim() === b0, tag + 'áp bố cục mới cho trang cũ: nội dung còn'); await t.shot(tag);
      const bg = await page.$eval(p.ST, (e) => getComputedStyle(e).backgroundColor);
      const snap = () => page.$$eval(H + ' .thumbs .thumb .slide', (l) => l.map((e) => [getComputedStyle(e).backgroundColor, ...[...e.querySelectorAll('.sl-ph')].map((x) => [x.dataset.ph, x.style.left, x.style.top, x.style.width, x.innerText.trim(), getComputedStyle(x.querySelector('.rt-p span') ?? x).fontFamily.split(',')[0], getComputedStyle(x.querySelector('.rt-p span') ?? x).fontSize].join('|'))]));
      const a = await snap(); const f = await t.save(O + '040' + tag + '.pptx'); const j = p.read(f); t.ok(j.lay.includes('Bố cục của tôi') && j.lay.includes('Bố cục của tôi (bản sao)'), tag + 'tệp có bố cục mới', j.lay); t.ok(j.sl[first - 1].lay === 'Bố cục của tôi', tag + 'trang dùng bố cục mới', j.sl[first - 1].lay);
      await p.open(f, 900); const c = await snap(); const df = a.map((x, i) => [i + 1, x.filter((v) => !c[i]?.includes(v)), c[i]?.filter((v) => !x.includes(v))]).filter((x) => x[1].length || x[2]?.length); t.ok(!df.length, tag + 'mở lại: mọi trang giống hệt', df.slice(0, 3)); await t.shot(tag + '-lai');
    };
    await t.go('slide'); await t.caret('Trang mới', 'Tiêu đề và nội dung'); await page.waitForTimeout(100); await p.type('title', 'Trang cũ'); await p.type('body', 'Nội dung cũ'); await p.esc(); await run(2, '-moi');
    t.py(`
import sys
from pptx import Presentation
pr=Presentation()
for i in range(4):
    s=pr.slides.add_slide(pr.slide_layouts[1]); s.shapes.title.text='Tệp %d'%(i+1); s.placeholders[1].text='Dòng %d'%(i+1)
pr.save(sys.argv[1])`, D + 'mau4.pptx'); await p.open(D + 'mau4.pptx'); await p.pick(2); await run(2, '-tep');
  },
  '042': async (t) => {
    const { page, H } = t, p = P(t); await p.open(D + 'trinh43.pptx'); await t.tab('Chuyển tiếp');
    const T = [['Mờ dần', '', '0,50'], ['Đẩy', 'Từ dưới', '1,00'], ['Quét', 'Từ trái', '0,25'], ['Thu phóng', '', '3,00'], ['Tách', '', '1,50'], ['Che', 'Từ trên', '2,00'], ['Hiện ra', '', '0,75']];
    for (let i = 0; i < T.length; i++) { await p.pick(i + 1); await gal(t, T[i][0]); if (T[i][1]) { await t.btn('Tùy chọn hiệu ứng'); await t.item(T[i][1]); } await sel(t, 'Thời lượng (giây)').selectOption(T[i][2]); }
    await p.pick(4); await sel(t, 'Tự chuyển sau (giây)').selectOption('2'); await page.locator(H + ' .ribbon label, ' + H + ' .ribbon button').filter({ hasText: 'Khi bấm chuột' }).first().click();
    await t.shot('-a'); const f = await t.save(O + '042.pptx'); let j = p.read(f); t.note(j.sl.slice(0, 8).map((s) => s.tr));
    const X = t.py(`
import zipfile,re,sys,json
z=zipfile.ZipFile(sys.argv[1]); print(json.dumps([(re.findall(r'<p:transition.*?</p:transition>|<p:transition[^>]*/>',z.read('ppt/slides/slide%d.xml'%i).decode()) or [''])[0] for i in range(1,9)]))`, f); t.note(X);
    await p.open(f); await t.tab('Chuyển tiếp'); const got = []; for (let i = 0; i < T.length; i++) { await p.pick(i + 1); got.push([await page.locator(H + ' .ribbon .gal-item.on, ' + H + ' .ribbon .gal-item.active').first().innerText().catch(() => '?'), await sel(t, 'Thời lượng (giây)').inputValue()]); }
    t.ok(got.every((g, i) => g[0].trim() === T[i][0] && g[1] === T[i][2]), 'mở lại: kiểu và thời lượng từng trang đúng', got);
    await p.pick(4); t.ok(await sel(t, 'Tự chuyển sau (giây)').inputValue() === '2', 'tự chuyển sau 2 giây còn');
    // trình chiếu từ trang 4: bấm chuột không chuyển, 2 giây tự chuyển
    await p.k('Shift+F5'); await page.waitForSelector('.show-slide'); const num = () => page.evaluate(() => document.querySelector('.show-slide')?.innerText.slice(0, 60)); const a4 = await num(); await page.waitForTimeout(400); await page.mouse.click(800, 450); await page.waitForTimeout(600); t.ok(await num() === a4, 'tắt "Khi bấm chuột": bấm không chuyển'); 
    const t0 = Date.now(); await page.waitForFunction((a) => document.querySelector('.show-slide')?.innerText.slice(0, 60) !== a, a4, { timeout: 8000 }); t.note('tự chuyển sau thêm ' + (Date.now() - t0) + ' ms'); 
    const an = await page.$eval('.show-slide', (e) => getComputedStyle(e).animationName + ' ' + getComputedStyle(e).animationDuration); t.ok(/1\.5s/.test(an) && /split/.test(an), 'trang 5 vào bằng Tách 1,5 giây', an); await p.k('Escape');
    // áp dụng tất cả rồi đặt riêng một trang
    await p.pick(1); await t.btn('Áp dụng cho tất cả'); await p.pick(3); await gal(t, 'Không'); const f2 = await t.save(O + '042b.pptx'); j = p.read(f2); t.ok(j.sl.every((s, i) => i === 2 ? !s.tr.length : s.tr[0] === 'fade'), 'áp dụng tất cả, trang 3 giữ riêng', j.sl.map((s) => s.tr));
  },
  '043': async (t) => {
    const { page, H } = t, p = P(t);
    t.py(`
import sys
from pptx import Presentation
from pptx.util import Inches
pr=Presentation(); pr.slide_width=Inches(13.333); pr.slide_height=Inches(7.5); s=pr.slides.add_slide(pr.slide_layouts[6])
for i,n in enumerate('ABCDEF'):
    x=s.shapes.add_shape(1,Inches(2+i*1.2),Inches(1.5+i*.6),Inches(2.4),Inches(1.6)); x.text=n; x.name='Hình '+n
s=pr.slides.add_slide(pr.slide_layouts[1]); s.shapes.title.text='Trang 2'; s.placeholders[1].text='Một\\nHai\\nBa'
pr.save(sys.argv[1])`, D + 'anim.pptx'); await p.open(D + 'anim.pptx'); await t.tab('Hiệu ứng');
    const ids = (await p.sh()).map((x) => x.id); const E = [['Bay vào', 'Khi bấm', '0,50'], ['Thu phóng', 'Cùng hiệu ứng trước', '1,00'], ['Mờ dần', 'Sau hiệu ứng trước', '0,25'], ['Nảy lên', 'Khi bấm', '2,00'], ['Phóng to', 'Sau hiệu ứng trước', '0,50'], ['Bay ra', 'Khi bấm', '0,75']];
    for (let i = 0; i < 6; i++) { const b = await page.locator(`${p.ST} [data-sh="${ids[i]}"]`).boundingBox(); await page.mouse.click(b.x + 8, b.y + 8); await gal(t, E[i][0]); await sel(t, 'Bắt đầu').selectOption({ label: E[i][1] }); await sel(t, 'Thời lượng (giây)').selectOption(E[i][2]); }
    await t.btn('Ngăn hiệu ứng'); await page.waitForTimeout(100); const pane = () => page.$$eval(H + ' .pane.right [draggable], ' + H + ' .pane.right .anim-item', (l) => l.map((e) => e.innerText.replace(/\s+/g, ' ').trim())); t.note(await pane()); await t.shot('-a');
    const badge = () => page.$$eval(p.ST + ' .fx-badge', (l) => l.map((e) => e.parentElement.innerText.trim()[0] + e.textContent)); t.note(await badge());
    // chuyển hiệu ứng F lên trước
    const bf = await page.locator(`${p.ST} [data-sh="${ids[5]}"]`).boundingBox(); await page.mouse.click(bf.x + bf.width - 8, bf.y + bf.height - 8); await t.btn('Chuyển lên trước'); await page.waitForTimeout(80); await t.btn('Chuyển xuống sau'); await page.waitForTimeout(80);
    await t.btn('Xem trước'); await page.waitForTimeout(500); t.ok(await page.$$eval(p.ST + ' .sl-shape', (l) => l.filter((e) => getComputedStyle(e).animationName !== 'none').length) >= 5, 'xem trước: các hình có hiệu ứng chạy'); await page.waitForTimeout(300); await p.k('Escape');
    await page.waitForSelector(p.ST + ' .sl-shape .fx-badge', { timeout: 15000 });
    const f = await t.save(O + '043.pptx'); const j = p.read(f); t.ok(j.sl[0].tm, 'tệp có p:timing');
    const chk = async (tag) => { await p.pick(1); await p.k('F5'); await page.waitForSelector('.show-slide'); const op = () => page.$$eval('.show-slide .sl-shape', (l) => l.map((e) => e.innerText.trim()[0] + (+getComputedStyle(e).opacity > .5 ? 1 : 0)).join(' ')); await page.waitForTimeout(200); const o = [await op()]; for (let i = 0; i < 3; i++) { await p.k('ArrowRight'); await page.waitForTimeout(2300); o.push(await op()); } t.ok(o[0] === 'A0 B0 C0 D0 E1 F1' && o[1] === 'A1 B1 C1 D0 E1 F1' && o[2] === 'A1 B1 C1 D1 E1 F1' && o[3] === 'A1 B1 C1 D1 E1 F0', tag + ': thứ tự phát đúng', o); await p.k('ArrowRight'); await page.waitForTimeout(300); t.ok((await page.locator('.show-slide').innerText()).includes('Trang 2'), tag + ': hết hiệu ứng mới sang trang 2'); await p.k('Escape'); };
    await chk('trước khi lưu'); await p.open(f); await t.tab('Hiệu ứng'); await t.btn('Ngăn hiệu ứng'); await page.waitForTimeout(100); t.note(await pane()); await chk('mở lại');
  },
  '044': async (t) => {
    const { page, H } = t, p = P(t); await p.open(D + 'trinh80.pptx', 1000); const T0 = await p.titles(); await p.pick(3);
    await t.tab('Xem'); await t.btn('Trang ghi chú'); await page.waitForTimeout(100); const long = 'Ghi chú dài của trang ba. '.repeat(120); await page.locator(H + ' textarea.notes').fill(long); await t.shot('-ghichu');
    await t.btn('Sắp xếp trang'); await page.waitForTimeout(300); t.ok(await page.locator(H + ' .sorter .thumb').count() === 80, 'Sắp xếp trang: đủ 80'); await t.shot('-sapxep');
    const cell = (i) => page.locator(H + ' .sorter .thumb').nth(i - 1); const dt = await page.evaluateHandle(() => new DataTransfer()); await cell(3).click(); await cell(3).dispatchEvent('dragstart', { dataTransfer: dt }); const b = await cell(6).boundingBox(); await cell(6).dispatchEvent('drop', { dataTransfer: dt, clientX: b.x + b.width - 4, clientY: b.y + 9 }); await page.waitForTimeout(200);
    await cell(6).dblclick(); await page.waitForTimeout(300); const T1 = await p.titles(); t.ok(T1[5] === T0[2] && T1[2] === T0[3], 'kéo trang 3 về sau trang 6', T1.slice(0, 7)); t.ok(await p.cur() === 6, 'bấm đúp về chế độ Thường đúng trang', await p.cur());
    t.ok((await page.locator(H + ' .sl-notes textarea, ' + H + ' textarea').first().inputValue()) === long, 'ghi chú đi theo trang');
    // đổi chế độ xem không nhảy trang
    for (const v of ['Sắp xếp trang', 'Trang ghi chú', 'Thường', 'Sắp xếp trang', 'Thường']) { await t.btn(v); await page.waitForTimeout(80); } t.ok(await p.cur() === 6, 'đổi chế độ xem: vẫn ở trang 6', await p.cur());
    await t.btn('Chế độ đọc'); await page.waitForSelector('.show.windowed'); t.ok((await page.locator('.show-slide').innerText()).includes(T0[2].slice(0, 12)), 'Chế độ đọc mở đúng trang'); await p.k('Escape'); await page.waitForTimeout(100); t.ok(await p.cur() === 6, 'thoát đọc: vẫn trang 6');
    await t.btn('Đường lưới'); await t.btn('Đường căn'); t.ok(await page.locator(p.ST + ' .sl-grid').count() === 1 && await page.locator(p.ST + ' .sl-guide').count() === 2, 'lưới, đường căn'); await t.btn('Đường lưới'); await t.btn('Đường căn');
    const f = await t.save(O + '044.pptx'); const j = p.read(f); t.ok(j.sl[5].nt.trim() === long.trim() && j.sl[5].sh.some((x) => x.tx === T0[2]), 'tệp: ghi chú đúng trang', [j.sl[5].nt.length, long.length]);
  },
  '045': async (t) => {
    const { page, H } = t, p = P(t); await p.open(D + 'mau4.pptx'); await t.tab('Xem'); await t.btn('Slide Master'); await page.waitForTimeout(150);
    const en = async (l) => page.locator(`${H} .ribbon button:has(.rb-label:text-is("${l}"))`).first().isEnabled(); const n = () => page.locator(H + ' .mthumb:not(.root)').count(); const n0 = await n();
    t.ok(!(await en('Xóa bố cục')), 'bố cục đang dùng: nút Xóa mờ'); 
    await t.btn('Nhân bản bố cục'); await page.waitForTimeout(80); t.ok(await n() === n0 + 1 && await en('Xóa bố cục'), 'bản sao chưa dùng: xóa được'); await t.btn('Đổi tên'); await page.locator('.dlg input').fill('Tạm'); await page.click('.dlg button.primary'); await t.btn('Chèn chỗ giữ chỗ'); await t.item('Ảnh'); await t.btn('Xóa bố cục'); await page.waitForTimeout(80); t.ok(await n() === n0, 'xóa bố cục không dùng');
    await page.locator(H + ' .mthumb:not(.root)').nth(5).click(); await t.btn('Xóa bố cục'); t.ok(await n() === n0 - 1, 'xóa bố cục có sẵn không dùng'); await t.btn('Đóng chế độ xem mẫu'); 
    const f = await t.save(O + '045.pptx'); const j = p.read(f); const o = p.read(D + 'mau4.pptx'); t.ok(j.lay.length === n0 - 1 && JSON.stringify(j.sl) === JSON.stringify(o.sl), 'tệp: bớt 1 bố cục, 4 trang nguyên vẹn', [j.lay.length, n0]); await p.open(f); t.ok(await p.n() === 4, 'mở lại được');
  },
});
