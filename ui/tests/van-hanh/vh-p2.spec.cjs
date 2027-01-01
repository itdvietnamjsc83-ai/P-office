const kb = require('./lib/kb.cjs'), P = require('./lib/kbp.cjs');
const D = '/tmp/kb/d/', O = '/tmp/kb/out/';
const labels = (t) => t.page.$$eval(t.H + ' .ribbon button, ' + t.H + ' .ribbon input, ' + t.H + ' .ribbon select', (l) => l.map((e) => e.querySelector('.rb-label')?.textContent || e.getAttribute('aria-label') || e.title.split('\n')[0]).filter(Boolean).join(' | '));
const tabs = (t) => t.page.$$eval(t.H + ' nav.tabs button.tab', (l) => l.map((e) => e.textContent.trim()));
module.exports = kb({
  '038': async (t) => {
    const { page, H } = t, p = P(t);
    await t.go('slide'); await t.caret('Trang mới', 'Tiêu đề và nội dung'); await page.waitForTimeout(150);
    const long = 'Báo cáo tổng hợp tình hình thực hiện nhiệm vụ chuyển đổi số, bảo đảm an toàn thông tin và phát triển hạ tầng dùng chung năm 2026';
    await p.type('title', long); await p.ph('body').click();
    const L = ['Cấp một: Kết quả chính', 'Cấp hai: 中文 日本語 한국어', 'Cấp ba: Ελληνικά Русский ≥ 95 % ± 2 °C', 'Cấp bốn: Đường dây ½ ¾ → √ €'];
    for (let i = 0; i < 4; i++) { if (i) { await page.keyboard.press('Enter'); await page.keyboard.press('Tab'); } await page.keyboard.insertText(L[i]); await page.waitForTimeout(40); }
    await page.keyboard.press('Enter'); await p.k('Shift+Tab', 'Shift+Tab', 'Shift+Tab'); await page.keyboard.insertText('Quay lại cấp một');
    const paras = () => page.$$eval(p.ST + ' [data-ph="body"] .rt-p', (l) => l.map((e) => ({ t: e.innerText.trim(), bu: e.dataset.bu, x: Math.round(document.createRange && (() => { const r = document.createRange(); r.selectNodeContents(e); return r.getClientRects()[0]?.left; })()), fs: getComputedStyle(e.querySelector('span') ?? e).fontSize })));
    let q = await paras(); t.ok(q.length === 5 && q[0].x < q[1].x && q[1].x < q[2].x && q[2].x < q[3].x && Math.abs(q[4].x - q[0].x) < 1, 'Tab/Shift+Tab: 4 cấp thụt dần, dòng cuối về cấp một', q);
    // tiêu đề dài không tràn
    const over = await page.$eval(p.ST + ' [data-ph="title"]', (e) => [e.scrollHeight, e.clientHeight, e.scrollWidth, e.clientWidth]); t.ok(over[0] <= over[1] + 2 && over[2] <= over[3] + 1, 'tiêu đề dài không tràn khung', over); await t.shot('-a');
    // định dạng đúng vùng: chọn "Kết quả" ở dòng 1
    await t.tab('Trang đầu');
    const selWord = (w) => page.evaluate(([S, w]) => { const r = document.querySelector(S + ' [data-ph="body"]'); const tw = document.createTreeWalker(r, 4); let n; while ((n = tw.nextNode())) { const i = n.data.indexOf(w); if (i >= 0) { const g = document.createRange(); g.setStart(n, i); g.setEnd(n, i + w.length); const s = getSelection(); s.removeAllRanges(); s.addRange(g); return true; } } return false; }, [p.ST, w]);
    const css = (w) => page.evaluate(([S, w]) => { const r = document.querySelector(S + ' [data-ph="body"]'); const tw = document.createTreeWalker(r, 4); let n; while ((n = tw.nextNode())) if (n.data.includes(w)) { const c = getComputedStyle(n.parentElement); let u = ''; for (let e = n.parentElement; e && e !== r; e = e.parentElement) u += getComputedStyle(e).textDecorationLine; return { b: +c.fontWeight >= 600, i: c.fontStyle, u, f: c.fontFamily, s: c.fontSize, c: c.color }; } }, [p.ST, w]);
    await selWord('Kết quả'); await page.waitForTimeout(60); await t.btn('Đậm'); await t.btn('Nghiêng'); await t.btn('Gạch chân'); await page.locator(H + ' .ribbon select[title^="Phông"], ' + H + ' .ribbon select[aria-label="Phông"]').first().selectOption({ label: 'Times New Roman' }).catch(async () => t.note(await labels(t)));
    await page.waitForTimeout(100); const a = await css('Kết quả'), b = await css('chính'); t.ok(a.b && a.i === 'italic' && a.u.includes('underline') && /Times/.test(a.f), 'đậm, nghiêng, gạch chân, phông đúng vùng chọn', a); t.ok(!b.b && b.i === 'normal' && !b.u.includes('underline') && !/Times/.test(b.f), 'phần không chọn giữ nguyên', b);
    // chép định dạng sang "Quay lại"
    await selWord('Kết quả'); await page.waitForTimeout(50); await t.btn('Chép định dạng');
    const bx = await page.evaluate(([S]) => { const r = document.querySelector(S + ' [data-ph="body"]'); const tw = document.createTreeWalker(r, 4); let n; while ((n = tw.nextNode())) { const i = n.data.indexOf('Quay lại'); if (i >= 0) { const g = document.createRange(); g.setStart(n, i); g.setEnd(n, i + 8); const b = g.getBoundingClientRect(); return [b.left, b.right, b.top + b.height / 2]; } } }, [p.ST]);
    await page.mouse.move(bx[0] + 1, bx[2]); await page.mouse.down(); await page.mouse.move(bx[1], bx[2], { steps: 4 }); await page.mouse.up(); await page.waitForTimeout(120);
    const c = await css('Quay lại'); t.ok(c?.b && c.i === 'italic' && /Times/.test(c.f), 'Chép định dạng dán đúng', c);
    // căn
    await selWord('Cấp hai'); await t.btn('Căn giữa'); await page.waitForTimeout(50); await selWord('Quay'); await t.btn('Căn phải'); await page.waitForTimeout(80);
    const al = await page.$$eval(p.ST + ' [data-ph="body"] .rt-p', (l) => l.map((e) => getComputedStyle(e).textAlign)); t.ok(al[1] === 'center' && al[4] === 'right' && !['center', 'right'].includes(al[0]), 'căn đoạn chỉ tác động đoạn chọn', al);
    await p.esc(); q = await paras(); await t.shot('-b');
    await t.btn('Bố cục'); await t.item('Hai nội dung'); await page.waitForTimeout(200); const q2 = await paras(); t.ok(q2.map((x) => x.t).join('|') === q.map((x) => x.t).join('|') && q2[3].x > q2[2].x && (await css('Kết quả')).b, 'đổi bố cục: chữ, cấp, định dạng giữ nguyên', q2);
    await t.btn('Bố cục'); await t.item('Tiêu đề và nội dung'); await page.waitForTimeout(150);
    const f = await t.save(O + '038.pptx'); const j = p.read(f);
    const lv = JSON.parse(t.py(`
import sys,json
from pptx import Presentation
s=Presentation(sys.argv[1]).slides[1]
print(json.dumps([[p.level,str(p.alignment),[[r.text,r.font.bold,r.font.italic,str(r.font.underline),r.font.name] for r in p.runs]] for p in list(s.placeholders)[1].text_frame.paragraphs]))`, f)); t.ok(lv.map((x) => x[0]).join() === '0,1,2,3,0', 'tệp: cấp 0,1,2,3,0', lv.map((x) => x[0])); t.ok(lv.map((x) => x[2].map((r) => r[0]).join('')).join('|') === [...L, 'Quay lại cấp một'].join('|'), 'tệp: chữ đa ngôn ngữ nguyên vẹn', lv);
    await p.open(f); await p.pick(2); await page.waitForTimeout(100); const q3 = await paras(); t.ok(JSON.stringify(q3) === JSON.stringify(q), 'mở lại: vị trí, cỡ, cấp như cũ', q.map((a, i) => [JSON.stringify(a), JSON.stringify(q3[i])]).filter(([a, b]) => a !== b)); await t.shot('-c');
  },
  '039': async (t) => {
    const { page, H } = t, p = P(t);
    t.py(`
from PIL import Image, ImageDraw
import sys
for n,w,h,c in [('ngang',1600,500,(200,60,60)),('doc',400,1200,(60,160,60)),('vuong',600,600,(60,60,200))]:
    im=Image.new('RGB',(w,h),c); d=ImageDraw.Draw(im); d.ellipse([w/2-150,h/2-150,w/2+150,h/2+150],fill=(255,255,255)); im.save('/tmp/kb/d/a-%s.png'%n)`);
    await t.go('slide'); await t.caret('Trang mới', 'Trống'); await page.waitForTimeout(150); await t.tab('Chèn');
    const [fc] = await Promise.all([page.waitForEvent('filechooser'), t.btn('Ảnh')]); await fc.setFiles(['ngang', 'doc', 'vuong'].map((n) => D + `a-${n}.png`)); await page.waitForTimeout(500);
    let S = await p.sh(); t.ok(S.length === 3, 'chèn 3 ảnh một lần', S); const ra = S.map((x) => +(x.w / x.h).toFixed(2)); t.ok(Math.abs(ra[0] - 3.2) < .03 && Math.abs(ra[1] - .333) < .02 && Math.abs(ra[2] - 1) < .02, 'ảnh giữ tỷ lệ', ra);
    await p.empty(); await t.btn('Hình khối'); await page.waitForTimeout(150); await t.shot('-thu-vien'); t.ok(await page.locator('.pop-menu .shape-ic').count() > 40, 'thư viện Hình khối'); await page.keyboard.press('Escape');
    await t.tab('Trang đầu'); await p.empty();
    for (const s of ['Hình chữ nhật', 'Hình elip', 'Hình chữ nhật']) { await t.btn(s); await page.keyboard.press('Enter'); await page.waitForTimeout(120); }
    S = await p.sh(); t.ok(S.length === 6, 'chèn 3 hình', S.length); const [n1, n2, n3] = S.slice(3).map((x) => x.id);
    // đặt vị trí bằng kéo
    const dragTo = async (id, x, y) => { const s = (await p.sh()).find((k) => k.id === id); const b = await page.locator(p.ST).boundingBox(), k = b.width / 960; const [cx, cy] = await p.c(id); await p.empty(); await p.drag(cx, cy, (x - s.x) * k, (y - s.y) * k, 'Alt'); };
    await dragTo(n3, 640, 330); await dragTo(n2, 300, 300); await dragTo(n1, 60, 350); S = await p.sh(); t.note(S.slice(3));
    for (const [id, tx] of [[n1, 'Đầu vào'], [n2, 'Xử lý'], [n3, 'Kết quả']]) { await p.click(id); await page.keyboard.type('X'); await page.keyboard.press('Backspace'); await page.keyboard.type(tx); await p.esc(); }
    S = await p.sh(); t.ok(S.slice(3).map((x) => x.t).join() === 'Đầu vào,Xử lý,Kết quả', 'gõ chữ vào hình', S.slice(3).map((x) => x.t));
    await p.empty(); await p.click(n1); await p.click(n2, 'Shift'); await p.click(n3, 'Shift'); t.ok((await p.sh()).filter((x) => x.sel).length === 3, 'Shift chọn 3');
    t.note(await tabs(t)); await t.btn('Sắp xếp'); t.note(await t.items()); await page.keyboard.press('Escape');
    const sub = async (...n) => { await t.btn('Sắp xếp'); for (const i of n) { const b = page.locator('.pop-menu button').filter({ hasText: i }); const e = i === 'Căn' ? b.first() : b.last(); await e.hover(); await e.click(); await page.waitForTimeout(80); } await page.waitForTimeout(100); };
    await sub('Căn', 'Căn chính giữa theo chiều dọc'); let q = (await p.sh()).slice(3); t.ok(new Set(q.map((x) => Math.round(x.y + x.h / 2))).size === 1, 'căn giữa theo chiều dọc', q);
    await sub('Căn', 'Dàn đều ngang'); q = (await p.sh()).slice(3); t.ok(Math.abs((q[1].x - q[0].x - q[0].w) - (q[2].x - q[1].x - q[1].w)) <= 1.01, 'dàn đều ngang', q);
    await p.k('Control+g'); S = await p.sh(); t.ok(S.length === 4, 'nhóm 3 hình thành 1', S.length); const g = S[3].id; const kid = () => page.$$eval(`${p.ST} [data-sh="${g}"] *`, (l) => l.length);
    const k0 = S[3]; await p.k('ArrowRight', 'ArrowRight', 'ArrowDown'); S = await p.sh(); t.ok(S[3].x > k0.x && S[3].y > k0.y && S[3].w === k0.w, 'nhóm dời cùng nhau bằng phím mũi tên', [k0, S[3]]);
    // kéo tay cầm nhóm: co đều
    const h = await page.locator(`${p.ST} [data-sh="${g}"] .handle, ${H} .slide-stage .handle`).count(); t.ok(h >= 8, 'nhóm có 8 tay cầm', h); await t.shot('-a');
    await sub('Đưa xuống dưới cùng'); t.ok((await p.sh())[0].id === g, 'đưa nhóm xuống dưới cùng');
    await p.k('F5'); await page.waitForSelector('.show-slide'); await p.k('End'); await page.waitForTimeout(300); await t.shot('-chieu'); await p.k('Escape');
    const f = await t.save(O + '039.pptx'); let j = p.read(f); const sh = j.sl[1].sh; t.ok(sh.length === 4 && sh[0].kids?.map((x) => x.tx).join() === 'Đầu vào,Xử lý,Kết quả', 'tệp: nhóm ở dưới cùng, 3 hình', sh.map((x) => x.n));
    t.ok(sh.slice(1).every((x, i) => Math.abs(x.b[2] / x.b[3] - [3.2, 1 / 3, 1][i]) < .03), 'tệp: tỷ lệ ảnh', sh.map((x) => x.b));
    await p.open(f); await p.pick(2); await t.tab('Trang đầu'); await t.btn('Ngăn Chọn'); await page.locator(H + ' .sel-pane .sel-item input').nth(3).click(); await page.locator(H + ' .sel-pane .sel-item').nth(3).click(); const q0 = await p.sh(); await sub('Bỏ nhóm'); S = await p.sh(); t.ok(S.length === 6 && S.slice(0, 3).map((x) => x.t).join() === 'Đầu vào,Xử lý,Kết quả', 'mở lại, bỏ nhóm: 3 hình đúng chữ', S); t.ok(Math.abs(S[0].x - q0[0].x) < 1 && Math.abs(S[2].x + S[2].w - q0[0].x - q0[0].w) < 1, 'bỏ nhóm: vị trí không nhảy'); await t.shot('-b');
  },
  '041': async (t) => {
    const { page, H } = t, p = P(t);
    t.py(`
import sys
from pptx import Presentation
from pptx.util import Inches, Emu
pr = Presentation(); pr.slide_width = Inches(13.333); pr.slide_height = Inches(7.5)
s = pr.slides.add_slide(pr.slide_layouts[5]); s.shapes.title.text = 'Đổi khổ'
s.shapes.add_picture('/tmp/kb/d/a-vuong.png', 0, Inches(5.5), Inches(2), Inches(2)).name = 'Ảnh mép'
t = s.shapes.add_table(4, 3, Inches(7.3), Inches(2), Inches(6), Inches(2)); t.name = 'Bảng'
for r in range(4):
    for c in range(3): t.table.cell(r, c).text = 'r%dc%d' % (r, c)
g = s.shapes.add_group_shape(); g.name = 'Sơ đồ'
for k in range(3): g.shapes.add_shape(9, Inches(3 + k*1.3), Inches(5.6), Inches(1), Inches(1)).text = 'g%d' % k
s.shapes.add_movie('tests/fixtures/media/clip.webm' if False else sys.argv[2], Inches(3), Inches(2), Inches(4), Inches(2.25), mime_type='video/webm').name = 'Video'
s2 = pr.slides.add_slide(pr.slide_layouts[1]); s2.shapes.title.text = 'Trang 2'; s2.placeholders[1].text = 'Nội dung'
pr.save(sys.argv[1])`, D + 'kho.pptx', t.sh('bash', ['-c', 'ls tests/fixtures/media/clip.webm tests/fixtures/clip.webm 2>/dev/null | head -1']).trim());
    const dlg = async (label, fit, w, h) => { await t.tab('Thiết kế'); await t.btn('Kích thước trang chiếu'); await page.locator('.dlg select').selectOption(label === 'custom' ? 'custom' : { label }); if (w) { await page.locator('.dlg input').nth(0).fill(w); await page.locator('.dlg input').nth(1).fill(h); } await page.locator('.dlg label').filter({ hasText: fit ? 'Co giãn' : 'Phóng to' }).click(); await page.click('.dlg button.primary'); await page.waitForTimeout(250); };
    const chk = async (f, W, Hh, m, inside) => { const j = p.read(f); t.ok(Math.abs(j.w - W) < .02 && Math.abs(j.h - Hh) < .02, `${m}: khổ ${W}×${Hh} cm`, [j.w, j.h]); const s = Object.fromEntries(j.sl[0].sh.map((x) => [x.n, x.b])); const r = (n) => +(s[n][2] / s[n][3]).toFixed(2); t.ok(Math.abs(r('Ảnh mép') - 1) < .02 && Math.abs(r('Video') - 1.78) < .03, `${m}: ảnh, video không méo`, s); const kd = j.sl[0].sh.find((x) => x.n === 'Sơ đồ').kids; t.note([m, s]); if (inside) t.ok(Object.values(s).every((b) => b[0] >= -1 && b[1] >= -1 && b[0] + b[2] <= W / 2.54 * 72 + 1.5 && b[1] + b[3] <= Hh / 2.54 * 72 + 2), `${m}: mọi đối tượng nằm trong trang`, s); t.ok(kd.length === 3, m + ': sơ đồ còn 3 nút'); return s; };
    await p.open(D + 'kho.pptx'); await dlg('Chuẩn (4:3)', true); await t.shot('-43'); let f = await t.save(O + '041a.pptx'); await chk(f, 25.4, 19.05, '4:3 co giãn', true);
    await p.k('Control+z'); await page.waitForTimeout(200); f = await t.save(O + '041a2.pptx'); const u = p.read(f); t.ok(Math.abs(u.w - 33.867) < .02, 'Hoàn tác về khổ cũ', u.w); const o = p.read(D + 'kho.pptx'); t.ok(JSON.stringify(u.sl[0].sh.map((x) => x.b)) === JSON.stringify(o.sl[0].sh.map((x) => x.b)), 'Hoàn tác: vị trí như tệp gốc', [u.sl[0].sh.map((x) => x.b), o.sl[0].sh.map((x) => x.b)]);
    await dlg('Chuẩn (4:3)', false); f = await t.save(O + '041b.pptx'); await chk(f, 25.4, 19.05, '4:3 phóng to', false); await t.shot('-43max');
    await p.open(f); await dlg('custom', true, '21', '29,7'); f = await t.save(O + '041c.pptx'); await chk(f, 21, 29.7, 'A4 dọc', false); await t.shot('-a4');
    await p.open(f); await t.tab('Thiết kế'); await t.btn('Kích thước trang chiếu'); t.note(await page.$$eval('.dlg input', (l) => l.map((e) => e.value))); await page.keyboard.press('Escape');
    // quay về 16:9 rồi mở lại nhiều lần
    await dlg('Màn hình rộng (16:9)', true); let prev; for (let i = 0; i < 4; i++) { f = await t.save(O + `041d${i}.pptx`); const j = p.read(f); const k = JSON.stringify([j.w, j.h, j.sl]); if (prev) t.ok(k === prev[0] && Math.abs(j.size - prev[1]) < 400, `lưu–mở lại lần ${i}: không trôi`, [j.size, prev[1]]); prev = [k, j.size]; await p.open(f); }
    await t.shot('-169');
  },
});
