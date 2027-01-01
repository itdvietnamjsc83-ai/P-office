const kb = require('./lib/kb.cjs'), kw = require('./lib/kbw.cjs');
const lorem = (n, a) => Array.from({ length: n }, (_, i) => `<p>${a} đoạn ${i + 1}. ${'Nội dung thuyết minh phương án kỹ thuật và tiến độ triển khai của gói thầu. '.repeat(4)}</p>`).join('');
const PNG = `import sys
from PIL import Image, ImageDraw
im=Image.new('RGBA',(800,400),(0,0,0,0)); d=ImageDraw.Draw(im); d.ellipse((50,50,750,350),fill=(30,120,200,255)); im.save(sys.argv[1])
Image.new('RGB',(300,600),(200,60,60)).save(sys.argv[2]); Image.new('RGB',(1600,900),(60,160,90)).save(sys.argv[3])`;
module.exports = kb({
  '005': async (t) => {
    const { page } = t, w = kw(t); t.py(PNG, '/tmp/kb/a1.png', '/tmp/kb/a2.png', '/tmp/kb/a3.png'); await t.go('writer');
    await w.set(`<p>Mở đầu báo cáo.</p>${lorem(8, 'Phần A')}<p>Hết.</p>`);
    const pic = async (at, f) => { await w.sel(at, 'end'); await t.tab('Chèn'); const c = page.locator(`${t.H} .ribbon .rb-split:has(.rb-label:text-is("Ảnh")) .rb-caret, ${t.H} .ribbon button[aria-label="Ảnh – tùy chọn"]`); await c.first().click(); await page.waitForTimeout(150); const [fc] = await Promise.all([page.waitForEvent('filechooser'), t.item(/thiết bị|máy tính|tệp/i)]); await fc.setFiles(f); await w.settle(500); };
    await pic('Mở đầu báo cáo.', '/tmp/kb/a1.png'); await pic('Phần A đoạn 3', '/tmp/kb/a2.png'); await pic('Phần A đoạn 6', '/tmp/kb/a3.png');
    const im = () => page.$$eval(w.E + ' img', (x) => x.map((e) => { const r = e.getBoundingClientRect(); return { w: Math.round(r.width), h: Math.round(r.height), k: +(r.width / r.height).toFixed(2), n: +(e.naturalWidth / e.naturalHeight).toFixed(2), wrap: e.dataset.wrap || '', x: Math.round(r.left), y: Math.round(r.top + document.querySelector('.writer-scroll').scrollTop) }; }));
    let a = await im(); t.ok(a.length === 3 && a.every((x) => Math.abs(x.k - x.n) < 0.03), 'Chèn 3 ảnh, giữ đúng tỷ lệ', a); t.ok(a.every((x) => x.w <= 625), 'Ảnh lớn tự co trong lề', a.map((x) => x.w)); await w.inv('Chèn ảnh');
    // bao quanh
    await page.locator(w.E + ' img').nth(1).click(); await t.tab('Bố cục'); await t.btn('Chữ bao quanh ảnh'); await page.waitForTimeout(150); t.note(await t.items()); await t.item(/hình vuông/); await w.settle(500);
    a = await im(); t.ok(a[1].wrap === 'square', 'Ảnh 2 bao quanh hình vuông', a[1]); await w.inv('Ảnh bao quanh'); await page.evaluate(() => { document.querySelector('.writer-scroll').scrollTo(0, 500); document.querySelector('.writer-scroll').style.zoom = 1; }); await t.shot('-bao');
    await t.btn('Vị trí ảnh, hình'); await page.waitForTimeout(150); t.note(await t.items()); await page.keyboard.press('Escape'); await t.btn('Căn ảnh, hình'); await page.waitForTimeout(150); t.note(await t.items()); await t.item(/phải/); await w.settle(400); const a2 = await im(); t.ok(a2[1].x > a[1].x + 50, 'Căn ảnh sang phải theo lề', [a[1].x, a2[1].x]);
    // hình khối + nhóm
    await w.sel('Hết.', 'end'); await t.tab('Chèn'); await t.btn('Hình khối'); await page.waitForTimeout(200); await t.shot('-hinh'); t.note((await page.$$eval('.pop-menu button', (x) => x.map((e) => e.getAttribute('aria-label') || e.title || e.textContent.trim()))).slice(0, 40)); await page.keyboard.press('Escape');
    // sơ đồ, biểu đồ
    await w.sel('Phần A đoạn 7', 'end'); await t.tab('Chèn'); await t.btn('SmartArt'); await page.waitForSelector('.sma'); await page.locator('.btn.primary:visible').last().click(); await w.settle(500);
    await w.sel('Phần A đoạn 8', 'end'); await t.tab('Chèn'); await t.btn('Biểu đồ'); await page.waitForSelector('.dlg'); await w.fields('.dlg'); await page.locator('.dlg button.primary').click(); await w.settle(700); const nc = () => page.$$eval(w.E + ' .chart', (x) => x.length); t.ok(await nc() === 1, 'Chèn biểu đồ', await nc()); await w.inv('Sơ đồ, biểu đồ'); t.note(await page.evaluate((E) => { const p = [...document.querySelectorAll(E + ' p')].find((x) => x.textContent.startsWith('Phần A đoạn 3')); return [p.outerHTML.replace(/base64,[^"]*/, '').slice(0, 700), p.getBoundingClientRect().top - document.querySelector('.body-sec .sheet').getBoundingClientRect().top, p.offsetHeight, p.previousElementSibling.outerHTML.slice(0, 200)]; }, w.E));
    const f = await t.save('/tmp/kb/tc005.docx'); const b0 = await im(); await t.open(f); await w.settle(600); const b1 = await im(); t.ok(b0.length === b1.length && b0.every((x, i) => Math.abs(x.w - b1[i].w) < 2 && Math.abs(x.h - b1[i].h) < 2 && x.wrap === b1[i].wrap && Math.abs(x.y - b1[i].y) < 4), 'Mở lại: ảnh đúng cỡ, đúng chỗ, đúng kiểu bao quanh', b0.map((x, i) => [x, b1[i]]).filter(([x, y]) => JSON.stringify(x) !== JSON.stringify(y)));
    t.ok(await nc() === 1, 'Mở lại còn biểu đồ'); await page.locator(w.E + ' .chart').first().dblclick(); await page.waitForTimeout(500); const D = '.dlg:has-text("Sửa biểu đồ")'; t.ok(!!(await page.$(D)), 'Biểu đồ mở lại sửa được dữ liệu'); if (await page.$(D)) { await page.locator(D + ' .dlg-x, ' + D + ' button:has-text("Hủy")').first().click(); }
    await t.shot('-molai');
  },
  '006': async (t) => {
    const { page } = t, w = kw(t); await t.go('writer');
    await w.set(`<p>Đầu tài liệu</p><p>Chỗ danh mục hình</p><p>Chỗ danh mục bảng</p><h1>Tổng quan</h1>${lorem(12, 'A')}<h2>Phạm vi</h2>${lorem(10, 'B')}<h3>Chi tiết phạm vi</h3>${lorem(6, 'C')}<h1>Giải pháp</h1>${lorem(14, 'D')}<p>Xem tham chiếu tại đây:</p><p>Số trang tham chiếu:</p>`);
    const cap = async (at, kind, text) => { await w.sel(at, 'end'); await w.key('Enter'); await t.tab('Tham chiếu'); await t.caret('Chèn chú thích'); await page.waitForTimeout(150); if (kind === 'x') return t.items(); await t.item(kind === 'x' ? kind : kind); await w.settle(400); if (await page.$('.dlg')) await w.fields('.dlg'); await w.type(text); await w.settle(300); };
    t.note(await cap('A đoạn 3', 'x')); await page.keyboard.press('Escape'); await page.keyboard.press('Control+z');
    await cap('A đoạn 3', /hình/, 'Mô hình tổng thể'); await cap('B đoạn 2', /hình/, 'Sơ đồ kết nối'); await cap('B đoạn 5', /bảng/, 'Danh mục thiết bị');
    const caps = () => page.$$eval(w.E + ' .caption, ' + w.E + ' [data-ps="Caption"]', (x) => [...new Set(x)].map((e) => e.textContent.replace(/[\u200b\u00a0]/g, ' ').replace(/\s+/g, ' ').trim())); t.note(await caps());
    // mục lục, danh mục
    await w.sel('Đầu tài liệu', 'end'); await w.key('Enter'); await t.tab('Tham chiếu'); await t.caret('Mục lục'); await page.waitForTimeout(150); t.note(await t.items()); await t.item('3 cấp'); await w.settle(700);
    await w.sel('Chỗ danh mục hình', 'end'); await w.key('Enter'); await t.btn('Danh mục hình, bảng'); await page.waitForTimeout(150); t.note(await t.items()); await t.item('Danh mục hình'); await w.settle(500);
    await w.sel('Chỗ danh mục bảng', 'end'); await w.key('Enter'); await t.btn('Danh mục hình, bảng'); await t.item('Danh mục bảng'); await w.settle(600);
    const toc = () => page.$$eval(w.E + ' .toc', (x) => x.map((e) => [...e.querySelectorAll('.toc-row')].map((r) => (r.querySelector('.toc-t')?.textContent || r.textContent).trim() + '@' + (r.querySelector('.toc-p, .toc-n, .toc-pg')?.textContent || r.textContent.match(/\d+\s*$/)?.[0] || '?').trim())));
    let T = await toc(); t.note(T); const chk = async (m) => { T = await toc(); const o = []; for (const r of T.flat()) { const [a, p] = r.split('@'); const real = await page.evaluate(([H, E, a]) => { const S = [...document.querySelectorAll(H + ' .body-sec .sheet')].map((x) => x.getBoundingClientRect()); const b = [...document.querySelectorAll(`${E} :is(h1,h2,h3,p)`)].find((x) => !x.closest('.toc') && x.textContent.replace(/[\u200b\u00a0]/g, ' ').replace(/\s+/g, ' ').trim() === a.replace(/\s+/g, ' ')); if (!b) return -1; const y = b.getBoundingClientRect().top; return S.findIndex((r) => y >= r.top - 1 && y < r.bottom) + 1; }, [t.H, w.E, a]); if (String(real) !== p) o.push([a, p, real]); } t.ok(!o.length && T.length === 3, m, o.length ? o : T); };
    await chk('Mục lục và danh mục hình, bảng đúng chữ, đúng số trang');
    // tham chiếu chéo
    const xr = async (at, tgt, how) => { await w.sel(at, 'end'); await t.tab('Chèn'); await t.btn('Tham chiếu chéo'); await page.waitForSelector('.xref-list'); if (how === 'x') { await w.dump('.dlg'); await w.fields('.dlg'); } if (how && how !== 'x') { const s = page.locator('.dlg select'); for (const [i, h] of how.split('|').entries()) { const o = await s.nth(i).evaluate((e, h) => [...e.options].findIndex((o) => new RegExp(h, 'i').test(o.textContent)), h); if (o >= 0) await s.nth(i).selectOption({ index: o }); await page.waitForTimeout(100); } } await page.locator('.xref-item').filter({ hasText: tgt }).first().click(); await page.click('.dlg button.primary'); await w.settle(400); };
    await xr('Xem tham chiếu tại đây:', 'Phạm vi', 'x'); await xr('Số trang tham chiếu:', 'Sơ đồ kết nối', 'Hình|trang');
    const xs = () => page.$$eval(w.E + ' a.xref', (x) => x.map((e) => [e.textContent, e.dataset.xref])); t.note(await xs());
    let X = await xs(); t.ok(X.length === 2 && X[0][0] === 'Phạm vi' && X[1][0] === String(await w.pageOf('Sơ đồ kết nối')), 'Tham chiếu chéo theo chữ và theo số trang', X);
    // thêm nội dung → đẩy trang; đổi tên đề mục; thêm hình trước
    await w.sel('Tổng quan', 'end', 0); const h = page.locator(w.E + ' h2:has-text("Phạm vi")'); await h.click(); await w.key('End'); await w.type(' áp dụng'); await w.sel('A đoạn 1.', 'start'); await page.keyboard.insertText('Bổ sung. '.repeat(900)); await w.key('Enter');
    await cap('A đoạn 1.', /hình/, 'Hình mới chen vào'); await w.settle(500); await t.tab('Tham chiếu'); 
    await page.locator(w.E + ' .toc').first().click({ button: 'right' }); await page.waitForTimeout(150); t.note(await t.items()); await page.keyboard.press('Escape'); await page.keyboard.press('Control+a'); await page.keyboard.press('F9'); await w.settle(900);
    await chk('Sau khi thêm nội dung, đổi tên, thêm hình rồi cập nhật'); t.ok(T[1].map((x) => x.replace(/@.*/, '')).join('|').replace(/\s+/g, ' ') === 'Hình 1. Hình mới chen vào|Hình 2. Mô hình tổng thể|Hình 3. Sơ đồ kết nối' || /Hình 1\D+mới.*Hình 2\D+tổng thể.*Hình 3\D+kết nối/.test(T[1].join('|')), 'Hình đánh số lại 1, 2, 3', T[1]);
    X = await xs(); t.ok(X[0][0] === 'Phạm vi áp dụng' && X[1][0] === String(await w.pageOf('Sơ đồ kết nối')), 'Tham chiếu chéo cập nhật theo tên mới, trang mới', [X, await w.pageOf('Sơ đồ kết nối')]);
    // xóa mục
    await w.sel('Chi tiết phạm vi'); await w.key('Delete', 'Delete'); await w.key('Control+a', 'F9'); await w.settle(700); await chk('Xóa đề mục rồi cập nhật'); t.ok(!T[0].some((x) => /Chi tiết/.test(x)), 'Mục lục bỏ đề mục đã xóa', T[0]);
    // xóa đích tham chiếu
    await w.sel('Phạm vi áp dụng', '', 1).catch(() => w.sel('Phạm vi áp dụng')); 
    const f = await t.save('/tmp/kb/tc006.docx'); const T0 = await toc(); await t.open(f); await w.settle(700); t.ok(JSON.stringify(await toc()) === JSON.stringify(T0), 'Mở lại: mục lục, danh mục giữ nguyên', [T0, await toc()]); t.note(t.py("import sys,zipfile,re;x=zipfile.ZipFile(sys.argv[1]).read('word/document.xml').decode();print(re.findall(r'<w:instrText[^>]*>([^<]*)|w:instr=\"([^\"]*)',x)[:12])", f));
  },
  '007': async (t) => {
    const { page } = t, w = kw(t); await t.go('writer'); await w.set(lorem(60, 'K'));
    const N = [['K đoạn 2.', 'Theo Quyết định số 1/QĐ-TTg, xem https://vanban.vd.vn/a?b=1&c=2'], ['K đoạn 20.', 'Ký hiệu ≥ 95 % © ® ± “ngoặc kép”'], ['K đoạn 40.', 'Chú thích thứ ba – tiếng Việt có dấu: ngưỡng, thưởng, chuyển']];
    for (const [a, x] of N) { await w.sel(a, 'end'); await page.keyboard.press('Control+Alt+f'); await page.waitForTimeout(150); await w.type(x); await w.settle(300); }
    await w.sel('K đoạn 10.', 'end'); await t.tab('Tham chiếu'); await t.btn('Chú thích cuối trang'); await page.waitForTimeout(150); await w.type('Chen giữa'); await w.settle(500);
    const fn = () => page.$$eval(t.H + ' .sheet-ov', (P) => P.flatMap((p, k) => [...p.querySelectorAll('.fn-note')].map((n) => (k + 1) + ':' + n.textContent.replace(/[\u200b]/g, '').replace(/\u00a0/g, ' ').replace(/\s+/g, ' ').trim()))); const L = await fn(); t.note(L);
    const pg = []; for (const a of ['K đoạn 2.', 'K đoạn 10.', 'K đoạn 20.', 'K đoạn 40.']) pg.push(await w.pageOf(a)); 
    t.ok(L.length === 4 && L.every((x, i) => x.startsWith(`${pg[i]}:${i + 1} `) || x.startsWith(`${pg[i] + 1}:${i + 1} `)), 'Chú thích đánh số 1–4 theo thứ tự, nằm đúng trang', [L, pg]); t.ok(L[0].includes('?b=1&c=2') && L[2].includes('≥ 95 % © ® ± “ngoặc kép”') && L[1].includes('Chen giữa'), 'Nội dung URL, ký hiệu, tiếng Việt nguyên vẹn', L); await w.inv('Có chú thích');
    // caption + di chuyển hình qua trang
    const cap = async (at, x) => { await w.sel(at, 'end'); await w.key('Enter'); await t.tab('Tham chiếu'); await t.caret('Chèn chú thích', /hình/); await w.settle(300); await w.type(x); await w.settle(200); }; await cap('K đoạn 5.', 'Hình đầu'); await cap('K đoạn 30.', 'Hình sau');
    await w.sel('K đoạn 1.', 'start'); await w.key('Enter', 'ArrowUp'); await t.btn('Danh mục hình, bảng'); await t.item('Danh mục hình'); await w.settle(500); const tof = () => page.$$eval(w.E + ' .toc .toc-row', (x) => x.map((e) => e.textContent.replace(/[\u200b\u00a0]/g, ' ').replace(/\s+/g, ' ').trim())); const a0 = await tof(); t.note(a0);
    await w.sel('Hình đầu', 'end'); await w.key('Home', 'Shift+End', 'Control+x', 'Backspace'); await w.settle(400); await w.sel('K đoạn 50.', 'end'); await w.key('Enter', 'Control+v'); await w.settle(700); await w.key('Control+a', 'F9'); await w.settle(700); const a1 = await tof(); t.ok(a1.length === 2 && /Hình 1.*Hình sau/.test(a1[0]) && /Hình 2.*Hình đầu/.test(a1[1]), 'Chuyển hình qua trang khác: số và danh mục theo thứ tự mới', a1);
    const f = await t.save('/tmp/kb/tc007.docx'), L0 = await fn(); await t.open(f); await w.settle(700); t.ok(JSON.stringify(L0) === JSON.stringify(await fn()), 'Mở lại: chú thích giữ nguyên', [L0, await fn()]); const pd = w.pdf(f).join('\n'); t.ok(/Chen giữa/.test(pd) && /Hình sau/.test(pd), 'LibreOffice có đủ chú thích');
  },
});
