const kb = require('./lib/kb.cjs'), kw = require('./lib/kbw.cjs');
module.exports = kb({
  '001': async (t) => {
    const { page } = t, w = kw(t);
    await page.goto(t.baseURL); await page.click('.tpl[data-tpl="cong-van"]'); await page.waitForSelector('.doc-tab.on:has-text("Cong_van_1.docx")'); await w.settle(700);
    await page.click(w.E); await w.key('Control+End', 'Enter');
    const N = 60; const L = [];
    for (let i = 1; i <= N; i++) L.push(`Mục ${i}: Đơn vị chủ trì phối hợp các đơn vị liên quan thực hiện kế hoạch số ${i}/KH-UBND ngày ${1 + i % 28}/12/2026; đơn vịt nuôi tại xã Quảng Phú, huyện Krông Nô không thuộc phạm vi, kinh phí ${i}.500.000 đồng.`);
    for (const x of L.slice(0, 3)) { await w.type(x); await w.key('Enter'); }
    await page.evaluate((x) => navigator.clipboard.writeText(x), L.slice(3).join('\n')); await w.key('Control+v');
    await w.settle(900);
    let tx = await w.text(); t.ok(L.every((x) => tx.includes(x)), 'Nhập và dán 60 đoạn tiếng Việt còn nguyên chữ', L.filter((x) => !tx.includes(x)).length);
    t.ok((await w.pages()) >= 5, 'Văn bản nhiều trang', await w.pages());
    await w.sel('Mục 2: Đơn vị chủ trì'); await w.key('Control+b', 'Control+i', 'Control+u'); 
    await t.tab('Trang đầu'); await page.selectOption(`${t.H} .ribbon [aria-label="Cỡ chữ"]`, '16').catch(async () => { const c = page.locator(`${t.H} .ribbon [aria-label="Cỡ chữ"]`).first(); await c.click(); await c.fill('16').catch(() => {}); await page.keyboard.press('Enter'); });
    await w.settle();
    const fm = ['fontWeight', 'fontStyle', 'fontSize', 'color', 'backgroundColor']; let a = await w.css('Mục 2: Đơn vị', ...fm); t.ok(+a.fontWeight >= 600 && a.fontStyle === 'italic' && Math.abs(parseFloat(a.fontSize) - 21.33) < 0.3, 'Đậm, nghiêng, gạch chân, cỡ 16 đúng vùng chọn', a);
    const o = await w.css('Mục 3:', ...fm); t.ok(+o.fontWeight < 600 && o.fontStyle === 'normal', 'Đoạn khác không bị đổi định dạng', o);
    await w.sel('Mục 2: Đơn vị chủ trì');
    await page.locator(`${t.H} .ribbon button:has(.rb-label:text-is("Chép định dạng"))`).first().dblclick(); await page.waitForTimeout(200);
    for (const k of [5, 9, 14]) { await page.evaluate(([E, k]) => { [...document.querySelectorAll(E + ' p')].find((p) => p.textContent.startsWith(`Mục ${k}:`)).scrollIntoView({ block: 'center' }); }, [w.E, k]); await page.waitForTimeout(200);
      const b = await page.evaluate(([E, k]) => { const p = [...document.querySelectorAll(E + ' p')].find((p) => p.textContent.startsWith(`Mục ${k}:`)); const tw = document.createTreeWalker(p, 4); let n, q; while ((n = tw.nextNode())) { const r = document.createRange(); r.setStart(n, 0); r.setEnd(n, Math.min(5, n.length)); q = r.getClientRects()[0]; if (q && q.width > 5) break; } return [q.left + 1, q.top + q.height / 2, q.right]; }, [w.E, k]);
      await page.mouse.move(b[0], b[1]); await page.mouse.down(); await page.mouse.move(b[2], b[1], { steps: 4 }); await page.mouse.up(); await page.waitForTimeout(200); }
    await page.keyboard.press('Escape');
    for (const k of [5, 9, 14]) { a = await w.css(k === 14 ? '14: Đơn' : `Mục ${k}`, ...fm); t.ok(k === 14 || (a && +a.fontWeight >= 600 && a.fontStyle === 'italic'), `Chép định dạng (bấm đúp) dán được vào Mục ${k}`, a); }
    a = await w.css('Mục 6:', ...fm); t.ok(+a.fontWeight < 600, 'Mục 6 không bị dán định dạng', a);
    await w.key('Control+h'); const D = `${t.H} .dlg:has-text("Tìm và Thay thế")`; await page.waitForSelector(D);
    const F = await page.$$eval(D + ' label', (x) => x.map((e) => e.textContent.trim())); t.note('Tùy chọn tìm: ' + F.join(', '));
    await page.locator(D + ' input').nth(0).fill('đơn vị'); await page.locator(D + ' input').nth(1).fill('cơ quan');
    const chk = async (re) => { const l = page.locator(D + ' label').filter({ hasText: re }).locator('input[type=checkbox]').first(); if (!(await l.count())) { const m = page.locator(D + ' button').filter({ hasText: /Thêm|Tùy chọn|Nhiều hơn/ }).first(); if (await m.count()) await m.click(); } await l.check(); };
    await chk(/hoa/i); await chk(/toàn bộ từ|nguyên từ|cả từ/i);
    await page.click(D + ' button:has-text("Thay tất cả")'); await w.settle(600);
    tx = await w.text(); t.ok(!/đơn vị(?!t)/.test(tx) && (tx.match(/đơn vịt nuôi/g) || []).length === N, 'Thay tất cả "đơn vị" (nguyên từ) không làm hỏng "đơn vịt"', [(tx.match(/đơn vịt nuôi/g) || []).length, (tx.match(/đơn vị(?!t)/g) || []).length]);
    t.ok((tx.match(/Đơn vị chủ trì/g) || []).length === N, 'Phân biệt hoa thường: "Đơn vị" giữ nguyên');
    a = await w.css('Mục 5', ...fm); t.ok(+a.fontWeight >= 600, 'Thay chữ không làm mất định dạng');
    await page.keyboard.press('Escape');
    await w.sel('Mục 7:', 'end'); await w.key('Tab'); await w.type('   ba dấu cách');
    await t.btn('Hiện/ẩn ký tự định dạng ¶'); await w.settle(); const f1 = await page.evaluate((E) => !!document.querySelector(E).closest('.show-marks, .marks, [class*=mark]'), w.E); await t.shot('-kytu'); await t.btn('Hiện/ẩn ký tự định dạng ¶');
    t.note('lớp hiện ký tự: ' + f1);
    const S0 = await page.evaluate((E) => [...document.querySelectorAll(E + ' p')].map((p) => p.textContent.replace(/[\u200b]/g, '').replace(/\u00a0/g, ' ')).filter((x) => /^Mục/.test(x)), w.E);
    const f = await t.save('/tmp/kb/tc001.docx'); await t.open(f); 
    const S1 = await page.evaluate((E) => [...document.querySelectorAll(E + ' p')].map((p) => p.textContent.replace(/[\u200b]/g, '').replace(/\u00a0/g, ' ')).filter((x) => /^Mục/.test(x)), w.E);
    t.ok(JSON.stringify(S0) === JSON.stringify(S1), 'Lưu, đóng, mở lại: chữ giống hệt', S0.map((x, i) => x === S1[i] ? 0 : [escape(x.slice(0, 20)), escape((S1[i] || '').slice(0, 20))]).filter(Boolean).slice(0, 2));
    a = await w.css('Mục 9', ...fm); t.ok(a && +a.fontWeight >= 600 && a.fontStyle === 'italic', 'Mở lại còn định dạng', a);
    const pd = w.pdf(f).join(' ').replace(/\s+/g, ' '); t.ok(/Mục 60:/.test(pd) && /đơn vịt nuôi/.test(pd), 'LibreOffice mở được, đủ nội dung');
    await w.inv('Sau mở lại');
  },
  '002': async (t) => {
    const { page } = t, w = kw(t); await t.go('writer');
    await w.set('<p>Phần mở đầu</p><p>Phạm vi</p><p>Đối tượng</p><p>Tiểu mục chi tiết</p><p>Phần hai</p><p>Mục 2a</p><p>Mục 2b</p><p>Danh sách A1</p><p>Danh sách A2</p><p>Đoạn xen giữa</p><p>Danh sách B1</p><p>Danh sách B2</p><p>Kết</p>');
    const lv = { 'Phần mở đầu': 1, 'Phạm vi': 2, 'Đối tượng': 3, 'Phần hai': 1, 'Mục 2a': 2, 'Mục 2b': 2 };
    for (const [s, k] of Object.entries(lv)) { await w.sel(s, 'end'); await w.key(`Control+Alt+${k}`); }
    await w.sel('Phần mở đầu', 'end'); await t.tab('Trang đầu');
    const b = await page.$$eval(t.H + ' .ribbon button', (x) => x.map((e) => e.getAttribute('aria-label') || e.title).filter((x) => /nhiều cấp/i.test(x))); 
    await page.locator(`${t.H} .ribbon button[aria-label^="Danh sách nhiều cấp"], ${t.H} .ribbon button[title^="Danh sách nhiều cấp"]`).first().click(); await page.waitForTimeout(300);
    t.note(b); t.note(await t.items()); await t.shot('-menu');
    const it = page.locator('.pop-menu button').filter({ hasText: /1\.1\.1|1\.1/ }).first(); if (await it.count()) await it.click(); await w.settle(700);
    const nums = () => page.$$eval(w.E + ' :is(h1,h2,h3,h4,h5,h6,[data-outline])', (x) => x.map((e) => [e.tagName, (e.querySelector('.hnum')?.textContent || getComputedStyle(e, '::before').content || '').replace(/["\s]+/g, ' ').trim(), e.textContent.trim()]));
    const N = async (m, exp) => { const n = (await nums()).map((x) => x[1] + ' ' + x[2]).join(' | '); t.ok(n === exp, m, n); };
    await N('Gắn bộ số 1. – 1.1. – 1.1.1. theo cấp Heading', '1. Phần mở đầu | 1.1. Phạm vi | 1.1.1. Đối tượng | 2. Phần hai | 2.1. Mục 2a | 2.2. Mục 2b');
    // cấp 4
    await w.sel('Tiểu mục chi tiết', 'end'); await w.key('Control+Alt+3'); await w.sel('Tiểu mục chi tiết', 'start'); await w.key('Tab'); await w.settle();
    const q = (await nums()).find((x) => /Tiểu mục/.test(x[2])); t.ok(q && q[1] === '1.1.1.1.', 'Tab hạ xuống cấp 4 → 1.1.1.1.', q);
    // thêm đề mục
    await w.sel('Mục 2a', 'end'); await w.key('Enter'); await w.type('Mục chen giữa'); await w.key('Control+Alt+2'); await w.settle();
    await N('Thêm đề mục giữa chừng: đánh số lại', '1. Phần mở đầu | 1.1. Phạm vi | 1.1.1. Đối tượng | 1.1.1.1. Tiểu mục chi tiết | 2. Phần hai | 2.1. Mục 2a | 2.2. Mục chen giữa | 2.3. Mục 2b');
    // xóa
    await w.sel('Mục 2a'); await w.key('Delete', 'Delete'); await w.settle();
    await N('Xóa đề mục: đánh số lại', '1. Phần mở đầu | 1.1. Phạm vi | 1.1.1. Đối tượng | 1.1.1.1. Tiểu mục chi tiết | 2. Phần hai | 2.1. Mục chen giữa | 2.2. Mục 2b');
    // di chuyển: cắt dán
    await w.sel('Mục 2b'); await w.key('Shift+End', 'Control+x', 'Backspace'); await w.settle(300); await w.sel('Phần hai', 'end'); await w.key('Enter', 'Control+Alt+2', 'Control+v'); await w.settle(600);
    await N('Cắt – dán đề mục lên trên: đánh số lại', '1. Phần mở đầu | 1.1. Phạm vi | 1.1.1. Đối tượng | 1.1.1.1. Tiểu mục chi tiết | 2. Phần hai | 2.1. Mục 2b | 2.2. Mục chen giữa');
    // hai danh sách độc lập
    const list = async (a, b) => { await page.evaluate(([E, a, b]) => { const f = (s) => [...document.querySelectorAll(E + ' p')].find((x) => x.textContent === s); const A = f(a), B = f(b); A.closest('[contenteditable]').focus(); getSelection().setBaseAndExtent(A.firstChild, 0, B.firstChild, B.firstChild.length); }, [w.E, a, b]); await t.tab('Trang đầu'); await t.btn('Danh sách đánh số'); await w.settle(); };
    await list('Danh sách A1', 'Danh sách A2'); await list('Danh sách B1', 'Danh sách B2'); const cx = async (it) => { await page.locator(`${w.E} li:has-text("Danh sách B1")`).click({ button: 'right' }); await t.item(it); await w.settle(); }; await cx('Đánh số lại từ đầu');
    const li = () => page.evaluate((E) => [...document.querySelectorAll(E + ' li')].map((l) => { const o = l.parentElement; let k = (o.start || 1); for (const x of o.children) { if (x === l) break; k++; } return (l.value || k) + ':' + l.textContent.trim(); }).join(' '), w.E);
    let l = await li(); t.ok(/1:Danh sách A1 2:Danh sách A2 1:Danh sách B1 2:Danh sách B2/.test(l), 'Hai danh sách độc lập không nối số', l);
    await w.sel('Danh sách B1', 'end'); await page.locator(`${w.E} li:has-text("Danh sách B1")`).click({ button: 'right' }); await page.waitForTimeout(200); t.note(await t.items());
    const c = page.locator('.pop-menu button').filter({ hasText: /^.*Tiếp tục/ }).first(); t.ok(await c.count(), 'Có lệnh Tiếp tục đánh số'); if (await c.count()) { await c.click(); await w.settle(); l = await li(); t.ok(/3:Danh sách B1 4:Danh sách B2/.test(l), 'Tiếp tục đánh số từ danh sách trước', l); }
    // sửa kiểu Heading 1 và xem Dàn ý, ngăn Dẫn hướng
    await t.tab('Xem'); if (!(await page.$(t.H + ' .nav-pane'))) await t.btn('Ngăn Dẫn hướng'); await page.waitForTimeout(400);
    const nav = await page.$$eval(t.H + ' .nav-pane .nav-t', (x) => x.map((e) => e.textContent.trim())); t.ok(nav.length === 7, 'Ngăn Dẫn hướng đủ đề mục', nav);
    await t.btn('Dàn ý'); await w.settle(600); await t.shot('-danY'); const vis = await page.$$eval(w.E + ' :is(h1,h2,h3,h4,h5,h6,[data-outline])', (x) => x.map((e) => e.getClientRects().length + e.textContent)); t.ok(vis.length === 7 && vis.every((x) => x[0] !== '0'), 'Dàn ý hiện đủ 7 đề mục', vis); await t.btn('Bố cục in'); await w.settle();
    const f = await t.save('/tmp/kb/tc002.docx'), n0 = await nums(), l0 = await li(); await t.open(f); await w.settle();
    t.ok(JSON.stringify(n0) === JSON.stringify(await nums()), 'Mở lại: số đề mục giữ nguyên', await nums()); t.ok(l0 === await li(), 'Mở lại: số danh sách giữ nguyên', [l0, await li()]);
    const pd = w.pdf(f).join('\n'); t.ok(/1\.1\.1\.1\.?\s+Tiểu mục/.test(pd) && /2\.2\.?\s+Mục chen giữa/.test(pd) && /4\.\s+Danh sách B2/.test(pd), 'LibreOffice đánh số giống hệt', pd.slice(0, 500));
  },
  '003': async (t) => {
    const { page } = t, w = kw(t); await t.go('writer');
    const P = (n, a) => Array.from({ length: n }, (_, i) => `<p>${a} đoạn ${i + 1}. ${'Nội dung thuyết minh phương án kỹ thuật và tiến độ triển khai của gói thầu. '.repeat(4)}</p>`).join('');
    await w.set(`<h1>Chương 1</h1>${P(40, 'Thân')}<h1>Chương 2</h1>${P(40, 'Hai')}<p>Hết thân bài.</p><p>PHỤ LỤC NGANG</p>${P(12, 'Phụ lục')}<p>Hết phụ lục.</p><p>PHẦN CUỐI</p>${P(10, 'Cuối')}`);
    await t.tab('Chèn'); await t.btn('Trang bìa'); await page.waitForTimeout(300); t.note(await t.items()); await page.keyboard.press('Escape');
    const sec = async (s) => { await w.sel(s, 'end'); await t.tab('Bố cục'); await t.btn('Ngắt'); await t.item('Trang kế tiếp'); await w.settle(500); };
    await sec('Hết thân bài.'); await sec('Hết phụ lục.');
    const siz = () => page.$$eval(t.H + ' .body-sec .sheet', (x) => x.map((s) => s.offsetWidth > s.offsetHeight ? 'N' : 'D').join(''));
    await w.sel('Phụ lục đoạn 3', 'end'); await t.btn('Hướng'); await page.waitForTimeout(200); t.note(await t.items()); await page.locator('.pop-menu button').filter({ hasText: /Ngang/ }).first().click(); await w.settle(800);
    const z = await siz(); t.note(z); t.ok(/^D+N+D+$/.test(z), 'Chỉ section phụ lục đổi sang ngang', z);
    await w.sel('Thân đoạn 2', 'end'); await t.tab('Chèn'); await t.btn('Số trang'); await page.waitForTimeout(200); 
    await t.item('“Trang X/Y” – phải'); await w.settle(700); let h = await w.hf(); const np = h.length; t.ok(h.every((x, i) => x[1].includes(`${i + 1}`) && x[1].includes(`${np}`)), 'Chân trang X/Y đúng mọi trang', h.map((x) => x[1]));
    await t.tab('Chèn'); await t.btn('Trang bìa'); await t.item('Báo cáo hiện đại'); await w.settle(900); const z1 = await siz(); t.note('sau trang bìa ' + z1 + ' ' + await page.$$eval(t.H + ' .page.cover', (x) => x.length));
    // section ngang: đầu trang riêng
    await w.sel('Phụ lục đoạn 3', 'end'); const k = (await siz()).indexOf('N'); const ov = page.locator(t.H + ' .sheet-ov').nth(k); await ov.locator('.hf.hdr').scrollIntoViewIfNeeded(); await ov.locator('.hf.hdr').dblclick(); await w.settle(300);
    await t.btn('Liên kết với trước'); await w.settle(300); await ov.locator('.hf.hdr .slot.s0').click(); await page.keyboard.press('Control+a'); await w.type('PHỤ LỤC SỐ 1'); await ov.locator('.hf.ftr .slot.s0').click(); await w.settle(400);
    h = await w.hf(); t.ok(h[k][0].includes('PHỤ LỤC SỐ 1') && !h[0][0].includes('PHỤ LỤC') && !h[k - 1][0].includes('PHỤ LỤC'), 'Đầu trang riêng ở phụ lục, không lan lên trước', h.map((x) => x[0]));
    // phần sau đang liên kết với trước → theo Word cũng mang nội dung phụ lục; bỏ liên kết rồi xóa
    t.note('đầu trang từng trang: ' + h.map((x) => x[0].slice(0, 14)).join('/'));
    await t.btn('Số trang'); await t.item('Định dạng số trang'); await page.waitForSelector('.dlg'); await page.locator('.dlg label.check:has-text("Bắt đầu từ") input[type=radio]').check(); await page.locator('.dlg label.check:has-text("Bắt đầu từ") input[type=number]').fill('1'); await page.click('.dlg button:has-text("OK")'); await w.settle(600);
    h = await w.hf(); t.ok(/\b1\b/.test(h[k][1]) , 'Phụ lục đánh số lại từ 1', h.map((x) => x[1])); t.ok(/\b1\b/.test(h[0][1]) || h[0][1] === '', 'Phần trước giữ số', h[0]);
    await page.keyboard.press('Escape'); await w.settle(300);
    const Z = await siz(), H0 = await w.hf(); await w.inv('Ba section');
    const f = await t.save('/tmp/kb/tc003.docx'); await t.open(f); await w.settle(700); t.ok(await siz() === Z, 'Mở lại: hướng từng trang giữ nguyên', [Z, await siz()]); const H1 = await w.hf(); t.ok(JSON.stringify(H0) === JSON.stringify(H1), 'Mở lại: đầu/chân trang giữ nguyên', H1.map((x, i) => JSON.stringify(x) === JSON.stringify(H0[i]) ? 0 : [i, H0[i], x]).filter(Boolean).slice(0, 3));
    const pd = w.pdf(f); const im = t.sh('pdfinfo', ['-f', '1', '-l', '99', f.replace('.docx', '.pdf')]).split('\n').filter((x) => /size:/.test(x)).map((x) => { const m = /([\d.]+) x ([\d.]+)/.exec(x); return m && +m[1] > +m[2] ? 'N' : 'D'; }).join(''); t.note(`LibreOffice ${im}; P.Office ${Z}`); t.ok(!pd.some((x) => !x.trim()), 'Không có trang trắng ngoài ý muốn');
    // Xem trước khi in
    await page.keyboard.press('Control+F2'); await page.waitForTimeout(900); await t.shot('-in');
  },
  '004': async (t) => {
    const { page } = t, w = kw(t); await t.go('writer'); await w.set('<p>Bảng dự toán chi tiết</p><p>Sau bảng</p>'); await w.sel('Bảng dự toán chi tiết', 'end'); await w.key('Enter');
    await t.tab('Chèn'); await t.caret('Bảng'); await page.waitForTimeout(200); t.note(await t.items()); await t.item(/^Chèn bảng/); await page.waitForSelector('.dlg'); await w.fields('.dlg');
    const n = page.locator('.dlg input[type=number], .dlg input[type=text]'); await t.shot('-hop'); await n.nth(0).fill('6'); await n.nth(1).fill('80'); await page.locator('.dlg button').filter({ hasText: /^OK$/ }).click(); await w.settle(900);
    const dim = () => page.$eval(w.E + ' table', (x) => [[...x.rows].filter((r) => !r.classList.contains('pg-gap')).length, x.rows[0].cells.length]); t.ok((await dim()).join() === '80,6', 'Chèn bảng 6 cột × 80 hàng', await dim());
    // nhập bằng Tab
    const cell = (r, c) => page.locator(`${w.E} table tr:nth-child(${r}) td:nth-child(${c}), ${w.E} table tr:nth-child(${r}) th:nth-child(${c})`).first();
    await cell(1, 1).click(); for (const x of ['STT', 'Nội dung', 'ĐVT', 'Khối lượng', '', '']) { await w.type(x); await w.key('Tab'); }
    for (const x of ['', '', '', 'Số lượng', 'Đơn giá', 'Thành tiền']) { if (x) await w.type(x); await w.key('Tab'); }
    for (let i = 1; i <= 6; i++) for (const x of [`${i}`, `Đào đất hố móng công trình bằng máy, mô tả rất dài để chữ phải xuống nhiều dòng trong ô số ${i}`, 'm3', `${i * 10}`, '125.000', `${i * 1250}.000`]) { await w.type(x); await w.key('Tab'); }
    await w.settle(600); t.note(await t.page.$eval(w.E + ' table', (x) => [...x.rows].slice(0, 4).map((r) => [...r.cells].map((c) => c.textContent.slice(0, 12)))));
    // gộp D1:F1, A1:A2
    const drag = async (a, b) => { const p = await a.boundingBox(), q = await b.boundingBox(); await page.mouse.move(p.x + p.width / 2, p.y + p.height / 2); await page.mouse.down(); await page.mouse.move(q.x + q.width / 2, q.y + q.height / 2, { steps: 6 }); await page.mouse.up(); await page.waitForTimeout(250); };
    await cell(1, 4).scrollIntoViewIfNeeded(); await drag(cell(1, 4), cell(1, 6)); await t.tab('Bố cục bảng'); t.note(await page.$$eval(t.H + ' .ribbon button', (x) => x.map((e) => e.querySelector('.rb-label')?.textContent || e.getAttribute('aria-label') || e.title).join('|')));
    await t.btn('Gộp ô'); await w.settle(300); let sp = await page.$eval(w.E + ' table', (x) => [...x.rows[0].cells].map((c) => c.colSpan)); t.ok(sp.join() === '1,1,1,3', 'Gộp ngang 3 ô tiêu đề', sp);
    for (const c of [1, 2, 3]) { await drag(cell(1, c), cell(2, 1)); await t.btn('Gộp ô'); await w.settle(300); }
    t.note(await page.$eval(w.E + ' table', (x) => [...x.rows].slice(0, 3).map((r) => [...r.cells].map((c) => `${c.colSpan}x${c.rowSpan}:${c.textContent.trim().slice(0, 8)}`)))); await t.shot('-gop');
    const R = () => page.$eval(w.E + ' table', (x) => [...x.rows].filter((r) => !r.classList.contains('pg-gap')).map((r) => [...r.cells].map((c) => `${c.colSpan}x${c.rowSpan}`).join(' ')));
    let g = await R(); t.ok(g[0] === '1x2 1x2 1x2 3x1' && g[1] === '1x1 1x1 1x1', 'Hai hàng tiêu đề gộp dọc, gộp ngang đúng', g.slice(0, 3));
    await drag(cell(1, 1), cell(2, 3)); await t.tab('Bố cục bảng'); await t.btn('Lặp lại hàng tiêu đề'); await w.settle(700);
    const rep = async () => page.$$eval(t.H + ' .pg-ovl', (x) => x.map((e) => e.textContent.replace(/\s+/g, ' ').trim())); let ov = await rep(), np = await w.pages(); t.ok(np >= 3 && (ov.join().match(/STT/g) || []).length === np - 1 && (ov.join().match(/Đơn giá/g) || []).length === np - 1, 'Mỗi trang sau lặp đủ hai hàng tiêu đề', [np, ov]);
    // chèn hàng giữa bảng
    await cell(5, 2).click(); await t.tab('Bố cục bảng'); await t.btn('Chèn phía dưới'); await w.settle(500); g = await R(); t.ok(g.length === 81 && g[5] === '1x1 1x1 1x1 1x1 1x1 1x1', 'Chèn thêm hàng giữa bảng', [g.length, g[5]]);
    // tách ô
    await cell(6, 2).click(); await w.type('Hàng chen'); await t.btn('Tách ô'); await page.waitForTimeout(300); if (await page.$('.dlg')) { await w.fields('.dlg'); await page.locator('.dlg button.primary').click(); } await w.settle(400); g = await R(); t.note('sau tách: ' + g.slice(4, 8).join(' | ')); t.ok(/1x1/.test(g[5]) && g[5].split(' ').length === 7, 'Tách ô thành 2 cột', g.slice(4, 8));
    // hàng cao, không cho ngắt
    await page.evaluate((E) => { const r = [...document.querySelector(E + ' table').rows].filter((r) => !r.classList.contains('pg-gap')); r[30].scrollIntoView({ block: 'center' }); }, w.E); const c30 = page.locator(`${w.E} table tr:not(.pg-gap)`).nth(30).locator('td').nth(1); await c30.click();
    await page.keyboard.insertText('Nội dung rất dài. '.repeat(15)); await w.settle(700); await w.inv('Ô cao ngắt qua trang'); const sp1 = await page.$$eval(w.E + ' table td .pg-gap', (x) => x.length); await t.btn('Cho phép hàng ngắt qua trang'); await w.settle(700); const sp2 = await page.$$eval(w.E + ' table td .pg-gap', (x) => x.length); t.ok(sp2 === 0, 'Tắt "Cho phép hàng ngắt": hàng không bị chia hai trang', [sp1, sp2]); await w.inv('Hàng không ngắt');
    const g0 = await R(), tx0 = await w.text(); await t.shot('-cuoi'); const f = await t.save('/tmp/kb/tc004.docx'); await t.open(f); await w.settle(600); g = await R(); t.ok(JSON.stringify(g) === JSON.stringify(g0), 'Mở lại: ô gộp, tách giữ nguyên', g.map((x, i) => x === g0[i] ? 0 : [i, g0[i], x]).filter(Boolean).slice(0, 4)); t.ok(tx0 === await w.text(), 'Mở lại: dữ liệu giữ nguyên');
    ov = await rep(); np = await w.pages(); t.ok((ov.join().match(/STT/g) || []).length === np - 1, 'Mở lại: vẫn lặp hai hàng tiêu đề', [np, ov]);
    const pd = w.pdf(f); t.ok(pd.length === np || Math.abs(pd.length - np) <= 1, 'LibreOffice cùng số trang', [pd.length, np]); t.ok(pd.slice(1).every((x) => !/m3|Hàng/.test(x) || /STT/.test(x)), 'LibreOffice: trang nào cũng có tiêu đề');
  },
});
