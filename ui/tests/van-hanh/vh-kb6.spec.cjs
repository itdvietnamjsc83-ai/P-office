/* Sổ kịch bản vận hành thử của người dùng (31/12/2026), ca P0 Writer về lưu tệp: KB-175 chú thích cuối trang mở được bằng Word, KB-215 vùng hai cột,
   KB-218 trang bìa, hình mờ, màu trang qua hai vòng lưu, KB-221 tên, mô tả, ẩn hiện ảnh, KB-389 SmartArt lưu rồi sửa lại. */
const kb = require('./lib/kb.cjs'), kw = require('./lib/kbw.cjs'), { join } = require('node:path');
const home = (t) => t.page.locator(t.H + ' nav.tabs button').filter({ hasText: /^Trang đầu$/ }).first().click();
const rb = (t, re) => t.page.locator(`${t.H} .ribbon button`).filter({ hasText: re }).first();
/** đọc tệp docx đã lưu: các phần XML cần soát */
const parts = (t, f, ...names) => JSON.parse(t.py(`import zipfile,json,sys; z=zipfile.ZipFile(sys.argv[1]); n=z.namelist(); print(json.dumps({k:(z.read(k).decode('utf8','replace') if k in n else None) for k in sys.argv[2:]}|{'_names':n}))`, f, ...names));
/** mở bằng LibreOffice (thay cho Word) rồi lấy chữ: tệp hỏng thì không ra chữ */
const lo = (t, f) => { try { t.sh('soffice', ['--headless', '--convert-to', 'html', '--outdir', '/tmp/kb/out/lo', f]); return require('node:fs').readFileSync('/tmp/kb/out/lo/' + require('node:path').basename(f).replace(/\.docx$/, '.html'), 'utf8').replace(/<[^>]+>/g, ' ').replace(/&#x([0-9a-f]+);/gi, (_, h) => String.fromCodePoint(parseInt(h, 16))).replace(/\s+/g, ' '); } catch (e) { return 'LỖI ' + e.message; } };
module.exports = kb({
  KB175: async (t) => {
    const { page } = t, w = kw(t); await t.go('writer'); await page.locator(t.H + ' .body-ed').click(); await w.type('Đoạn có chú thích'); await w.key('Control+Alt+f'); await w.settle(400); await w.type('Nội dung chú thích số một'); await w.settle(300);
    const f1 = '/tmp/kb/out/kb175a-' + process.pid + '.docx'; await t.save(f1); await t.open(f1); await w.settle(600);
    const note = page.locator(`${t.H} .fn-area:not(.fn-meas) .fn-note`).first(); t.ok((await note.count()) === 1, 'mở lại: có chú thích số 1'); await note.click(); await page.keyboard.press('End'); await w.type(' đã sửa'); await w.settle(400);
    const f2 = '/tmp/kb/out/kb175b-' + process.pid + '.docx'; await t.save(f2); const p = parts(t, f2, 'word/footnotes.xml', 'word/document.xml', '[Content_Types].xml', 'word/_rels/document.xml.rels', 'word/settings.xml');
    const ids = [...(p['word/document.xml'] ?? '').matchAll(/<w:footnoteReference w:id="(-?\d+)"/g)].map((m) => m[1]), defs = [...(p['word/footnotes.xml'] ?? '').matchAll(/<w:footnote\b[^>]*w:id="(-?\d+)"/g)].map((m) => m[1]);
    t.note(JSON.stringify({ ids, defs, set: (p['word/settings.xml'] ?? '').match(/<w:footnotePr>.*?<\/w:footnotePr>/)?.[0] }));
    t.ok(ids.length === 1 && ids.every((i) => defs.includes(i)), 'mỗi dấu chú thích trỏ đúng một chú thích có trong footnotes.xml', { ids, defs });
    t.ok(/footnotes\+xml/.test(p['[Content_Types].xml']) && /footnotes\.xml/.test(p['word/_rels/document.xml.rels']), 'khai báo đủ phần footnotes trong gói');
    const sep = (p['word/settings.xml'] ?? '').match(/<w:footnote w:id="(-?\d+)"\/>/g) ?? []; t.ok(sep.every((x) => defs.includes(x.match(/-?\d+/)[0])), 'chú thích phân cách mà settings nhắc tới đều có (Word báo lỗi nếu thiếu)', sep);
    t.ok(!p._names.some((n) => n.endsWith('/')), 'gói không có mục thư mục rỗng (Office trên web, OneDrive báo hỏng)', p._names.filter((n) => n.endsWith('/')));
    t.ok(/Nội dung chú thích số một đã sửa/.test(p['word/footnotes.xml'] ?? ''), 'đủ nội dung chú thích đã sửa');
    const txt = lo(t, f2); t.ok(txt.includes('Đoạn có chú thích') && txt.includes('đã sửa'), 'LibreOffice mở được, đủ thân và chú thích', txt.slice(0, 200));
    t.sh('cp', [f2, '/tmp/kb/out/kb175-last.docx']);
  },
  KB215: async (t) => {
    const { page } = t, w = kw(t), f0 = `/tmp/kb/out/kcols-${process.pid}.docx`; t.sh('python3', ['-I', join(__dirname, '../fixtures/make_kb_cols.py'), f0]); await t.open(f0); await w.settle(800);
    /** vị trí trái của các đoạn: vùng hai cột có hai cột chữ, phần đầu, cuối chạy hết bề ngang */
    const look = () => page.evaluate((E) => { const ps = [...document.querySelectorAll(E + ' p')].filter((p) => p.getClientRects().length && /^(Cột đoạn|Dòng chèn|Phần một cột)/.test(p.textContent));
      const full = ps.find((p) => p.textContent.startsWith('Phần một cột đầu')).getClientRects()[0].width; return ps.map((p) => { const r = p.getClientRects()[0]; return { t: p.textContent.slice(0, 17).trim(), x: Math.round(r.left), w: Math.round(r.width), half: r.width < full * 0.6 }; }); }, t.H + ' .body-ed');
    const a = await look(), c0 = a.filter((x) => x.t.startsWith('Cột đoạn')); t.ok(c0.length === 12 && c0.every((x) => x.half) && new Set(c0.map((x) => x.x)).size === 2, 'mở tệp: vùng giữa hiện hai cột', c0);
    await page.evaluate((E) => { const p = [...document.querySelectorAll(E + ' p')].find((x) => x.textContent.startsWith('Cột đoạn 12')); p.closest('[contenteditable="true"]').focus(); const r = document.createRange(); r.selectNodeContents(p); r.collapse(false); getSelection().removeAllRanges(); getSelection().addRange(r); }, t.H + ' .body-ed'); await page.waitForTimeout(100); for (let i = 1; i <= 3; i++) { await w.key('Enter'); await w.type('Dòng chèn ' + i); } await w.settle(600);
    const b = await look(), reg = b.filter((x) => /^(Cột đoạn|Dòng chèn)/.test(x.t)), tail = b.find((x) => x.t.startsWith('Phần một cột c'));
    t.ok(reg.length === 15 && reg.every((x) => x.half) && new Set(reg.map((x) => x.x)).size === 2, 'chèn 3 dòng trước điểm chuyển: vẫn hai cột', reg); t.ok(!tail.half, 'phần sau vẫn một cột', tail);
    t.ok(b.map((x) => x.t.slice(0, 11)).join('|').includes('Cột đoạn 12|Dòng chèn 1|Dòng chèn 2|Dòng chèn 3|Phần một cộ'), 'nội dung nối đúng thứ tự', b.map((x) => x.t));
    const f = '/tmp/kb/out/kb215-' + process.pid + '.docx'; await t.save(f); const x = parts(t, f, 'word/document.xml')['word/document.xml'];
    const i3 = x.indexOf('Dòng chèn 3'), i2 = x.indexOf('w:num="2"'), i12 = x.indexOf('Cột đoạn 12'), iEnd = x.indexOf('Phần một cột cuối'); t.ok(i12 < i3 && i3 < i2 && i2 < iEnd, 'tệp lưu: ba dòng nằm trong vùng hai cột', [i12, i3, i2, iEnd]);
    await t.open(f); await w.settle(800); const c = (await look()).filter((y) => /^(Cột đoạn|Dòng chèn)/.test(y.t)); t.ok(c.length === 15 && c.every((y) => y.half), 'mở lại: vẫn hai cột', c.length);
  },
  KB218: async (t) => {
    const { page } = t, w = kw(t); await t.go('writer'); await page.locator(t.H + ' .body-ed').click(); await w.type('Thân tài liệu thử thiết kế.'); await w.settle(300);
    await t.tab('Chèn'); await rb(t, /^Trang bìa$/).click(); await page.locator('.pop-menu button').first().click(); await w.settle(600);
    await t.tab('Thiết kế'); await rb(t, /^Hình mờ$/).click(); await page.locator('.pop-menu button').first().click(); await w.settle(400);
    await rb(t, /^Màu trang$/).click(); await page.locator('.pop-menu button[title^="Xanh da trời"], .pop-menu .pm-sw').nth(12).click(); await w.settle(400);
    await rb(t, /^Chủ đề$/).click(); await page.locator('.pop-menu button').nth(2).click(); await w.settle(500);
    const look = () => page.evaluate((H) => ({ wm: document.querySelectorAll(H + ' .wm, ' + H + ' [class*="watermark"], ' + H + ' .po-wm').length, bg: getComputedStyle(document.querySelector(H + ' .body-sec .sheet')).backgroundColor, cover: !!document.querySelector(H + ' .cover-ed')?.textContent.trim(), wmBody: [...document.querySelectorAll(H + ' .body-sec .sheet .wm')].length, text: document.querySelector(H + ' .body-ed').textContent.slice(0, 120) }), t.H);
    const s0 = await look(); t.note(JSON.stringify(s0)); t.ok(s0.wm > 0 && !/255, 255, 255/.test(s0.bg) && s0.cover, 'đã có bìa, hình mờ, màu trang', s0);
    let f = ''; for (const k of [1, 2]) { f = `/tmp/kb/out/kb218-${k}-${process.pid}.docx`; await t.save(f); await t.open(f); await w.settle(800); const s = await look(); t.ok(s.wm === s0.wm && s.wmBody > 0 && s.bg === s0.bg && s.cover && s.text.includes('Thân tài liệu'), `vòng lưu ${k}: bìa, hình mờ, nền còn đủ`, s); }
    const x = parts(t, f, 'word/document.xml', 'word/settings.xml'); t.ok(/<w:background\b/.test(x['word/document.xml']) && /displayBackgroundShape/.test(x['word/settings.xml']), 'tệp ghi màu trang', '');
  },
  KB221: async (t) => {
    const { page } = t, w = kw(t); await t.go('writer'); await page.locator(t.H + ' .body-ed').click(); await w.type('Đoạn có ảnh '); await t.tab('Chèn');
    const [fc] = await Promise.all([page.waitForEvent('filechooser'), rb(t, /^Ảnh$/).click()]); await fc.setFiles(join(__dirname, '../fixtures/dot.png')); await w.settle(700);
    const img = page.locator(t.H + ' .body-ed img').first(); const ib = async () => { const b = await img.boundingBox(); return [b.x + b.width / 2, b.y + b.height / 2]; }; { const [x, y] = await ib(); await page.mouse.click(x, y, { button: 'right' }); await page.waitForTimeout(200); } await page.locator('.pop-menu button', { hasText: 'Văn bản thay thế…' }).first().click(); await page.fill('.dlg textarea[aria-label="Mô tả"]', 'Ảnh chấm xanh mô tả thử'); await page.locator('.dlg button', { hasText: /^OK$/ }).click(); await w.settle(300);
    { const [x, y] = await ib(); await page.mouse.click(x, y); } await page.waitForTimeout(200); await page.locator(t.H + ' nav.tabs button').filter({ hasText: /^Định dạng (ảnh|hình)/ }).first().click(); await rb(t, /^Danh sách ảnh, hình$/).click().catch(async () => { await page.locator(`${t.H} .ribbon button[title^="Ngăn liệt kê mọi ảnh"]`).first().click(); }); await page.waitForSelector('.sel-pane');
    await page.locator('.sel-pane .sel-item').first().dblclick(); const inp = page.locator('.sel-pane .sel-item input').first(); await inp.fill('Ảnh chấm xanh'); await inp.press('Enter'); await w.settle(200);
    const eye = page.locator('.sel-pane .sel-item .icon-btn').first(); await eye.click(); await w.settle(300); const hid = await img.evaluate((e) => getComputedStyle(e).visibility === 'hidden' || getComputedStyle(e).display === 'none' || e.dataset.hidden === '1'); t.ok(hid, 'ẩn qua ngăn chọn');
    await eye.click(); await w.settle(300); const r = await img.evaluate((e) => ({ vis: getComputedStyle(e).visibility !== 'hidden' && getComputedStyle(e).display !== 'none', name: e.dataset.name, alt: e.alt || e.getAttribute('aria-label') || e.title }));
    t.ok(r.vis && r.name === 'Ảnh chấm xanh' && /chấm xanh mô tả thử/.test(r.alt), 'hiện lại: còn tên và mô tả', r);
    const f = '/tmp/kb/out/kb221-' + process.pid + '.docx'; await t.save(f); const x = parts(t, f, 'word/document.xml')['word/document.xml']; const pr = x.match(/<wp:docPr\b[^>]*>/)?.[0] ?? '';
    t.ok(/name="Ảnh chấm xanh"/.test(pr) && /descr="Ảnh chấm xanh mô tả thử"/.test(pr) && !/hidden="1"/.test(pr), 'tệp lưu: tên, mô tả, không ẩn', pr);
    await t.open(f); await w.settle(600); const r2 = await page.locator(t.H + ' .body-ed img').first().evaluate((e) => ({ name: e.dataset.name, alt: e.alt })); t.ok(r2.name === 'Ảnh chấm xanh' && /mô tả thử/.test(r2.alt), 'mở lại: tên, mô tả còn', r2);
  },
  KB389: async (t) => {
    const { page } = t, w = kw(t); await t.go('writer'); await page.locator(t.H + ' .body-ed').click(); await w.type('Đoạn trên sơ đồ.'); await w.key('Enter'); await w.type('Đoạn dưới sơ đồ.'); await w.key('ArrowUp', 'End', 'Enter');
    await t.tab('Chèn'); await rb(t, /^SmartArt$/).click(); await page.waitForSelector('.sma'); await page.locator('.sma-grid button').first().click(); await page.fill('.sma-text', 'Bước một\nBước hai\nBước ba'); await page.locator('.dlg button.primary').last().click(); await w.settle(700);
    const lap = () => page.evaluate((E) => { const g = document.querySelector(E + ' .obj-group, ' + E + ' .wsh[data-name^="Sơ đồ"]'); if (!g) return { none: true }; const a = g.getBoundingClientRect(); const ps = [...document.querySelectorAll(E + ' p')].filter((p) => /Đoạn (trên|dưới) sơ đồ/.test(p.textContent)).map((p) => { const r = document.createRange(); r.selectNodeContents(p); return r.getBoundingClientRect(); }); return { over: ps.some((q) => q.bottom > a.top + 1 && q.top < a.bottom - 1 && q.right > a.left && q.left < a.right), n: g.querySelectorAll('.wsh').length, txt: g.textContent }; }, t.H + ' .body-ed');
    const l0 = await lap(); t.ok(!l0.none && !l0.over && /Bước hai/.test(l0.txt), 'chèn sơ đồ ba nút: không đè chữ', l0);
    const f = '/tmp/kb/out/kb389-' + process.pid + '.docx'; await t.save(f); await t.open(f); await w.settle(800); const l1 = await lap(); t.ok(!l1.none && !l1.over && /Bước hai/.test(l1.txt), 'mở lại: sơ đồ còn, không đè chữ', l1);
    const g = page.locator(t.H + ' .body-ed .obj-group, ' + t.H + ' .body-ed .wsh[data-name^="Sơ đồ"]').first(), b = await g.boundingBox(); await page.mouse.click(b.x + 3, b.y + 3, { button: 'right' }); await page.waitForTimeout(250); const it = await t.items(); t.ok(it.some((x) => x.includes('Sửa sơ đồ')), 'chuột phải sơ đồ: còn lệnh Sửa sơ đồ', it);
    await t.item('Sửa sơ đồ'); await page.waitForSelector('.sma-text'); const v = await page.inputValue('.sma-text'); await page.fill('.sma-text', v.replace('Bước hai', 'Bước hai đã sửa')); await page.locator('.dlg button.primary').last().click(); await w.settle(600);
    const l2 = await lap(); t.ok(/Bước hai đã sửa/.test(l2.txt) && /Bước một/.test(l2.txt) && /Bước ba/.test(l2.txt) && !l2.over, 'sửa nút giữa: đúng nút giữa, không đè chữ', l2);
  },
});
