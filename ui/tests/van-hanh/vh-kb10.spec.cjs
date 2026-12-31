/* Sổ kịch bản vận hành thử (31/12/2026), ca P0 Slide và liên ứng dụng: KB-027 dời, đưa lên trước, đổi cỡ rồi hoàn tác từng bước (Hop.pptx);
   KB-030 F5 ở Slide, Ctrl+R ở Sheet không tải lại ứng dụng; KB-038 Thay tất cả chỉ ở Sheet; KB-060 mở tệp rồi gõ ngay; KB-370 F5, Ctrl+R trên bản nháp;
   KB-337 lưu bản sao có ảnh lớn rồi mở lại. */
const kb = require('./lib/kb.cjs'), ks = require('./lib/kbs.cjs'), kw = require('./lib/kbw.cjs'), kp = require('./lib/kbp.cjs'), M = require('./lib/kbm.cjs');
const READY = { Writer: '.body-ed', Sheet: 'td[data-a]', Slide: '.slide-stage .slide' };
const add = async (t, app) => { const { page, H } = t; await page.click('.doc-tabs .doc-add'); await page.waitForTimeout(150); await page.locator('.dt-menu button, .pop-menu button, .menu button').filter({ hasText: new RegExp(app, 'i') }).first().click(); await page.waitForSelector(H + ' ' + READY[app]); await page.waitForTimeout(300); };
const go = async (t, i) => { await t.page.locator('.doc-tabs .doc-tab:not(.home)').nth(i).click(); await t.page.waitForTimeout(250); };
const names = (page) => page.$$eval('.doc-tab:not(.home) .dt-name', (l) => l.map((e) => e.textContent));
const mark = (page) => page.evaluate(() => { window.__kbMark = 1; }), kept = (page) => page.evaluate(() => window.__kbMark === 1);
const D = '.doc-host:not([hidden]) .dlg:has-text("Tìm và Thay thế")';
module.exports = kb({
  KB027: async (t) => {
    const { page, H } = t, p = kp(t); await p.open(M('hop')); await p.pick(3); await t.wait(300);
    const sh = await p.sh(), ids = await page.$$eval(p.ST + ' > .sl-shape', (l) => l.map((e) => [e.dataset.sh, e.innerText.trim()]));
    const blue = ids.find((x) => /xanh/.test(x[1]))[0], orange = ids.find((x) => /cam/.test(x[1]))[0];
    const st = async () => { const l = await p.sh(); const z = await page.$$eval(p.ST + ' > .sl-shape', (q) => q.map((e) => e.dataset.sh)); return { b: l.find((x) => x.id === blue), o: l.find((x) => x.id === orange), z: z.indexOf(blue) - z.indexOf(orange) }; };
    const s0 = await st(); t.note(JSON.stringify(s0));
    await p.click(blue); const [x, y] = await p.c(blue); await p.drag(x, y, 60, 40); await t.wait(200); const s1 = await st();
    await p.menu(blue, 'Thứ tự lớp', 'Đưa lên trên cùng'); await t.wait(200); const s2 = await st();
    await p.click(blue); const hd = await page.locator(`${H} .slide-stage .handle.h-se`).first().boundingBox(); await p.drag(hd.x + hd.width / 2, hd.y + hd.height / 2, 50, 30); await t.wait(200); const s3 = await st();
    t.ok(s1.b.x !== s0.b.x && s3.b.w > s2.b.w && (s0.z > 0 || s2.z > 0), 'ba thao tác có tác dụng', [s0, s1, s2, s3].map((q) => [q.b.x, q.b.w, q.z]));
    const u = []; for (let i = 0; i < 3; i++) { await page.keyboard.press('Escape'); await page.keyboard.press('Control+z'); await t.wait(250); u.push(await st()); }
    const same = (a, b) => Math.abs(a.x - b.x) < 0.5 && Math.abs(a.y - b.y) < 0.5 && Math.abs(a.w - b.w) < 0.5 && Math.abs(a.h - b.h) < 0.5;
    t.ok(same(u[0].b, s2.b), 'hoàn tác 1: trả kích thước', [u[0].b, s2.b]); t.ok(u[1].z === s1.z && same(u[1].b, s1.b), 'hoàn tác 2: trả lớp', [u[1].z, s1.z]); t.ok(same(u[2].b, s0.b) && u[2].z === s0.z, 'hoàn tác 3: trả vị trí', [u[2].b, s0.b]);
    t.ok(same(u[2].o, s0.o), 'hình cam không đổi'); t.ok(/RIÊNG 03/.test(await page.$eval(H + ' .notes, ' + H + ' [aria-label*="hi chú"]', (e) => e.innerText || e.value || '').catch(() => '')), 'ghi chú 03 còn nguyên');
  },
  KB030: async (t) => {
    const { page, H } = t, s = ks(t), w = kw(t), p = kp(t); await t.go('writer'); await page.locator(w.E).click(); await w.type('NHÁP Writer');
    await add(t, 'Sheet'); await s.put('H2', '77'); await add(t, 'Slide'); await p.type('title', 'NHÁP Slide'); await p.esc(); await mark(page);
    await page.keyboard.press('F5'); await page.waitForSelector('.present, .slideshow, .show-stage', { timeout: 4000 }).then(() => t.note('đang chiếu'), () => t.note('không thấy lớp chiếu'));
    await t.wait(400); await page.keyboard.press('Escape'); await t.wait(400); t.ok(!(await page.locator('.present, .slideshow, .show-stage').count()), 'Esc thoát chiếu');
    await go(t, 1); await s.go('H2:I2'); await page.keyboard.press('Control+r'); await t.wait(300); t.ok((await s.see('I2')) === '77', 'Ctrl+R điền 77 vào I2', await s.see('I2'));
    await go(t, 0); await page.locator('.doc-tab:not(.home)').nth(0).click({ button: 'right' }); await t.wait(250); t.note('menu tab: ' + (await page.locator('.pop-menu button, .dt-menu button').count()) + ' lệnh'); await page.keyboard.press('Escape');
    t.ok(await kept(page), 'không tải lại ứng dụng'); const n = await names(page); t.ok(n.length === 3 && n.every((x) => x.endsWith(' •')), 'đủ ba dấu chưa lưu', n);
    t.ok(/NHÁP Writer/.test(await w.text()), 'Writer giữ chữ');
  },
  KB038: async (t) => {
    const { page, H } = t, s = ks(t), w = kw(t), p = kp(t); await t.go('writer'); await page.locator(w.E).click(); await w.type('Hồ sơ Gói 01 lần một');
    await add(t, 'Sheet'); await s.put('A1', 'Gói 01'); await s.put('A2', 'thầu Gói 01'); await add(t, 'Slide'); await p.type('title', 'Gói 01 Gói 01 Gói 01'); await p.esc();
    await go(t, 0); await page.keyboard.press('Control+h'); await page.waitForSelector(D); const I = (i) => page.locator(D + ' .fr-hist input').nth(i);
    await I(0).fill('Gói 01'); await go(t, 1); if (!(await page.locator(D).count())) { await page.keyboard.press('Control+h'); await page.waitForSelector(D); }
    await I(0).fill('Gói 01'); await I(1).fill('Lô 01'); await page.click(D + ' button:has-text("Thay tất cả")'); await t.wait(400); t.note((await t.toast()).join(' '));
    await go(t, 2); await t.wait(200); await go(t, 0); await t.wait(200);
    const cnt = (x, k) => (x.match(new RegExp(k, 'g')) ?? []).length;
    await go(t, 1); const sh = [await s.see('A1'), await s.see('A2')].join(' '); await go(t, 2); const sl = await p.ph('title').innerText(); await go(t, 0); const wt = await w.text();
    t.ok(cnt(sh, 'Lô 01') === 2 && !cnt(sh, 'Gói 01'), 'Sheet có 2 Lô', sh); t.ok(cnt(sl, 'Gói 01') === 3, 'Slide còn 3 Gói', sl); t.ok(cnt(wt, 'Gói 01') === 1, 'Writer còn 1 Gói', wt);
    if (!(await page.locator(D).count())) { await page.keyboard.press('Control+h'); await page.waitForSelector(D); }
    t.ok((await I(0).inputValue()) === 'Gói 01' && (await I(1).inputValue()) === 'Lô 01', 'hộp nhớ hai chuỗi', [await I(0).inputValue(), await I(1).inputValue()]);
  },
  KB060: async (t) => {
    const { page } = t, w = kw(t), s = ks(t); const t0 = Date.now(); await t.open(M('dai'), '.body-ed', 0); await page.locator(w.E + ' p').first().click(); await w.key('Home'); await page.keyboard.type('ABCDEFGHIJ', { delay: 0 });
    await page.waitForFunction((E) => document.querySelector(E).textContent.includes('ABCDEFGHIJ'), w.E, { timeout: 8000 }).then(() => {}, () => {}); const ms = Date.now() - t0;
    t.ok((await w.text()).includes('ABCDEFGHIJ'), 'Writer: đủ 10 ký tự', ms + ' ms'); t.note('Dai.docx mở và gõ xong ' + ms + ' ms');
    const t1 = Date.now(); await t.open(M('dutoan'), 'td[data-a]', 0); await s.put('A1', 'ABCDEFGHIJ'); t.ok((await s.see('A1')) === 'ABCDEFGHIJ', 'Sheet: đủ 10 ký tự', Date.now() - t1 + ' ms');
    const rec = await page.evaluate(() => Object.keys(localStorage).filter((k) => /recent|gan-day|gần/i.test(k)).map((k) => [k, localStorage[k].length]));
    t.ok(rec.every((x) => x[1] < 20000), 'danh sách Gần đây không phình', rec);
  },
  KB370: async (t) => {
    const { page } = t, w = kw(t), s = ks(t); await t.go('writer'); await page.locator(w.E).click(); await w.type('CHƯA LƯU'); await add(t, 'Sheet'); await s.put('A1', 'CHƯA LƯU'); await mark(page);
    for (const k of ['F5', 'Control+r', 'Control+Shift+r']) { await page.keyboard.press(k); await t.wait(500); await page.keyboard.press('Escape'); }
    await go(t, 0); for (const k of ['F5', 'Control+r']) { await page.keyboard.press(k); await t.wait(500); await page.keyboard.press('Escape'); }
    await page.locator('.doc-tabs').click({ button: 'right', position: { x: 600, y: 10 } }).catch(() => {}); await t.wait(200); const m = await page.$$eval('.pop-menu button', (b) => b.map((x) => x.textContent)); await page.keyboard.press('Escape');
    t.ok(!m.some((x) => /reload|tải lại/i.test(x)), 'menu chuột phải thanh tab không có Tải lại', m);
    t.ok(await kept(page), 'không tải lại'); t.ok((await w.text()).includes('CHƯA LƯU'), 'Writer còn chữ'); await go(t, 1); t.ok((await s.see('A1')) === 'CHƯA LƯU', 'Sheet còn chữ');
  },
  KB337: async (t) => {
    const { page, H } = t, w = kw(t); const img = '/tmp/kb/out/big-' + process.pid + '.png';
    t.py(`import zlib,struct,random\nrandom.seed(3);W=H=1800\nraw=b''.join(b'\\x00'+bytes(random.getrandbits(8) for _ in range(W*3)) for _ in range(H))\nc=lambda t,d:struct.pack('>I',len(d))+t+d+struct.pack('>I',zlib.crc32(t+d)&0xffffffff)\nopen('${img}','wb').write(b'\\x89PNG\\r\\n\\x1a\\n'+c(b'IHDR',struct.pack('>IIBBBBB',W,H,8,2,0,0,0))+c(b'IDAT',zlib.compress(raw,1))+c(b'IEND',b''))`);
    const sz = require('node:fs').statSync(img).size; t.note('ảnh ' + Math.round(sz / 1e6) + ' MB');
    await t.go('writer'); await page.locator(w.E).click(); await w.type('Có ảnh lớn'); await t.tab('Chèn');
    const [c] = await Promise.all([page.waitForEvent('filechooser'), page.locator(`${H} .ribbon button:has-text("Ảnh"):visible`).first().click().then(async () => { const b = page.locator('.pop-menu button').filter({ hasText: /máy|tệp|Từ/ }).first(); if (await b.count()) await b.click(); })]);
    await c.setFiles(img); await page.waitForSelector(w.E + ' img', { timeout: 15000 }); await t.wait(500);
    const f = '/tmp/kb/out/kb337-' + process.pid + '.docx'; await t.save(f); const fs = require('node:fs'), n = fs.statSync(f).size;
    t.ok(n > sz * 0.9, 'tệp lưu có đủ dữ liệu ảnh', [n, sz]);
    const j = JSON.parse(t.py(`import zipfile,json,sys\nz=zipfile.ZipFile(sys.argv[1]);m=[i for i in z.namelist() if i.startswith('word/media/')]\nprint(json.dumps([z.testzip(),[(i,z.getinfo(i).file_size) for i in m]]))`, f));
    t.ok(j[0] === null && j[1].some((x) => x[1] >= sz * 0.9), 'ZIP lành, ảnh nguyên cỡ', j);
    t.sh('soffice', ['-env:UserInstallation=file:///tmp/lo' + (process.env.E2E_PORT || 1), '--headless', '--convert-to', 'html', '--outdir', '/tmp/kb/lo', f]); const hl = require('node:fs').readFileSync('/tmp/kb/lo/kb337-' + process.pid + '.html', 'utf8'); t.ok(hl.includes('Có ảnh lớn') && /<img/i.test(hl), 'LibreOffice mở được');
    await t.open(f, '.body-ed', 600); t.ok((await page.locator(w.E + ' img').count()) === 1 && (await page.$eval(w.E + ' img', (e) => e.naturalWidth)) === 1800, 'mở lại có ảnh 1800 điểm');
  },
});
