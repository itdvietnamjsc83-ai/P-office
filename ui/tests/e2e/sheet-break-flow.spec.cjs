/* 29/12/2026 18:04 (S74): Xem ngắt trang → chỉnh, đổi thiết lập trang → in; tệp soạn từ Excel mở ra, sửa, lưu, mở lại, in phải như nhau.
   Mỗi bước so ba thứ: đường ngắt trên lưới, số trang ghi mờ trên lưới, các hàng × cột thật sự in ở từng trang. */
const { join } = require('node:path'); const { writeFileSync } = require('node:fs'); const { execFileSync } = require('node:child_process');
module.exports = async ({ page, browser, baseURL, expect, step, out, fixtures }) => {
  const f = join(out, 'break-flow.xlsx'); execFileSync('python3', ['-I', join(fixtures, 'make_break_flow.py'), f]);
  await page.setViewportSize({ width: 2600, height: 2800 }); // đủ lớn để mọi hàng, cột đều được vẽ (đọc vị trí đường ngắt)
  const V = '.doc-host:not([hidden]) ', G = V + '.sheet-scroll:not(.pane) ';
  const open = async (x) => { await page.goto('about:blank'); await page.goto(baseURL); const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]); await ch.setFiles(x); await page.waitForSelector(G + 'td[data-a="A1"]'); await page.waitForSelector('.work-loading', { state: 'detached' }); await page.waitForTimeout(400); };
  const K = (a) => { const m = /^([A-Z]+)(\d+)$/.exec(a); return m && [[...m[1]].reduce((x, y) => x * 26 + y.charCodeAt(0) - 64, 0), +m[2]]; };
  const rng = (l) => { const o = []; [...new Set(l)].sort((a, b) => a - b).forEach((v) => { const e = o[o.length - 1]; if (e && v === e[1] + 1) e[1] = v; else o.push([v, v]); }); return o.map((x) => (x[0] === x[1] ? x[0] : x.join('-'))).join(','); };
  const print = async (book) => {
    await page.keyboard.press('Control+p'); await page.waitForSelector('.print-page .big-print'); await page.locator('label.field:has-text("Nội dung in") select').selectOption(book ? 'book' : 'selected'); await page.waitForTimeout(300);
    await page.evaluate(() => { window.__poPrint = undefined; }); await page.click('.print-page .big-print'); await page.waitForFunction(() => !!window.__poPrint);
    const r = await page.evaluate(() => { const d = new DOMParser().parseFromString(window.__poPrint.html, 'text/html'); return [...d.querySelectorAll('.po-page')].map((p) => ({ html: p.outerHTML, t: [...p.querySelectorAll('td')].map((t) => t.textContent.trim()) })); });
    await page.keyboard.press('Escape'); await page.waitForSelector('.backstage', { state: 'detached' }); await page.waitForTimeout(120); return r;
  };
  const name = (p) => { const q = p.t.map(K).filter(Boolean); return `${rng(q.map((x) => x[1]))}×${rng(q.map((x) => x[0]))}`; };
  /** đường ngắt trên lưới: hàng bắt đầu trang, cột bắt đầu trang (* = thủ công), số trang ghi mờ */
  const lines = () => page.evaluate((G) => {
    const T = [...document.querySelectorAll(G + 'td[data-a]')].map((e) => [/^([A-Z]+)(\d+)$/.exec(e.dataset.a), e.getBoundingClientRect()]), at = (v, k) => T.find((t) => t[1].width && t[1].height && Math.abs(t[1][k] - v) < 1.6)?.[0];
    const L = [...document.querySelectorAll(G + '.pb-line')].map((l) => { const r = l.getBoundingClientRect(), row = l.classList.contains('row'), m = at((row ? r.top : r.left) + 3, row ? 'top' : 'left'); return (m ? (row ? m[2] : m[1]) : '?') + (l.classList.contains('man') ? '*' : ''); });
    return { s: L.join(' '), n: document.querySelectorAll(G + '.page-wm').length };
  }, G);
  const state = async (what, wantLines, wantPages) => { const l = await lines(), p = (await print()).map(name); if (wantLines !== undefined) expect.equal(l.s, wantLines, what + ': đường ngắt trên lưới'); expect.equal(p.join(' | '), wantPages, what + ': trang in'); expect.equal(l.n, p.length, what + ': số trang trên lưới = số trang in'); };
  const tab = async (n) => { await page.locator('.sheet-tabs:visible button:not(.add)').filter({ hasText: new RegExp(`^\\s*${n}\\s*$`) }).first().click(); await page.waitForTimeout(150); await page.locator('button.st-view[title="Xem ngắt trang"]:visible').first().click(); await page.waitForSelector(G + '.pb-area'); await page.waitForTimeout(250); };
  const go = async (a) => { const nb = page.locator('.namebox:visible').first(); await nb.fill(a); await nb.press('Enter'); await page.waitForTimeout(100); };
  const rib = async (b, it) => { await page.click('.tabs button:text-is("Bố cục trang")'); await page.locator('.ribbon button.rb-btn.big:visible', { hasText: b }).first().click(); await page.locator('[role=menu] >> text=' + it).first().click(); await page.waitForTimeout(200); };
  await open(f);
  step('Mở tệp Excel: ngắt trang của tệp có hiệu lực cả khi đặt Vừa chiều rộng, Vừa chiều cao, khi ngắt nằm ở hàng ẩn');
  const W = {
    'Thường': ['31* 79 G*', '1-30×1-6 | 1-2,31-78×1-6 | 1-2,79-90×1-6 | 1-30×7-12 | 1-2,31-78×7-12 | 1-2,79-90×7-12'],
    'Vừa ngang': ['21* 51*', '1-20×1-16 | 21-50×1-16 | 51-90×1-16'],
    'Vừa dọc': ['F* M* AA', '1-60×1-5 | 1-60×6-12 | 1-60×13-26 | 1-60×27-30'],
    'Vừa 1x1': ['', '1-60×1-12'],
    'Hàng ẩn': [undefined, '1-23×1-4 | 31-50×1-4 | 51-80×1-4 | 1-23×6-8 | 31-50×6-8 | 51-80×6-8'],
    'Hai vùng': ['11* 41*', '1-10×1-8 | 11-20×1-8 | 30-40×1-8 | 41-60×1-8'],
    'Ngang rồi dọc': ['31* 70 J R', '1-30×1-9 | 1-30×1,10-17 | 1-30×1,18-20 | 1,31-69×1-9 | 1,31-69×1,10-17 | 1,31-69×1,18-20 | 1,70-90×1-9 | 1,70-90×1,10-17 | 1,70-90×1,18-20'],
    'Ô gộp': ['31*', '1-30×1-8 | 28,31-60×1-8'],
  };
  for (const n in W) { await tab(n); await state(n, ...W[n]); }
  step('In cả sổ, lưu, mở lại, in: từng trang giống hệt (viền, nền trắng, độ rộng cột, tỉ lệ)');
  const A = (await print(true)).map((p) => p.html); expect.equal(A.length, 35);
  expect.ok(A.some((h) => /background:#FFFFFF/i.test(h)), 'ô nền trắng của tệp');
  await go('J2'); await page.keyboard.type('x'); await page.keyboard.press('Enter'); await page.keyboard.press('Control+z'); await page.waitForTimeout(150); // sửa rồi hoàn tác để tệp ghi lại
  const g = join(out, 'break-flow-2.xlsx'); const [d] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('Control+s')]); await d.saveAs(g);
  await open(g); const B = (await print(true)).map((p) => p.html); expect.equal(B.length, A.length); A.forEach((h, i) => expect.ok(h === B[i], `trang ${i + 1} khác sau khi lưu, mở lại`));
  step('Chèn ngắt trang; in rồi quay lại, Ctrl+Z hoàn tác được ngay không phải bấm chuột');
  await tab('Thường'); await go('A50'); await rib('Ngắt trang', 'Chèn ngắt trang');
  const P50 = '1-30×1-6 | 1-2,31-49×1-6 | 1-2,50-90×1-6 | 1-30×7-12 | 1-2,31-49×7-12 | 1-2,50-90×7-12'; await state('chèn ngắt A50', '31* 50* G*', P50);
  await page.keyboard.press('Control+z'); await page.waitForTimeout(150); await state('hoàn tác', ...W['Thường']); await page.keyboard.press('Control+y'); await page.waitForTimeout(150); await state('làm lại', '31* 50* G*', P50);
  step('Đổi hướng, khổ giấy, vừa 1 trang rộng, rồi 2 trang cao: lưới và bản in đổi cùng nhau');
  await rib('Hướng', 'Ngang'); await state('ngang', '31* 50* 81 G*', '1-30×1-6 | 1-2,31-49×1-6 | 1-2,50-80×1-6 | 1-2,81-90×1-6 | 1-30×7-12 | 1-2,31-49×7-12 | 1-2,50-80×7-12 | 1-2,81-90×7-12');
  if (browser.browserType().name() === 'chromium') {
    step('In cả sổ, trang ngang đứng trước trang dọc: giấy in ra đúng cỡ, không bị thu nhỏ');
    await print(true); const pg = await browser.newPage(); await pg.setContent(await page.evaluate(() => window.__poPrint.html), { waitUntil: 'load' });
    const pdf = join(out, 'break-flow.pdf'); writeFileSync(pdf, await pg.pdf({ preferCSSPageSize: true, printBackground: true })); await pg.close();
    const xOf = (n, w) => +new RegExp(`xMin="([\\d.]+)"[^>]*>${w}<`).exec(execFileSync('pdftotext', ['-bbox', '-f', String(n), '-l', String(n), pdf, '-']).toString())[1];
    const pt = 70 * 1.0622 * 0.75; // một cột 70 px trên lưới
    expect.ok(Math.abs((xOf(1, 'F1') - xOf(1, 'A1')) / 5 - pt * 0.8) < 0.5, 'trang ngang 80 %: ' + (xOf(1, 'F1') - xOf(1, 'A1')) / 5);
    expect.ok(Math.abs((xOf(17, 'C1') - xOf(17, 'A1')) / 2 - pt) < 0.6, 'trang dọc 100 %: ' + (xOf(17, 'C1') - xOf(17, 'A1')) / 2);
  }
  await rib('Hướng', 'Dọc'); await page.selectOption('.ribbon select[aria-label="Chiều rộng"]:visible', '1 trang'); await page.waitForTimeout(150); await state('vừa 1 trang rộng', '31* 50*', '1-30×1-12 | 1-2,31-49×1-12 | 1-2,50-90×1-12');
  await page.selectOption('.ribbon select[aria-label="Chiều cao"]:visible', '1 trang'); await page.waitForTimeout(150); await state('vừa 1 × 1', '', '1-90×1-12');
  step('Đang vừa 1 × 1 trang mà chèn ngắt trang: Chiều cao về Tự động, chiều rộng vẫn 1 trang');
  await go('A40'); await rib('Ngắt trang', 'Chèn ngắt trang'); await state('chèn A40', '31* 40* 50*', '1-30×1-12 | 1-2,31-39×1-12 | 1-2,40-49×1-12 | 1-2,50-90×1-12');
  step('Kéo đường ngắt khi đang vừa chiều rộng: vẫn vừa chiều rộng');
  await rib('Ngắt trang', 'Đặt lại tất cả ngắt trang'); await go('A60'); await rib('Ngắt trang', 'Chèn ngắt trang');
  const b = await page.locator(G + '.pb-line.row.man').first().boundingBox(), t = await page.locator(G + 'td[data-a="A46"]').boundingBox();
  await page.mouse.move(b.x + 200, b.y + 3); await page.mouse.down(); await page.mouse.move(b.x + 200, t.y + 20, { steps: 4 }); await page.mouse.move(b.x + 200, t.y + 2, { steps: 3 }); await page.mouse.up(); await page.waitForTimeout(200);
  await state('kéo về hàng 46', '46*', '1-45×1-12 | 1-2,46-90×1-12'); expect.equal(await page.inputValue('.ribbon select[aria-label="Chiều rộng"]:visible'), '1 trang');
};
