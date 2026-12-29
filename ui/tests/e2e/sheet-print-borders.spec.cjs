/* 29/12/2026 17:43 (S73): trên lưới hiện đủ viền thế nào thì in ra đủ như thế. In cả sổ ra PDF, vẽ lại ở 300 dpi rồi đo mực từng cạnh ô:
   cạnh có viền phải đủ độ dày (kể cả cạnh ngoài cùng sát phạm vi in), cạnh không viền phải trống. Đo cả trên lưới. */
const { join } = require('node:path'); const { readFileSync, writeFileSync, rmSync } = require('node:fs'); const { execFileSync } = require('node:child_process');
const W = { thin: 1, medium: 2, thick: 3 };
module.exports = async ({ page, browser, baseURL, expect, step, out, fixtures }) => {
  if (browser.browserType().name() !== 'chromium') { step('Chỉ chạy trên Chromium (cần xuất PDF)'); return; }
  const f = join(out, 'pb.xlsx'), j = join(out, 'pb.json'); execFileSync('python3', ['-I', join(fixtures, 'make_print_borders.py'), f, j]); const SP = JSON.parse(readFileSync(j, 'utf8'));
  await page.setViewportSize({ width: 1700, height: 1000 }); await page.goto(baseURL);
  const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]); await ch.setFiles(f);
  await page.waitForSelector('.cells td[data-a="A1"]'); await page.waitForSelector('.work-loading', { state: 'detached' }); await page.waitForTimeout(400);
  const ref = (t) => { const m = /^([A-Z]+)(\d+)$/.exec(t); return m && [+m[2], [...m[1]].reduce((a, x) => a * 26 + x.charCodeAt(0) - 64, 0)]; };
  /** mực (tổng độ đậm 0–1 theo điểm ảnh) của một đường cắt ngang cạnh ô, lấy lớn nhất trên vài vị trí dọc cạnh (nét đứt) */
  const ink = (im, x, y, vert, half, along) => { let best = 0; for (let t = -along; t <= along; t++) { let s = 0; for (let k = -half; k <= half; k++) { const px = Math.round(vert ? x + k : x + t), py = Math.round(vert ? y + t : y + k); if (px >= 0 && py >= 0 && px < im.w && py < im.h) s += Math.max(0, im.bg(px, py) - im.d[py * im.w + px]) / 255; } if (s > best) best = s; } return best; };
  /** đo mọi cạnh của các ô (box, unit: điểm ảnh; viền in giữ độ dày của kiểu nét, không theo tỉ lệ trang) */
  const check = (sp, im, cells, unit, what) => {
    const bad = [], got = {};
    for (const q of cells) { const p = ref(q.t); if (!p) continue; const m = sp.merges.find((x) => x[0] === p[0] && x[1] === p[1]) ?? [p[0], p[1], p[0], p[1]], nr = m[2] - m[0] + 1, nc = m[3] - m[1] + 1;
      const side = []; for (let k = 0; k < nr; k++) { const y = q.y + (q.h * (k + 0.5)) / nr; side.push([sp.V[`${m[0] + k},${m[1] - 1}`], q.x, y, true, 'trái'], [sp.V[`${m[0] + k},${m[3]}`], q.x + q.w, y, true, 'phải']); }
      for (let k = 0; k < nc; k++) { const x = q.x + (q.w * (k + 0.8)) / nc; side.push([sp.H[`${m[0] - 1},${m[1] + k}`], x, q.y, false, 'trên'], [sp.H[`${m[2]},${m[1] + k}`], x, q.y + q.h, false, 'dưới']); }
      for (const [st, x, y, v, n] of side) { const s = ink(im, x, y, v, Math.max(3, Math.round(2.4 * unit)), Math.max(2, Math.ceil(4 * unit))) / unit; if (!st) { if (s > 0.35) bad.push(`${q.t} cạnh ${n} không viền mà có nét ${s.toFixed(2)}`); continue; }
        (got[st] ??= []).push([s, q.t, n]); }
    }
    let n = 0;
    for (const st in got) { const l = got[st].map((x) => x[0]).sort((a, b) => a - b), mid = W[st] ?? l[l.length >> 1]; n += l.length; for (const [s, a, k] of got[st]) if (s < mid * 0.72 || s > mid * 1.5 + 0.2) bad.push(`${a} cạnh ${k} (${st}) đậm ${s.toFixed(2)}, cần ${mid.toFixed(2)}`); if (!W[st] && mid < 0.4) bad.push(`nét ${st} quá mờ ${mid.toFixed(2)}`); }
    expect.ok(n > 20, `${what}: đo được ${n} cạnh`); expect.ok(!bad.length, `${what}: ${bad.length}/${n} cạnh sai\n${bad.slice(0, 8).join('\n')}`); return n;
  };
  const names = Object.keys(SP);
  step('Trên lưới: mọi cạnh viền hiện đủ');
  for (const k of names.filter((x) => x !== 'Nhiều trang')) {
    await page.locator('.sheet-tabs:visible button:not(.add)').filter({ hasText: new RegExp(`^\\s*${k}\\s*$`) }).first().click(); await page.waitForTimeout(180);
    await page.locator('.doc-host:not([hidden]) .namebox').first().fill('L30'); await page.keyboard.press('Enter'); await page.waitForTimeout(120); await page.evaluate(() => { const e = document.querySelector('.doc-host:not([hidden]) .sheet-scroll:not(.pane)'); e.scrollTop = 0; e.scrollLeft = 0; }); await page.waitForTimeout(80);
    const vw = await page.$eval('.doc-host:not([hidden]) .sheet-scroll:not(.pane)', (e) => { const q = e.getBoundingClientRect(); return { r: q.right - 20, b: q.bottom - 20 }; });
    // nét của lưới nằm ở cạnh phải, dưới trong ô → tâm nét lùi vào nửa nét, cửa sổ đo đủ rộng nên không cần bù
    const cells = (await page.$$eval('.doc-host:not([hidden]) .sheet-scroll:not(.pane) td[data-a]', (x) => x.filter((e) => /^[A-Z]+\d+$/.test(e.textContent.trim())).map((e) => { const q = e.getBoundingClientRect(); return { t: e.textContent.trim(), x: q.left - 0.5, y: q.top - 0.5, w: q.width, h: q.height }; }))).filter((q) => q.x + q.w < vw.r && q.y + q.h < vw.b);
    const png = (await page.screenshot()).toString('base64');
    const g = await page.evaluate(async (d) => { const im = new Image(); im.src = 'data:image/png;base64,' + d; await im.decode(); const c = document.createElement('canvas'); c.width = im.width; c.height = im.height; const x = c.getContext('2d'); x.drawImage(im, 0, 0); const a = x.getImageData(0, 0, c.width, c.height).data; let s = ''; for (let i = 0; i < a.length; i += 4) s += String.fromCharCode(a[i + 1]); return { w: c.width, h: c.height, s: btoa(s) }; }, png);
    check(SP[k], { w: g.w, h: g.h, d: Buffer.from(g.s, 'base64'), bg: () => (k === 'Tô nền' ? 235 : 255) }, cells, 1, 'lưới ' + k);
  }
  step('In toàn bộ sổ ra PDF');
  await page.keyboard.press('Control+p'); await page.waitForSelector('.print-page .big-print'); await page.locator('label.field:has-text("Nội dung in") select').selectOption('book'); await page.waitForTimeout(500);
  await page.evaluate(() => { window.__poPrint = undefined; }); await page.click('.print-page .big-print'); await page.waitForFunction(() => !!window.__poPrint);
  const pg = await browser.newPage({ viewport: { width: 1300, height: 1000 } }); await pg.setContent(await page.evaluate(() => window.__poPrint.html), { waitUntil: 'load' }); await pg.emulateMedia({ media: 'print' }); await pg.waitForTimeout(300);
  const pages = await pg.$$eval('.po-page', (x) => x.map((p) => { const b = p.getBoundingClientRect(); const t = p.querySelector('.po-grid'); return { w: b.width, z: t.getBoundingClientRect().width / parseFloat(t.style.width), cells: [...p.querySelectorAll('.po-grid td')].filter((e) => /^[A-Z]+\d+$/.test(e.textContent.trim())).map((e) => { const q = e.getBoundingClientRect(); return { t: e.textContent.trim(), x: q.left - b.left, y: q.top - b.top, w: q.width, h: q.height }; }) }; }));
  const pdf = join(out, 'pb.pdf'); writeFileSync(pdf, await pg.pdf({ preferCSSPageSize: true, printBackground: true })); await pg.close();
  // trang nào của trang tính nào: theo thứ tự in, mỗi trang tính bắt đầu bằng ô đầu bảng
  const order = []; { let si = -1; for (const p of pages) { const top = names[si + 1] && (names[si + 1] === 'Nhiều trang' ? 'A1' : 'A2'); const first = p.cells[0].t; const cur = names[si]; if (top && first === top && !(cur === 'Nhiều trang' && p.cells.length > 0 && top === 'A1')) si++; order.push(names[si]); } }
  expect.equal(new Set(order).size, names.length, 'mọi trang tính đều có trang in: ' + order.join(', '));
  let edges = 0; const err = [];
  for (let i = 0; i < pages.length; i++) {
    const b = join(out, 'pb-1'); execFileSync('pdftoppm', ['-gray', '-r', '300', '-f', String(i + 1), '-l', String(i + 1), '-singlefile', pdf, b]);
    const raw = readFileSync(b + '.pgm'); const m = /^P5\s+(\d+)\s+(\d+)\s+255\s/.exec(raw.subarray(0, 40).toString('latin1')), im = { w: +m[1], h: +m[2], d: raw.subarray(m[0].length), bg: () => (order[i] === 'Tô nền' ? 235 : 255) }, k = 300 / 96;
    try { edges += check(SP[order[i]], im, pages[i].cells.map((q) => ({ t: q.t, x: q.x * k, y: q.y * k, w: q.w * k, h: q.h * k })), k, `trang in ${i + 1} (${order[i]}, tỉ lệ ${pages[i].z.toFixed(2)})`); } catch (e) { err.push(e.message); }
    rmSync(b + '.pgm');
  }
  step(`Bản in: đã đo ${edges} cạnh viền trên ${pages.length} trang`);
  expect.ok(!err.length, err.join('\n'));
};
