/* Độ ổn định hiển thị văn bản Writer (góp ý 22:17 17/12/2026: "quan trọng là phần hiển thị nội dung văn bản, phải đảm bảo
   độ ổn định cao… phải tăng thêm nhiều ngữ cảnh với các chức năng"). Mỗi tình huống kiểm bất biến của trang như Word
   (W.check: chữ không lấn lề/khe trang, không khoảng trắng lạ đầu trang, đoạn sang trang sát lề trên) và:
   - W32: thu phóng mọi mức chỉ phóng to như ảnh – vị trí từng đoạn, số trang, chỗ ngắt dòng giữ nguyên như 100%
   - W31: thu phóng giữ đúng trang đang xem; lưới nhiều trang thẳng hàng (trang bìa cùng hàng với trang 1)
   - gõ/xóa quanh chỗ ngắt trang rồi xóa lại → bố cục trở về y như cũ (không "trôi" sau mỗi lần sửa)
   - bảng dài: không dòng chữ nào khuất dưới hàng tiêu đề lặp, ở mọi mức thu phóng
   - W34: Ranh giới văn bản – một vạch ngang hết vùng chữ ở ranh giới giữa hai đoạn
   Chạy được trên Chromium (WebView2 – Windows) và WebKit (WKWebView – macOS): PW_BROWSER=webkit. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
const W = require('./lib/wedit.cjs');

const zoomTo = async (page, pct) => {
  await page.evaluate(() => window.dispatchEvent(new CustomEvent('po-zoom', { detail: 'reset' })));
  const n = Math.round((pct - 100) / 10);
  for (let i = 0; i < Math.abs(n); i++) await page.evaluate((d) => window.dispatchEvent(new CustomEvent('po-zoom', { detail: d })), n > 0 ? 10 : -10);
  await W.settle(page, 450);
};
/** chữ ký bố cục: vị trí + cao từng khối cấp cao, số dòng của từng đoạn, số trang */
const LAYOUT = () => {
  // mỗi khối: trang của dòng đầu, vị trí dòng đầu trong trang (px chưa thu phóng), số dòng – đo theo ô trang trên màn hình
  // nên đúng cả khi lưới nhiều trang (cột CSS) đang bật
  const host = document.querySelector('.doc-host:not([hidden])') || document;
  const ed = host.querySelector('.mp-wrap .body-ed') || host.querySelector('.body-ed'); // lưới bản sao đứng trước tài liệu thật và mỗi ô chỉ mang phần của trang đó
  const sheets = [...host.querySelectorAll('.body-sec > .sheet')];
  const S = sheets.map((s) => s.getBoundingClientRect());
  const z = S[0].height / (sheets[0].offsetHeight || S[0].height);
  const pageOf = (r) => { let best = 0, bd = Infinity; S.forEach((p, k) => { const dx = r.left < p.left ? p.left - r.left : r.left > p.right ? r.left - p.right : 0; const dy = r.top < p.top ? p.top - r.top : r.top > p.bottom ? r.top - p.bottom : 0; if (dx + dy < bd) { bd = dx + dy; best = k; } }); return best; };
  const rg = document.createRange();
  const blocks = [...ed.children].filter((b) => !b.classList.contains('pg-gap')).map((b) => {
    // chỉ dòng CHỮ (nút văn bản) – khối đệm chia trang (.pg-gap) không tính
    const rs = [];
    const tw = document.createTreeWalker(b, NodeFilter.SHOW_TEXT);
    for (let n; (n = tw.nextNode());) { if (!n.data.trim() || n.parentElement.closest('.pg-gap')) continue; rg.selectNodeContents(n); rs.push(...[...rg.getClientRects()].filter((r) => r.height > 2 && r.width > 0.5)); }
    if (!rs.length) return null;
    // số dòng: gom các đỉnh dòng cách nhau < 2px (sai số làm tròn khi thu phóng)
    const ys = rs.map((r) => { const k = pageOf(r); return k * 1e5 + (r.top - S[k].top) / z; }).sort((a, b) => a - b);
    let n = 0, last = -Infinity; for (const y of ys) { if (y - last > 2) n++; last = y; }
    const k = pageOf(rs[0]);
    // vị trí dòng đầu làm tròn 2px (sai số dưới điểm ảnh khi phóng ở mức lẻ)
    return [k, +((rs[0].top - S[k].top) / z).toFixed(1), n];
  });
  return { pages: sheets.length, blocks };
};
const eqB = (x, y) => (x === null || y === null ? x === y : x[0] === y[0] && x[2] === y[2] && Math.abs(x[1] - y[1]) <= 1.5);
const sameLayout = (a, b) => a.pages === b.pages && a.blocks.length === b.blocks.length && a.blocks.every((x, i) => eqB(x, b.blocks[i]));
const diffAt = (a, b) => { const i = a.blocks.findIndex((x, k) => !eqB(x, b.blocks[k])); return `trang ${a.pages}/${b.pages}, khối ${i}: ${JSON.stringify(a.blocks[i])} ≠ ${JSON.stringify(b.blocks[i])}`; };

module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const errs = []; page.on('pageerror', (e) => errs.push(String(e)));
  const f = W.makeAdminDoc(out, 'stab-admin.docx', 40);
  await W.openDocx(page, baseURL, f);
  await W.check(page, expect, 'mở tệp', { caret: false });

  step('W32: thu phóng 50 → 200% chỉ phóng to như ảnh – từng đoạn, số dòng, số trang giữ nguyên như 100%');
  const base = await page.evaluate(LAYOUT);
  expect.ok(base.pages >= 4, `tài liệu nhiều trang (${base.pages})`);
  for (const z of [50, 70, 80, 90, 110, 125, 150, 200]) {
    await zoomTo(page, z);
    const l = await page.evaluate(LAYOUT);
    expect.ok(sameLayout(l, base), `bố cục ở ${z}% khác 100%: ${diffAt(l, base)}`);
    const r = await W.inv(page);
    expect.deepEqual(r.overflow, [], `${z}%: chữ tràn khỏi vùng chữ`);
  }
  await zoomTo(page, 100);

  step('W31: thu nhỏ/phóng to giữ đúng trang đang xem (cuộn tới trang 3 rồi đổi mức thu phóng)');
  const topPage = () => page.evaluate(() => {
    const sc = document.querySelector('.writer-scroll').getBoundingClientRect();
    // lưới bản sao (WebKit) đang hiện: trang đang xem là ô trang của lưới, không phải tài liệu thật (ẩn)
    const cells = [...document.querySelectorAll('.mp-mirror > .mp-cell:not(.cover)')];
    const S = (cells.length ? cells : [...document.querySelectorAll('.body-sec > .sheet')]).map((s) => s.getBoundingClientRect());
    const y = sc.top + 40; let best = -1, bd = Infinity;
    S.forEach((r, k) => { const d = y < r.top ? r.top - y : y > r.bottom ? y - r.bottom : 0; if (d < bd) { bd = d; best = k; } });
    return best + 1;
  });
  await page.evaluate(() => { const sc = document.querySelector('.writer-scroll'); const s = document.querySelectorAll('.body-sec > .sheet')[2]; sc.scrollTop += s.getBoundingClientRect().top - sc.getBoundingClientRect().top + 60; });
  await W.settle(page, 200);
  expect.equal(await topPage(), 3);
  for (const z of [80, 60, 120, 100]) { await zoomTo(page, z); expect.equal(await topPage(), 3, `ở ${z}% vẫn xem trang 3`); }

  step('W31: lưới nhiều trang khi thu nhỏ – các trang cùng hàng thẳng hàng, khoảng cách đều');
  await zoomTo(page, 40);
  const grid = await page.evaluate(() => [...(document.querySelector('.mp-mirror') ? document.querySelectorAll('.mp-mirror > .mp-cell') : document.querySelectorAll('.body-sec > .sheet'))].map((s) => { const r = s.getBoundingClientRect(); return [Math.round(r.left), Math.round(r.top), Math.round(r.width)]; }));
  const rows = new Map(); grid.forEach(([x, y]) => rows.set(y, (rows.get(y) ?? 0) + 1));
  if ([...rows.values()].some((n) => n > 1)) {
    const tops = [...rows.keys()].sort((a, b) => a - b);
    const pitch = tops.slice(1).map((t, i) => t - tops[i]);
    expect.ok(pitch.every((p) => Math.abs(p - pitch[0]) <= 1), `các hàng trang cách đều (${pitch})`);
    const xs = [...new Set(grid.map(([x]) => x))];
    expect.ok(xs.length <= Math.max(...rows.values()), `các cột trang thẳng hàng (${xs})`);
  }
  await zoomTo(page, 100);

  step('Gõ ở cuối trang 1 (đẩy dòng sang trang 2) rồi xóa đúng chừng ấy – bố cục về y như cũ; Hoàn tác cũng vậy');
  const tgt = await page.evaluate(() => {
    const S = document.querySelector('.body-sec > .sheet').getBoundingClientRect();
    const ps = [...document.querySelectorAll('.body-ed > p')].filter((p) => /^Nhiệm vụ \d+:/.test(p.textContent));
    let best = null; for (const p of ps) { const r = p.getBoundingClientRect(); if (r.bottom <= S.bottom) best = p; }
    const r = document.createRange(); r.selectNodeContents(best); const rc = [...r.getClientRects()].pop();
    const sc = document.querySelector('.writer-scroll'); sc.scrollTop += rc.top - innerHeight / 2;
    const rc2 = [...r.getClientRects()].pop();
    return { x: rc2.right - 1, y: rc2.top + rc2.height / 2 };
  });
  const before = await page.evaluate(LAYOUT);
  await page.mouse.click(tgt.x, tgt.y); await page.keyboard.press('End');
  const extra = ' Bổ sung một câu dài để đoạn văn này xuống thêm một hai dòng và đẩy phần sau sang trang kế tiếp như Word.';
  await page.keyboard.type(extra, { delay: 1 });
  await W.check(page, expect, 'sau khi gõ cuối trang 1', { wait: 600 });
  for (let i = 0; i < extra.length; i++) await page.keyboard.press('Backspace');
  await W.check(page, expect, 'sau khi xóa lại', { wait: 700 });
  const after = await page.evaluate(LAYOUT);
  expect.ok(sameLayout(after, before), `xóa lại chữ vừa gõ: bố cục về như cũ (${diffAt(after, before)})`);
  await page.keyboard.press('Enter'); await page.keyboard.press('Enter'); await page.keyboard.press('Enter');
  await W.check(page, expect, 'chèn 3 đoạn trống ở cuối trang', { wait: 600 });
  for (let i = 0; i < 6; i++) { await page.keyboard.press('ControlOrMeta+z'); await W.settle(page, 150); }
  await W.check(page, expect, 'hoàn tác', { wait: 600, caret: false });

  step('Gõ/xóa ở trang giữa khi đang xem 80% và 125% – vẫn không chữ nào lấn lề/khe trang');
  for (const z of [80, 125]) {
    await zoomTo(page, z);
    const p = await page.evaluate(() => {
      const S = [...document.querySelectorAll('.body-sec > .sheet')][1].getBoundingClientRect();
      const ps = [...document.querySelectorAll('.body-ed > p')].filter((p) => /^Nhiệm vụ \d+:/.test(p.textContent));
      const b = ps.find((p) => p.getBoundingClientRect().top > S.top + 20);
      const r = document.createRange(); r.selectNodeContents(b);
      const sc = document.querySelector('.writer-scroll'); sc.scrollTop += r.getClientRects()[0].top - innerHeight / 2;
      const rc = r.getClientRects()[0]; return { x: rc.left + 4, y: rc.top + rc.height / 2 };
    });
    await page.mouse.click(p.x, p.y); await page.keyboard.press('Home');
    await page.keyboard.type('Đoạn chèn thêm ở mức thu phóng khác. ', { delay: 1 }); await page.keyboard.press('Enter');
    await W.check(page, expect, `gõ ở ${z}%`, { wait: 600 });
    for (let i = 0; i < 4; i++) { await page.keyboard.press('ControlOrMeta+z'); await W.settle(page, 150); }
  }
  await zoomTo(page, 100);

  step('Bảng dài qua nhiều trang: không dòng chữ nào khuất dưới hàng tiêu đề lặp hay lấn lề, ở 100/75/150%');
  const lt = join(out, 'stab-long-table.docx');
  execFileSync('python3', ['-I', join(fixtures, 'make_long_table.py'), lt]);
  await W.openDocx(page, baseURL, lt, /Ý kiến thẩm định/);
  for (const z of [100, 75, 150]) {
    await zoomTo(page, z);
    const bad = await page.evaluate(() => {
      const pages = [...document.querySelectorAll('.sheet-ov')].map((o) => o.getBoundingClientRect());
      const k = 297 / pages[0].height;
      const pageOf = (y) => pages.findIndex((p) => y >= p.top - 2 && y <= p.bottom + 2);
      const hdrBot = {};
      document.querySelectorAll('.pg-ovl table.pg-hdr').forEach((h) => { const r = h.getBoundingClientRect(); const pg = pageOf(r.top); hdrBot[pg] = Math.max(hdrBot[pg] ?? 0, (r.bottom - pages[pg].top) * k); });
      const t = document.querySelector('.body-ed table'); const rows = [...t.rows].filter((r) => !r.classList.contains('pg-gap'));
      const out = []; const rg = document.createRange();
      rows.forEach((row, ri) => {
        const tw = document.createTreeWalker(row, NodeFilter.SHOW_TEXT);
        for (let n; (n = tw.nextNode());) {
          if (!n.data.trim() || n.parentElement.closest('.pg-gap')) continue;
          rg.selectNodeContents(n);
          for (const rc of rg.getClientRects()) {
            if (rc.height < 2) continue;
            const pg = pageOf(rc.top); if (pg < 0) { out.push(`khe trang: ${n.data.slice(0, 20)}`); continue; }
            const top = (rc.top - pages[pg].top) * k, bot = (rc.bottom - pages[pg].top) * k;
            if (top < 19.4 || bot > 297 - 19.4) out.push(`lấn lề trang ${pg + 1}: ${n.data.slice(0, 20)}`);
            else if (ri > 0 && hdrBot[pg] && top < hdrBot[pg] - 0.6) out.push(`khuất dưới tiêu đề trang ${pg + 1}: ${n.data.slice(0, 20)}`);
          }
        }
      });
      return out;
    });
    expect.deepEqual(bad, [], `bảng dài ở ${z}%`);
  }
  await zoomTo(page, 100);

  step('W34: Ranh giới văn bản (khung từng đoạn) – vạch ngang hết vùng chữ giữa hai đoạn, không khung thụt theo lề đoạn');
  await W.openDocx(page, baseURL, f);
  await page.locator('.tabs button:text-is("Xem"):visible').first().click();
  const bnd = page.locator('.ribbon button:has-text("Ranh giới văn bản")').first();
  const on = await page.evaluate(() => !!document.querySelector('.doc.show-bounds'));
  if (!on) {
    // bật ở chế độ Khung từng đoạn văn
    await bnd.click(); await W.settle(page, 300);
  }
  if (!(await page.evaluate(() => !!document.querySelector('.doc.show-bounds')))) {
    const menuBtn = page.locator('.ribbon button:has-text("Ranh giới văn bản") + button, .ribbon [aria-label*="Ranh giới"]').first();
    if (await menuBtn.count()) { await menuBtn.click(); await page.locator('text=Khung từng đoạn văn').first().click(); await W.settle(page, 300); }
  }
  const bl = await page.evaluate(() => {
    const ed = document.querySelector('.body-ed'); const ov = document.querySelector('.body-flow > .bnd-ovl');
    if (!ov) return null;
    const ws = [...ov.children].map((i) => parseFloat(i.style.width));
    const ys = [...ov.children].map((i) => parseFloat(i.style.top)).sort((a, b) => a - b);
    const dup = ys.filter((y, k) => k && y - ys[k - 1] < 4).length;
    const outline = getComputedStyle(ed.querySelector('p')).outlineStyle;
    return { n: ws.length, dup, allFull: ws.every((w) => Math.abs(w - ed.clientWidth) < 1), outline, paras: ed.querySelectorAll(':scope > p').length };
  });
  expect.ok(bl, 'có lớp vạch ranh giới');
  expect.ok(bl.n >= bl.paras * 0.8, `mỗi ranh giới đoạn có vạch (${bl.n} vạch / ${bl.paras} đoạn)`);
  expect.equal(bl.dup, 0, 'giữa hai đoạn chỉ MỘT vạch (không vạch đôi chân đoạn trên + đỉnh đoạn dưới)');
  expect.ok(bl.allFull, 'mọi vạch dài hết vùng chữ của trang');
  expect.equal(bl.outline, 'none', 'không còn khung chấm quanh từng đoạn');

  step('Góp ý 10:10 18/12: đoạn dưới Trước 48 pt, đoạn trên Sau 6 pt → vạch sát chân đoạn trên cách đúng 6 pt (như Word), không nằm giữa hai đoạn');
  await page.evaluate(() => {
    const ps = [...document.querySelectorAll('.body-ed > p')].filter((p) => /^Nhiệm vụ \d+:/.test(p.textContent));
    const b = ps[3]; b.style.marginTop = '48pt'; b.dataset.tBndProbe = '1';
    b.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await W.settle(page, 500);
  const pr = await page.evaluate(() => {
    const host = document.querySelector('.body-flow'); const hr = host.getBoundingClientRect(); const z = hr.height / host.offsetHeight;
    const b = document.querySelector('[data-t-bnd-probe]'); const a = b.previousElementSibling;
    const ab = (a.getBoundingClientRect().bottom - hr.top) / z, bt = (b.getBoundingClientRect().top - hr.top) / z;
    const mb = parseFloat(getComputedStyle(a).marginBottom);
    const ys = [...host.querySelectorAll(':scope > .bnd-ovl > i')].map((i) => parseFloat(i.style.top)).filter((y) => y > ab - 2 && y < bt + 2);
    return { ab, bt, mb, ys };
  });
  expect.equal(pr.ys.length, 1, `một vạch giữa hai đoạn (${JSON.stringify(pr)})`);
  expect.ok(Math.abs(pr.ys[0] - (pr.ab + pr.mb)) < 1.5, `vạch cách chân đoạn trên đúng khoảng Sau ${pr.mb.toFixed(1)} px (${JSON.stringify(pr)})`);
  expect.ok(pr.bt - pr.ys[0] > 40, 'khoảng Trước 48 pt của đoạn dưới nằm dưới vạch');
  const lb = await page.evaluate(LAYOUT);
  await page.evaluate(() => document.querySelector('.doc').classList.remove('show-bounds'));
  expect.ok(sameLayout(await page.evaluate(LAYOUT), lb), 'vạch ranh giới không đổi bố cục');

  step('Góp ý 08:05 18/12 (Mac): mở tệp, chuyển sang tệp khác một lúc (cửa sổ đổi cỡ, phông nạp lại khi tài liệu đang ẩn) rồi quay lại → nền trang và chỗ ngắt trang giữ nguyên');
  const vp = page.viewportSize();
  await page.click('.doc-tab.home');
  // mở thêm một tệp Word khác (đúng thao tác người dùng: đang mở tệp, mở tệp mới, quay lại tệp cũ)
  const f2 = W.makeAdminDoc(out, 'stab-admin-2.docx', 12);
  const [ch2] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]);
  await ch2.setFiles(f2);
  await page.waitForFunction(() => document.querySelectorAll('.doc-tab:not(.home)').length >= 2);
  await W.settle(page, 900);
  await page.click('.doc-tab.home');
  await page.click('button.launch.launch-writer');
  await page.waitForFunction(() => document.querySelectorAll('.doc-tab:not(.home)').length >= 3);
  await W.settle(page, 400);
  await page.setViewportSize({ width: Math.round(vp.width * 0.6), height: vp.height });
  await W.settle(page, 300);
  await page.evaluate(() => { document.fonts?.dispatchEvent?.(new Event('loadingdone')); window.dispatchEvent(new Event('resize')); });
  await page.setViewportSize(vp);
  await W.settle(page, 300);
  await page.locator('.doc-tab:not(.home)').first().click();
  await W.settle(page, 600);
  const back = await page.evaluate(LAYOUT);
  expect.ok(sameLayout(back, lb), `quay lại tệp: bố cục khác lúc trước – ${diffAt(back, lb)}`);
  expect.equal(errs.length, 0, `lỗi trang: ${errs.slice(0, 3).join(' | ')}`);
};
