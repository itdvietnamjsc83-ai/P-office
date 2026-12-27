/* Góp ý 27/12/2026 09:37–09:48 (bản Mac 1.0.21): "kích vào in thì bị treo phần mềm luôn"; "tìm kiếm 1 nội dung… thao tác nhanh là trang bị
   treo đơ"; "có 1 dòng tự nhiên bị giãn… thực tế dòng dưới liền dòng trên". Tài liệu dài hơn trăm trang, chạy cả trên WebKit (nhân của bản Mac):
   - mở bảng In, bấm In không đứng máy; mỗi trang in chỉ mang phần của trang đó (dữ liệu in không phình theo bình phương số trang),
     chữ từng trang in đúng bằng chữ của trang trên màn hình;
   - không có dòng chữ nào nằm trong lề, ngoài trang, hay hai dòng liền nhau của một đoạn bị tách xa ở giữa trang;
   - lưới nhiều trang của bản Mac: gõ một chữ vào ô tìm (hàng nghìn chỗ khớp) vẫn phản hồi, chỗ tô nằm đúng trên chữ, bấm kết quả thì trang
     chứa kết quả hiện ra, bấm vào trang thì con trỏ đặt đúng chữ vừa bấm. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
const W = require('./lib/wedit.cjs');

/** dòng chữ nằm sai chỗ: ngoài trang, trong lề trên/dưới, hoặc cách dòng trên của cùng đoạn quá xa mà vẫn cùng trang */
const STRAY = () => {
  const sec = document.querySelector('.mp-wrap > .body-sec') || document.querySelector('.body-sec'), z = sec.getBoundingClientRect().width / sec.offsetWidth;
  const S = [...sec.querySelectorAll(':scope > .sheet')].map((s) => s.getBoundingClientRect()), bad = [], r = document.createRange();
  for (const p of sec.querySelectorAll('.body-ed p, .body-ed li')) {
    if (p.closest('table, .toc') || p.querySelector('img, .kobj, .shape, br') || !p.textContent.trim()) continue;
    const ys = [], w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
    for (let n; (n = w.nextNode());) { if (!n.data.trim() || n.parentElement.closest('.pg-gap, .obj-layer, .kobj')) continue; r.selectNodeContents(n); for (const q of r.getClientRects()) if (q.width > 1) ys.push([q.top, q.bottom]); }
    ys.sort((a, b) => a[0] - b[0]);
    let last = null;
    for (const [t, b] of ys) {
      const m = (t + b) / 2, k = S.findIndex((s) => m >= s.top && m <= s.bottom);
      if (k < 0) { bad.push('ngoài trang: ' + p.textContent.slice(0, 40)); break; }
      if (last && last.k === k && t - last.t > (b - t) * 3.2) { bad.push(`trang ${k + 1} dòng bị giãn ${Math.round((t - last.t) / z)} px: ` + p.textContent.slice(0, 40)); break; }
      last = { t, k };
    }
  }
  return bad;
};

module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  await page.addInitScript(() => {
    // lưới bản sao của bản Mac, chạy được cả trên Chromium
    const o = CSS.supports.bind(CSS); CSS.supports = (a, b) => (/column-wrap|column-height/.test(String(a)) ? false : b === undefined ? o(a) : o(a, b));
    window.print = () => {};
  });
  const errs = []; page.on('pageerror', (e) => errs.push(String(e)));
  await page.setViewportSize({ width: 1400, height: 860 });
  const f = join(out, 'long-freeze.docx');
  execFileSync('python3', ['-I', join(fixtures, 'make_big_doc.py'), f, '10'], { timeout: 200000 });
  await W.openDocx(page, baseURL, f, /./); await W.settle(page, 1500);
  const n = await page.evaluate(() => document.querySelectorAll('.body-sec > .sheet').length);
  expect.ok(n > 80, `tài liệu dài (${n} trang)`);

  step('Ngắt trang giống nhau trên mọi máy: WebKit không được cắt phần lẻ của chiều cao dòng, viền bảng');
  const pitch = await page.evaluate(() => {
    const S = [...document.querySelectorAll('.body-sec > .sheet')], sec = document.querySelector('.body-sec'), z = sec.getBoundingClientRect().width / sec.offsetWidth;
    const h = (e) => e.getBoundingClientRect().height / z, T = [...document.querySelectorAll('.body-ed table')].filter((t) => t.rows.length === 5).slice(0, 2).map(h);
    const p = [...document.querySelectorAll('.body-ed p')].find((x) => !x.closest('table') && h(x) > 70 && !x.querySelector('.pg-gap, img'));
    return { n: S.length, T, p: h(p), y: ([...document.querySelectorAll('.body-ed p, .body-ed td')].at(-1).getBoundingClientRect().top - S.at(-1).getBoundingClientRect().top) / z };
  });
  // 138 trang như LibreOffice (trước 27/12 là 140: hàng mở đầu ô gộp dọc bị đẩy cả hàng sang trang sau, chưa ngắt theo dòng như Word);
  // các số khác là của bản Windows/Android (Chromium), bản Mac 1.0.21 có bảng thấp hơn 5 đến 7 px
  expect.equal(pitch.n, 138, 'số trang ' + JSON.stringify(pitch));
  for (const [v, w, d] of [[pitch.T[0], 227.7, 1], [pitch.T[1], 181.9, 1], [pitch.p, 91.66, 0.5], [pitch.y, 561.9, 6]]) expect.ok(Math.abs(v - w) < d, `cao dòng/bảng lệch: ${v} thay vì ${w} ` + JSON.stringify(pitch));

  step('Không dòng chữ nào bị giãn ra hay rơi vào lề trang');
  expect.deepEqual((await page.evaluate(STRAY)).slice(0, 5), []);
  const texts = await page.evaluate(() => {
    const S = [...document.querySelectorAll('.body-sec > .sheet')].map((s) => s.getBoundingClientRect()), T = S.map(() => 0), r = document.createRange();
    const w = document.createTreeWalker(document.querySelector('.body-ed'), NodeFilter.SHOW_TEXT);
    for (let t; (t = w.nextNode());) { if (!t.data.trim() || t.parentElement.closest('.sec-tag, .pg-ovl')) continue; for (const m of t.data.matchAll(/\S+/g)) { r.setStart(t, m.index); r.setEnd(t, m.index + m[0].length); const q = [...r.getClientRects()].pop(); if (!q || q.width < 0.5) continue; const y = (q.top + q.bottom) / 2, k = S.findIndex((s) => y >= s.top && y <= s.bottom); if (k >= 0) T[k]++; } }
    return T;
  });

  step('Mở bảng In và bấm In trên tài liệu dài: không đứng máy, dữ liệu in gọn');
  await page.click('.doc-host:not([hidden]) .tabs button:has-text("Tệp")');
  let t0 = Date.now();
  await page.click('.backstage aside button:text-is("In")'); await page.waitForSelector('.print-preview .po-page', { timeout: 60000 });
  await page.evaluate(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))));
  const open = Date.now() - t0;
  expect.ok(open < 12000, `mở bảng In ${open} ms`); // trước khi sửa: treo hàng phút
  t0 = Date.now();
  await page.click('.big-print'); await page.waitForFunction(() => window.__poPrint, null, { timeout: 90000 });
  const pr = await page.evaluate(() => ({ len: __poPrint.html.length, pages: __poPrint.pages, full: window.__poSliceFull || 0, why: window.__poSliceWhy }));
  expect.ok(Date.now() - t0 < 45000, `bấm In ${Date.now() - t0} ms`);
  const got = await page.evaluate(() => {
    const d = document.createElement('div'); d.innerHTML = __poPrint.html.replace(/^[\s\S]*?<body[^>]*>/, '').replace(/<script[\s\S]*?<\/script>/g, ''); const pg = [...d.querySelectorAll('.po-page')];
    return { n: pg.length, max: Math.max(...pg.map((x) => x.querySelectorAll('.body-ed p, .body-ed li').length)) };
  });
  const paras = await page.evaluate(() => document.querySelectorAll('.body-sec .body-ed p, .body-sec .body-ed li').length);
  expect.equal(got.n, pr.pages, 'đủ số trang in');
  expect.ok(pr.full <= n * 0.05, `số trang phải chép đủ cả tài liệu: ${pr.full}/${n} ${JSON.stringify((pr.why || []).slice(0, 3))}`);
  expect.ok(pr.full || got.max < paras / 4, `mỗi trang in chỉ mang phần của nó (nhiều nhất ${got.max}/${paras} đoạn)`);
  await page.evaluate(() => { window.__html = __poPrint.html; });
  // chữ từng trang in = chữ của trang trên màn hình (đếm chữ nhìn thấy trong khung trang)
  const shown = await page.evaluate(async (ks) => {
    const fr = document.createElement('iframe'); fr.style.cssText = 'position:fixed;left:0;top:0;width:1200px;height:900px;visibility:hidden'; document.body.append(fr);
    fr.contentDocument.open(); fr.contentDocument.write(__html); fr.contentDocument.close(); await new Promise((r) => setTimeout(r, 1200));
    const D = fr.contentDocument, pg = [...D.querySelectorAll('.po-page')], r = D.createRange();
    const res = ks.map((k) => { const b = pg[k].getBoundingClientRect(); let c = 0; const ed = pg[k].querySelector('.body-ed'); const w = D.createTreeWalker(ed, NodeFilter.SHOW_TEXT);
      for (let t; (t = w.nextNode());) { if (t.parentElement.closest('.sec-tag, .pg-ovl')) continue; for (const m of t.data.matchAll(/\S+/g)) { r.setStart(t, m.index); r.setEnd(t, m.index + m[0].length); const q = [...r.getClientRects()].pop(); if (!q || q.width < 0.5) continue; const y = (q.top + q.bottom) / 2; if (y >= b.top && y <= b.bottom) c++; } } return c; });
    fr.remove(); return res;
  }, [3, 8, 20, 41, 60, n - 1].filter((k) => k < n));
  const want = [3, 8, 20, 41, 60, n - 1].filter((k) => k < n).map((k) => texts[k]);
  expect.deepEqual(shown, want, 'số chữ thấy trên trang in = trên màn hình');
  await page.keyboard.press('Escape'); await page.waitForTimeout(300);
  if (await page.locator('.backstage').count()) await page.keyboard.press('Escape');
  await W.settle(page, 300);

  step('Lưới nhiều trang: gõ một chữ vào ô tìm vẫn phản hồi, chỗ tô nằm trên chữ');
  await page.evaluate(() => window.dispatchEvent(new CustomEvent('po-zoom', { detail: 'reset' })));
  for (let i = 0; i < 5; i++) await page.evaluate(() => window.dispatchEvent(new CustomEvent('po-zoom', { detail: -10 })));
  await page.waitForSelector('.mp-mirror .mp-cell'); await W.settle(page, 500);
  if (!(await page.locator('.nav-pane').count())) await page.keyboard.press('ControlOrMeta+f');
  const box = page.locator('.nav-pane .pane-search'); await box.waitFor();
  t0 = Date.now(); await box.fill('n'); await page.waitForSelector('.nav-res button'); await page.evaluate(() => new Promise((r) => setTimeout(r, 0)));
  expect.ok(Date.now() - t0 < 6000, `gõ một chữ vào ô tìm: ${Date.now() - t0} ms`);
  await box.fill('Chương 7'); await page.waitForTimeout(600);
  const cnt = await page.locator('.nav-res button').count(); expect.ok(cnt > 0, 'có kết quả');
  await page.locator('.nav-res button').last().click(); await page.waitForSelector('.mp-marks .find-cur'); await W.settle(page, 400);
  const hit = await page.evaluate(() => {
    const m = document.querySelector('.mp-marks .find-cur').getBoundingClientRect(), v = document.querySelector('.writer-scroll').getBoundingClientRect(), c = document.querySelector('.mp-marks .find-cur').closest('.mp-cell');
    const r = document.createRange(), w = document.createTreeWalker(c.querySelector('.mpm-sec .body-ed'), NodeFilter.SHOW_TEXT); let under = '';
    for (let t; (t = w.nextNode());) for (let i = 0; i < t.data.length; i++) { r.setStart(t, i); r.setEnd(t, i + 1); const q = [...r.getClientRects()].pop(); if (q && q.width && q.left + q.width / 2 > m.left && q.left + q.width / 2 < m.right && q.top + q.height / 2 > m.top && q.top + q.height / 2 < m.bottom) under += t.data[i]; }
    return { seen: m.top >= v.top && m.bottom <= v.bottom, under, x: m.right, y: (m.top + m.bottom) / 2 };
  });
  expect.ok(hit.seen, 'trang chứa kết quả cuộn vào khung nhìn'); expect.equal(hit.under.trim().toLowerCase(), 'chương 7', 'chỗ tô nằm đúng trên chữ');

  step('Bấm vào trang trong lưới: con trỏ đặt đúng sau chữ vừa bấm (tài liệu có trang ngang xen trang dọc)');
  await page.mouse.click(hit.x, hit.y); await page.waitForSelector('.mp-mirror', { state: 'detached' }); await W.settle(page, 400);
  const at = await page.evaluate(() => { const g = getSelection(), r = document.createRange(); r.selectNodeContents(g.anchorNode.parentElement.closest('p,h1,h2,h3,li,td')); r.setEnd(g.anchorNode, g.anchorOffset); return r.toString().replace(/\s+/g, ' ').slice(-9); });
  expect.ok(/chương 7?$/i.test(at), `con trỏ đứng sau “${at}”`);
  expect.deepEqual(errs, [], 'không có lỗi chạy');
};
