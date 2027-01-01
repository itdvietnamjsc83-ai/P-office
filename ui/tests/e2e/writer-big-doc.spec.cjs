/* Góp ý 17/12/2026 13:04 (W28): "Cho chạy thêm kịch bản vận hành thử với nhiều tình huống như tài liệu vài trăm trang có đủ
   ngữ cảnh bảng dài ngắn, hình vẽ, chữ to nhỏ, màu chữ, mục lục, vẽ… xem có vận hành đúng ngữ cảnh chưa".
   Tệp Word ~290 trang (fixtures/make_big_doc.py, lưu như Word 2016): trang bìa, MỤC LỤC (trường TOC trong khối nội dung
   docPartGallery "Table of Contents", 335 dòng), 22 chương (Heading 1 sang trang mới), đầu trang có viền, chân trang
   "Trang PAGE / NUMPAGES", trang đầu khác; chữ đậm/nghiêng/gạch, màu, tô sáng, Arial, cỡ 9–24; danh sách; bảng ngắn, bảng dài
   60–140 hàng (lặp hàng tiêu đề, hàng không cho ngắt, ô gộp); ảnh + chú thích; hình vẽ neo đoạn; một section nằm ngang.
   Đối chiếu như mở trên Word: trang của từng đề mục theo LibreOffice (bản dựng thử ghi ở <tệp>.pages.json).
   Chương 6 nằm ngang: P.Office chưa đổi khổ giấy theo section (W29) → so trang tuyệt đối tới hết chương 5, các chương sau
   so độ dài chương và vị trí đề mục trong chương. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
const { readFileSync } = require('node:fs');
const W = require('./lib/wedit.cjs');

/** đề mục của tài liệu (không tính dòng mục lục) và trang của nó (từ 1) */
const HEADS = () => {
  const S = [...document.querySelectorAll('.body-sec .sheet')].map((s) => s.getBoundingClientRect());
  const pageOf = (y) => { const k = S.findIndex((s) => y >= s.top - 1 && y < s.bottom + 1); return k + 1; };
  return [...document.querySelectorAll('.body-ed h1:not(.title), .body-ed h2, .body-ed h3')].filter((h) => !h.closest('.toc'))
    .map((h) => ({ lv: +h.tagName[1], text: h.textContent.replace(/\s+/g, ' ').trim(), page: pageOf(h.getBoundingClientRect().top) }));
};
const nPages = (page) => page.evaluate(() => JSON.parse(document.querySelector('.body-flow').dataset.margins).t.length);
const chapOf = (t) => +(/^(?:Chương )?(\d+)[.]/.exec(t) || [])[1];

module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const f = join(out, 'big-doc.docx');
  execFileSync('python3', ['-I', join(fixtures, 'make_big_doc.py'), f, '22'], { timeout: 300000 });
  const lo = JSON.parse(readFileSync(f.replace(/\.docx$/, '.pages.json'), 'utf8'));
  const errs = []; page.on('pageerror', (e) => errs.push(String(e)));
  const invOk = async (what) => {
    const v = await W.inv(page);
    expect.equal(v.overflow.length + v.topGap.length + v.badPush.length, 0, `${what}: chữ/ảnh lấn lề hoặc khoảng trắng lạ đầu trang: ${JSON.stringify({ o: v.overflow.slice(0, 2), t: v.topGap.slice(0, 2), p: v.badPush.slice(0, 2) })}`);
    return v;
  };
  /** so trang đề mục với LibreOffice: tuyệt đối tới hết chương 5; chương khác (trừ chương 6 nằm ngang – W29) so trong chương */
  const cmpLo = (hs, what) => {
    expect.equal(hs.length, lo.heads.length, `${what}: số đề mục`);
    const h1P = {}, h1L = {};
    hs.forEach((h, i) => { expect.equal(h.text, lo.heads[i][1].replace(/\s+/g, ' ').trim(), `${what}: đề mục thứ ${i + 1}`); if (h.lv === 1) { h1P[chapOf(h.text)] = h.page; h1L[chapOf(h.text)] = lo.heads[i][2]; } });
    const bad = [];
    hs.forEach((h, i) => {
      const c = chapOf(h.text), l = lo.heads[i][2];
      if (c <= 5 && Math.abs(h.page - l) > 1) bad.push(`${h.text.slice(0, 24)}: trang ${h.page}, Word/LibreOffice ${l}`);
      if (c !== 6 && Math.abs((h.page - h1P[c]) - (l - h1L[c])) > 1) bad.push(`${h.text.slice(0, 24)}: trang thứ ${h.page - h1P[c] + 1} của chương, Word/LibreOffice ${l - h1L[c] + 1}`);
    });
    for (let c = 1; c < 22; c++) if (c !== 6 && Math.abs((h1P[c + 1] - h1P[c]) - (h1L[c + 1] - h1L[c])) > 1) bad.push(`chương ${c} dài ${h1P[c + 1] - h1P[c]} trang, Word/LibreOffice ${h1L[c + 1] - h1L[c]}`);
    expect.equal(bad.length, 0, `${what}: trang đề mục khác Word: ${bad.slice(0, 5).join(' | ')}`);
  };

  step('Mở tệp ~290 trang: hiện chữ nhanh, chia trang xong, không báo thành phần chưa hỗ trợ (mục lục là khối nội dung của Word)');
  const t0 = Date.now();
  await W.openDocx(page, baseURL, f, /HẾT TÀI LIỆU/);
  await page.waitForFunction(() => JSON.parse(document.querySelector('.body-flow')?.dataset.margins || '{"t":[]}').t.length > 200, null, { timeout: 60000 });
  await W.settle(page, 1500);
  const openMs = Date.now() - t0;
  expect.ok(openMs < 30000, `mở tệp mất ${openMs} ms`);
  const info = await page.locator('.info-bar').textContent().catch(() => '');
  expect.ok(!/Điều khiển nội dung|mục lục/i.test(info || ''), 'mục lục Word bị coi là thành phần chưa hỗ trợ: ' + info);
  const N = await nPages(page);
  expect.ok(N > 250, `số trang ${N}`);
  await invOk('mở tệp');
  let hs = await page.evaluate(HEADS);
  cmpLo(hs, 'mở tệp');

  step('Mục lục: 335 dòng theo kiểu TOC 1–3 của tệp, dấu chấm dẫn, số trang như ghi trong tệp; Cập nhật mục lục → số trang thật của đề mục');
  const toc = await page.evaluate(() => {
    const t = document.querySelectorAll('.body-ed > .toc[data-toc]');
    const rows = [...(t[0]?.querySelectorAll('.toc-row') ?? [])];
    const st = (r) => getComputedStyle(r);
    return {
      n: t.length, rows: rows.length, ps: [...new Set(rows.map((r) => r.dataset.ps))].sort(),
      texts: rows.map((r) => (r.querySelector('.toc-t')?.textContent ?? r.textContent).replace(/\s+/g, ' ').trim()),
      pages: rows.map((r) => r.querySelector('.toc-p')?.textContent.trim()),
      b1: st(rows[0]).fontWeight, ind: rows.slice(0, 3).map((r) => parseFloat(st(r).paddingLeft) + parseFloat(st(r).marginLeft)),
      lead: rows[0]?.querySelector('.toc-d')?.className ?? '',
    };
  });
  expect.equal(toc.n, 1, 'một mục lục');
  expect.equal(toc.rows, lo.heads.length, 'số dòng mục lục = số đề mục');
  expect.deepEqual(toc.ps, ['TOC1', 'TOC2', 'TOC3'], 'dòng mục lục dùng kiểu TOC 1–3 của tệp');
  expect.ok(+toc.b1 >= 600, 'TOC 1 chữ đậm như kiểu trong tệp');
  expect.ok(toc.ind[0] < toc.ind[1] && toc.ind[1] < toc.ind[2], 'TOC 2, 3 thụt vào: ' + toc.ind);
  expect.ok(/\bdots?\b/.test(toc.lead), 'dấu chấm dẫn tới số trang như tệp: ' + toc.lead);
  hs.forEach((h, i) => { expect.ok(toc.texts[i].startsWith(h.text.slice(0, 20)), `dòng mục lục ${i + 1}: ${toc.texts[i]}`); });
  // mở tệp: mục lục giữ đúng các dòng và số trang GHI TRONG TỆP (Word mở tệp cũng không tự tính lại; tệp mẫu ghi số trang theo LibreOffice,
  // lệch trang thật ở đây tối đa 1 trang); bấm Cập nhật mục lục thì mọi số trang là trang thật của đề mục
  const tocBad = lo.heads.map((h, i) => (String(h[2]) !== toc.pages[i] ? `${h[1].slice(0, 20)}: ${toc.pages[i]} ≠ ${h[2]} ghi trong tệp` : '')).filter(Boolean);
  expect.equal(tocBad.length, 0, 'mở tệp: số trang trong mục lục phải đúng như ghi trong tệp: ' + tocBad.slice(0, 3).join(' | '));
  await page.locator('.body-ed > .toc .toc-row').first().click({ button: 'right' });
  await page.click('.pop-menu button:has-text("Cập nhật mục lục")');
  await W.settle(page, 1500);
  const hs2 = await page.evaluate(HEADS);
  const pg2 = await page.evaluate(() => [...document.querySelectorAll('.body-ed > .toc[data-toc] .toc-row')].map((r) => r.querySelector('.toc-p')?.textContent.trim()));
  const tocBad2 = hs2.map((h, i) => (String(h.page) !== pg2[i] ? `${h.text.slice(0, 20)}: ${pg2[i]} ≠ ${h.page}` : '')).filter(Boolean);
  expect.equal(pg2.length, hs2.length, 'Cập nhật mục lục giữ đủ dòng');
  expect.equal(tocBad2.length, 0, 'sau Cập nhật mục lục, số trang là trang thật: ' + tocBad2.slice(0, 3).join(' | '));

  step('Đầu/chân trang: trang bìa không có (trang đầu khác), các trang sau có đầu trang nghiêng xám viền dưới, "Trang N / tổng"');
  const hf = await page.evaluate((ks) => ks.map((k) => {
    const ov = document.querySelectorAll('.sheet-ov')[k - 1];
    const h = ov.querySelector('.hf.hdr'), fo = ov.querySelector('.hf.ftr');
    const hp = h.querySelector('.slot p, .slot div, .slot span') || h.querySelector('.slot');
    return { k, hdr: h.textContent.replace(/\s+/g, ' ').trim(), ftr: fo.textContent.replace(/[\s\u200b]+/g, ' ').trim(), it: getComputedStyle(hp).fontStyle };
  }), [1, 2, 150, N]);
  expect.equal(hf[0].hdr + hf[0].ftr, '', 'trang bìa không có đầu/chân trang');
  for (const x of hf.slice(1)) {
    expect.ok(x.hdr.includes('Báo cáo nghiên cứu khả thi – Dự án chuyển đổi số tỉnh'), `đầu trang trang ${x.k}: ${x.hdr}`);
    expect.equal(x.ftr, `Trang ${x.k} / ${N}`, `chân trang trang ${x.k}`);
  }

  step('Phông, cỡ, màu theo tệp: Heading 1 đỏ 16 giữa, Heading 2 xanh 14, Heading 3 nghiêng, thân Times 13 thụt 1 cm, tô sáng, Arial, chữ 20 và 9');
  const fm = await page.evaluate(() => {
    const ed = document.querySelector('.body-ed');
    const cs = (e) => getComputedStyle(e);
    const h1 = [...ed.querySelectorAll(':scope > h1')][0], h2 = ed.querySelector(':scope > h2'), h3 = ed.querySelector(':scope > h3');
    const body = h1.nextElementSibling;
    const spans = [...ed.querySelectorAll(':scope > p span, :scope > p mark')];
    const hl = spans.filter((s) => cs(s).backgroundColor === 'rgb(255, 255, 0)').length;
    // run Arial 12 là chữ nhỏ nhất của đoạn → phông/cỡ ghi ở thẻ đoạn, chữ không bọc span: đếm theo nút chữ
    let arial = 0;
    for (const p of ed.querySelectorAll(':scope > p')) { const w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT); let t; while ((t = w.nextNode())) { if (!t.data.trim()) continue; const e = t.parentElement; if (/Arial/.test(cs(e).fontFamily) && Math.abs(parseFloat(cs(e).fontSize) - 16) < 0.2) arial++; } }
    const big = [...ed.querySelectorAll(':scope > p')].find((p) => /^Lưu ý quan trọng/.test(p.textContent));
    const small = [...ed.querySelectorAll(':scope > p')].find((p) => /^Ghi chú cỡ chữ nhỏ/.test(p.textContent));
    const leaf = (p) => { let e = p; while (e.firstElementChild && e.firstElementChild.textContent === e.textContent) e = e.firstElementChild; return e; };
    const title = [...ed.querySelectorAll(':scope > p')].find((p) => /^BÁO CÁO NGHIÊN CỨU KHẢ THI/.test(p.textContent));
    const o = (e) => ({ fs: Math.round(parseFloat(cs(e).fontSize) * 10) / 10, c: cs(e).color, w: +cs(e).fontWeight, it: cs(e).fontStyle, al: cs(e).textAlign, ff: cs(e).fontFamily, ti: Math.round(parseFloat(cs(e).textIndent) * 10) / 10 });
    return { h1: o(h1), h2: o(h2), h3: o(h3), body: o(body), hl, arial, big: o(leaf(big)), small: o(leaf(small)), title: o(leaf(title)) };
  });
  expect.deepEqual([fm.h1.fs, fm.h1.c, fm.h1.w >= 600, fm.h1.al], [21.3, 'rgb(192, 0, 0)', true, 'center'], 'Heading 1: ' + JSON.stringify(fm.h1));
  expect.deepEqual([fm.h2.fs, fm.h2.c, fm.h2.w >= 600], [18.7, 'rgb(31, 78, 121)', true], 'Heading 2: ' + JSON.stringify(fm.h2));
  expect.deepEqual([fm.h3.fs, fm.h3.it], [17.3, 'italic'], 'Heading 3: ' + JSON.stringify(fm.h3));
  expect.ok(/Times New Roman/.test(fm.body.ff) && fm.body.fs === 17.3 && Math.abs(fm.body.ti - 37.8) < 0.3 && fm.body.al === 'justify', 'đoạn thân: ' + JSON.stringify(fm.body));
  expect.ok(fm.hl > 20, `chữ tô sáng vàng: ${fm.hl}`);
  expect.ok(fm.arial > 20, `chữ Arial 12: ${fm.arial}`);
  expect.deepEqual([fm.big.fs, fm.big.w >= 600], [26.7, true], 'chữ cỡ 20: ' + JSON.stringify(fm.big));
  expect.deepEqual([fm.small.fs, fm.small.it], [12, 'italic'], 'chữ cỡ 9: ' + JSON.stringify(fm.small));
  expect.deepEqual([fm.title.fs, fm.title.c], [32, 'rgb(156, 0, 6)'], 'tiêu đề bìa cỡ 24 đỏ sẫm: ' + JSON.stringify(fm.title));

  step('Bảng dài: hàng tiêu đề lặp ở đầu mỗi trang bảng chạy tiếp; ảnh, hình vẽ nằm trong trang, hình theo đoạn neo');
  const tb = await page.evaluate(() => {
    const S = [...document.querySelectorAll('.body-sec .sheet')].map((s) => s.getBoundingClientRect());
    const pageOf = (y) => S.findIndex((s) => y >= s.top - 1 && y < s.bottom + 1);
    const ovl = [...document.querySelectorAll('.pg-ovl table.pg-hdr')];
    const res = [];
    document.querySelectorAll('.body-ed > table').forEach((t) => {
      if (!t.querySelector('tr [data-hdr="1"], thead')) return;
      const rg = document.createRange(); const pgs = new Set();
      const tw = document.createTreeWalker(t, NodeFilter.SHOW_TEXT);
      for (let n; (n = tw.nextNode());) { if (!n.data.trim() || n.parentElement.closest('.pg-gap')) continue; rg.selectNodeContents(n); for (const r of rg.getClientRects()) if (r.height > 2) pgs.add(pageOf(r.top)); }
      const cont = [...pgs].sort((a, b) => a - b).slice(1);
      const got = ovl.filter((o) => o.__t === t).map((o) => pageOf(o.getBoundingClientRect().top));
      res.push({ cap: (t.previousElementSibling?.textContent || '').slice(0, 12), cont, miss: cont.filter((k) => !got.includes(k)) });
    });
    const imgs = document.querySelectorAll('.body-ed img').length;
    const shp = [...document.querySelectorAll('.body-ed .wsh[data-anc]')].filter((s) => /Khối \d+A/.test(s.textContent)).map((s) => {
      const p = s.closest('.body-ed > *'); return { dy: Math.round(s.getBoundingClientRect().top - p.getBoundingClientRect().top), same: pageOf(s.getBoundingClientRect().top) === pageOf(p.getBoundingClientRect().top) };
    });
    return { res, imgs, shp };
  });
  const longT = tb.res.filter((r) => r.cont.length);
  expect.ok(longT.length >= 5, `bảng dài nhiều trang: ${longT.length}`);
  for (const r of tb.res) expect.equal(r.miss.length, 0, `${r.cap}: thiếu hàng tiêu đề lặp ở trang ${r.miss}`);
  expect.ok(tb.imgs >= 15, `ảnh: ${tb.imgs}`);
  expect.equal(tb.shp.length, 11, 'hình chữ nhật "Khối kA" của 11 sơ đồ');
  for (const s of tb.shp) expect.ok(s.same && s.dy > -5 && s.dy < 120, 'hình vẽ phải ở ngay đoạn neo: ' + JSON.stringify(s));
  const shp0 = tb.shp.map((s) => s.dy);

  step('Ctrl+bấm dòng mục lục → con trỏ tới đề mục (như Word); ngăn Dẫn hướng liệt kê đủ đề mục, bấm để tới; Ctrl+G tới trang 200');
  const target = hs.findIndex((h) => /^12\.3\./.test(h.text));
  await page.locator('.body-ed .toc .toc-row').nth(target).scrollIntoViewIfNeeded();
  await page.locator('.body-ed .toc .toc-row').nth(target).click({ modifiers: ['ControlOrMeta'] });
  await W.settle(page, 300);
  const at = async () => page.evaluate(() => { const n = getSelection().anchorNode; const h = (n?.nodeType === 1 ? n : n?.parentElement)?.closest('h1,h2,h3'); const r = h?.getBoundingClientRect(); const v = document.querySelector('.writer-scroll')?.getBoundingClientRect(); return { h: h?.textContent.slice(0, 30) ?? '', vis: !!r && !!v && r.top >= v.top - 2 && r.bottom <= v.bottom }; });
  let a = await at();
  expect.ok(a.h.startsWith(hs[target].text.slice(0, 20)) && a.vis, 'Ctrl+bấm mục lục: ' + JSON.stringify(a));
  await page.keyboard.press('ControlOrMeta+KeyF');
  await page.waitForSelector('.pane.left .nav-list');
  expect.equal(await page.locator('.pane.left .nav-list button').count(), lo.heads.length, 'ngăn Dẫn hướng: đủ đề mục');
  const t2 = hs.findIndex((h) => /^Chương 20\./.test(h.text));
  await page.locator('.pane.left .nav-list button').nth(t2).click();
  await W.settle(page, 300);
  a = await at();
  expect.ok(a.h.startsWith('Chương 20.') && a.vis, 'bấm đề mục ở ngăn Dẫn hướng: ' + JSON.stringify(a));
  await page.keyboard.press('Escape');
  await page.locator('.tabs button:text-is("Xem"):visible').first().click();
  await page.click('button:has-text("Ngăn Dẫn hướng")');
  expect.equal(await page.locator('.pane.left .nav-list').count(), 0, 'tắt ngăn Dẫn hướng');
  await W.caretAt(page, /^Chương 20\./, 'start');
  await page.keyboard.press('ControlOrMeta+KeyG');
  await page.waitForSelector('.fr-goto');
  await page.selectOption('.fr-goto select[size]', 'page');
  await page.fill('.fr-goto input', '200');
  await page.click('.dlg .dlg-foot button:has-text("Đi tới")');
  await page.click('.dlg .dlg-foot button:has-text("Đóng")');
  await W.settle(page, 300);
  const pg200 = await page.evaluate(() => { const n = getSelection().anchorNode; const e = n.nodeType === 1 ? n : n.parentElement; const S = [...document.querySelectorAll('.body-sec .sheet')].map((s) => s.getBoundingClientRect()); const o = getSelection().anchorOffset, g = document.createRange(); if (n.nodeType === 3) { g.setStart(n, Math.min(o, n.length - 1)); g.setEnd(n, Math.min(o, n.length - 1) + 1); } else { const t = document.createTreeWalker(e, 4); let c = t.nextNode(); const at = n.childNodes[o]; while (c && at && !at.contains(c) && !(at.compareDocumentPosition(c) & 4)) c = t.nextNode(); g.selectNodeContents(c || e); } /* chữ ngay sau con trỏ: đoạn có thể vắt từ trang trước */ const y = (g.getClientRects()[0] || e.getBoundingClientRect()).top; return S.findIndex((s) => y >= s.top - 1 && y < s.bottom + 1) + 1; });
  expect.equal(pg200, 200, 'Ctrl+G › Trang 200: con trỏ ở trang 200');

  step('Gõ chữ và Enter giữa tài liệu dài: phản hồi nhanh (không khựng), chia trang lại đúng, mục lục cập nhật số trang, Ctrl+Z trả lại');
  const sig0 = await W.docSig(page);
  await page.evaluate(() => { window.__lt = []; new PerformanceObserver((l) => l.getEntries().forEach((e) => window.__lt.push(e.duration))).observe({ type: 'longtask', buffered: false }); });
  await W.caretAt(page, /^9\.2\.1\./, 'end');
  for (let i = 0; i < 12; i++) { await page.keyboard.press('Enter'); await page.waitForTimeout(60); }
  await W.settle(page, 800);
  for (const c of 'Thêm một đoạn mới giữa tài liệu') { await page.keyboard.type(c); await page.waitForTimeout(40); }
  await W.settle(page, 800);
  const lt = await page.evaluate(() => window.__lt);
  const maxLt = Math.max(0, ...lt);
  expect.ok(maxLt < 450, `mỗi phím gõ/Enter phải xử lý nhanh – lâu nhất ${Math.round(maxLt)} ms`);
  await invOk('sau khi gõ');
  hs = await page.evaluate(HEADS);
  const i92 = hs.findIndex((h) => /^9\.2\.2\./.test(h.text));
  const pg = await page.evaluate(() => [...document.querySelectorAll('.body-ed > .toc .toc-row .toc-p')].map((p) => p.textContent.trim()));
  expect.deepEqual(pg, hs.map((h) => String(h.page)), 'mục lục cập nhật số trang sau khi thêm đoạn');
  const shp1 = await page.evaluate(() => [...document.querySelectorAll('.body-ed .wsh[data-anc]')].filter((s) => /Khối \d+A/.test(s.textContent)).map((s) => Math.round(s.getBoundingClientRect().top - s.closest('.body-ed > *').getBoundingClientRect().top)));
  expect.ok(shp1.length === shp0.length && shp1.every((v, k) => Math.abs(v - shp0[k]) <= 1.5), 'hình vẽ vẫn đi theo đoạn neo khi các trang sau dời (lệch ≤ 1,5px do làm tròn): ' + JSON.stringify([shp0, shp1]));
  void i92;
  for (let i = 0; i < 40 && JSON.stringify(await W.docSig(page)) !== JSON.stringify(sig0); i++) { await page.keyboard.press('ControlOrMeta+z'); await W.settle(page, 250); }
  expect.deepEqual(await W.docSig(page), sig0, 'Ctrl+Z trả lại nguyên tài liệu');
  await W.settle(page, 800);
  expect.equal(await nPages(page), N, 'Ctrl+Z: số trang như cũ');
  cmpLo(await page.evaluate(HEADS), 'sau Ctrl+Z');

  step('Thay tất cả (Ctrl+H) trên cả tài liệu: đề mục đổi → mục lục đổi theo; một bước Hoàn tác');
  await W.caretAt(page, /^Chương 2\./, 'start');
  // Word tìm không phân biệt hoa/thường (mặc định) và tìm cả trong mục lục: đề mục chương in HOA cũng khớp
  const nRep = await page.evaluate(() => (document.querySelector('.body-ed').textContent.match(/hiện trạng hạ tầng/gi) || []).length);
  const nTocRep = await page.evaluate(() => [...document.querySelectorAll('.body-ed > .toc .toc-row')].filter((r) => /hiện trạng hạ tầng/i.test(r.textContent)).length);
  await page.keyboard.press('ControlOrMeta+KeyH');
  await page.waitForSelector('.dlg:has-text("Tìm và Thay thế")');
  await page.fill('.dlg label:has-text("Tìm") input', 'Hiện trạng hạ tầng');
  await page.fill('.dlg label:has-text("Thay bằng") input', 'Hiện trạng hạ tầng kỹ thuật');
  const tr0 = Date.now();
  await page.click('.dlg button:has-text("Thay tất cả")');
  await page.waitForSelector('.fr-msg:has-text("Đã thay")');
  const msg = await page.textContent('.fr-msg');
  const trMs = Date.now() - tr0;
  expect.ok(nRep >= 16 && new RegExp(`Đã thay ${nRep} chỗ`).test(msg), msg + ' / mong đợi ' + nRep);
  await page.click('.dlg .dlg-foot button:has-text("Đóng")');
  await W.settle(page, 1200);
  const tt = await page.evaluate(() => [...document.querySelectorAll('.body-ed > .toc .toc-row')].filter((r) => /hiện trạng hạ tầng kỹ thuật/i.test(r.textContent)).length);
  expect.equal(tt, nTocRep, 'mục lục đổi theo đề mục');
  await invOk('sau Thay tất cả');
  await page.keyboard.press('ControlOrMeta+z');
  await W.settle(page, 1200);
  expect.deepEqual(await W.docSig(page), sig0, 'một Ctrl+Z trả lại Thay tất cả');
  expect.ok(trMs < 8000, `Thay tất cả mất ${trMs} ms`);

  step('Ctrl+A → cỡ chữ 14 cả tài liệu: chia trang lại, không chữ lấn lề; Ctrl+Z trả lại');
  await page.locator('.tabs button:text-is("Trang đầu"):visible').first().click(); // bước trước đã mở tab Xem
  await W.caretAt(page, /^Chương 3\./, 'start');
  await page.keyboard.press('ControlOrMeta+a');
  const ts0 = Date.now();
  await page.selectOption('select[aria-label="Cỡ chữ"]', '14');
  await W.settle(page, 1500);
  const sizeMs = Date.now() - ts0;
  const N14 = await nPages(page);
  expect.ok(N14 > N, `cỡ 14 → nhiều trang hơn (${N} → ${N14})`);
  await invOk('sau Ctrl+A cỡ 14');
  const tz0 = Date.now();
  await page.keyboard.press('ControlOrMeta+z');
  await W.settle(page, 1500);
  const undoMs = Date.now() - tz0;
  expect.deepEqual(await W.docSig(page), sig0, 'Ctrl+Z trả lại cỡ chữ gốc');
  expect.equal(await nPages(page), N, 'Ctrl+Z: số trang như cũ');
  expect.ok(sizeMs < 20000 && undoMs < 20000, `đổi cỡ cả tài liệu ${sizeMs} ms, hoàn tác ${undoMs} ms`);
  step(`  (thời gian: mở ${openMs} ms, Thay tất cả ${trMs} ms, Ctrl+A cỡ 14 ${sizeMs} ms, hoàn tác ${undoMs} ms, phím chậm nhất ${Math.round(maxLt)} ms)`);

  step('Lưu (Ctrl+S) → định dạng từng đoạn như tệp gốc, giữ section ngang, hàng tiêu đề lặp, hình vẽ, ảnh, trường mục lục; Word/LibreOffice dựng cùng số trang');
  const saved = join(out, 'big-doc-saved.docx');
  await W.caretAt(page, /^Chương 1\./, 'start');
  await W.saveDocx(page, saved);
  const isToc = (t) => /\t\d+$/.test(t) || /^(Chương \d+\.|\d+\.\d+\.)[^\t]*\t/.test(t);
  const diffs = W.cmpPySig(W.pySig(f), W.pySig(saved), isToc);
  expect.equal(diffs.length, 0, 'định dạng đoạn sau khi lưu: ' + diffs.slice(0, 5).join(' | '));
  const x = (file) => JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, zipfile, re, json
x = zipfile.ZipFile(sys.argv[1]).read('word/document.xml').decode()
print(json.dumps({'land': len(re.findall(r'w:orient="landscape"', x)), 'sect': len(re.findall(r'<w:sectPr', x)), 'hdr': len(re.findall(r'<w:tblHeader', x)),
  'cant': len(re.findall(r'<w:cantSplit', x)), 'wsp': len(re.findall(r'<wps:wsp[ >]', x)), 'blip': len(re.findall(r'<a:blip ', x)),
  'toc': len(re.findall(r'TOC \\\\o', x)), 'pref': len(re.findall(r'PAGEREF _Toc', x)), 'tbl': len(re.findall(r'<w:tbl>', x))}))`, file]).toString());
  const xa = x(f), xb = x(saved);
  expect.deepEqual(xb, xa, 'cấu trúc tệp lưu (section ngang, tblHeader, cantSplit, hình vẽ, ảnh, trường TOC/PAGEREF, bảng)');
  const loSaved = W.loPages(saved, out);
  expect.ok(Math.abs(loSaved - lo.total) <= 1, `Word/LibreOffice dựng tệp đã lưu ${loSaved} trang, tệp gốc ${lo.total}`);

  step('Mở lại tệp đã lưu: như lúc mở tệp gốc (số trang, trang đề mục, mục lục)');
  await W.openDocx(page, baseURL, saved, /HẾT TÀI LIỆU/);
  await page.waitForFunction(() => JSON.parse(document.querySelector('.body-flow')?.dataset.margins || '{"t":[]}').t.length > 200, null, { timeout: 60000 });
  await W.settle(page, 1500);
  expect.equal(await nPages(page), N, 'mở lại: số trang');
  cmpLo(await page.evaluate(HEADS), 'mở lại');
  await invOk('mở lại');
  expect.equal(errs.length, 0, errs.join(' | '));
};
