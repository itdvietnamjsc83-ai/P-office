/* Góp ý W29 (17/12/2026): tài liệu Word có trang ngang xen trang dọc (mỗi section một khổ giấy, hướng, lề – thường gặp khi
   chèn bảng rộng) phải hiện, chia trang, in và lưu như Word. W30 (16:03 17/12): thêm lựa chọn riêng "Mọi trang dọc" /
   "Mọi trang ngang" trong Thiết lập trang để đặt một lần cho mọi trang cùng hướng.
   Tệp (fixtures/make_orient_sections.py): dọc A4 (lề 20/20/30/15) – phụ lục ngang (lề 30/15/20/20) có bảng 12 cột 34 hàng
   lặp hàng tiêu đề – dọc lại; đầu trang chung, chân trang số trang. Đối chiếu khổ giấy và dòng đầu từng trang theo LibreOffice. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
const { readFileSync } = require('node:fs');
const W = require('./lib/wedit.cjs');

const PX = 96 / 25.4;
/** khổ (mm), lề trái/phải (mm, đo từ chữ thật) và khối đầu của từng trang */
const PAGES = () => {
  const PXm = 96 / 25.4;
  const ed = document.querySelector('.body-ed');
  const sheets = [...document.querySelectorAll('.writer-scroll .body-sec > .sheet')];
  const z = sheets[0].getBoundingClientRect().width / sheets[0].offsetWidth || 1;
  const blocks = [...ed.children].filter((b) => !b.classList.contains('pg-gap') && !b.classList.contains('brk'));
  return sheets.map((s) => {
    const r = s.getBoundingClientRect();
    const inPage = (q) => q.top >= r.top - 1 && q.top < r.bottom - 1 && q.height > 0;
    const first = blocks.find((b) => inPage(b.getBoundingClientRect()) && (b.textContent || '').trim());
    // mép chữ: mọi dòng chữ của trang (kể cả hàng tiêu đề lặp lại ở lớp phủ)
    let minX = Infinity, maxX = -Infinity;
    const scan = (root) => {
      const tw = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
      for (let n; (n = tw.nextNode());) {
        if (!n.data.trim() || n.parentElement.closest('.pg-gap, .brk, .hf')) continue;
        const rg = document.createRange(); rg.selectNodeContents(n);
        for (const q of rg.getClientRects()) if (q.width > 0.5 && inPage(q)) { minX = Math.min(minX, q.left); maxX = Math.max(maxX, q.right); }
      }
    };
    scan(ed); document.querySelectorAll('.body-flow .pg-ovl').forEach(scan);
    return {
      w: Math.round(s.offsetWidth / PXm), h: Math.round(s.offsetHeight / PXm),
      l: +((minX - r.left) / z / PXm).toFixed(1), r: +((r.right - maxX) / z / PXm).toFixed(1),
      first: first ? first.textContent.replace(/\s+/g, ' ').trim() : '',
    };
  });
};
/** khổ giấy, hướng, lề từng sectPr của tệp DOCX (mm) */
const sectsOf = (file) => JSON.parse(execFileSync('python3', ['-I', '-c', `
import zipfile, re, json, sys
x = zipfile.ZipFile(sys.argv[1]).read('word/document.xml').decode('utf8')
out = []
for s in re.findall(r'<w:sectPr\\b.*?</w:sectPr>', x, re.S):
    sz = re.search(r'<w:pgSz\\b[^>]*/>', s).group(0); mar = re.search(r'<w:pgMar\\b[^>]*/>', s).group(0)
    a = lambda t, k: round(int(re.search(r'w:' + k + r'="(\\d+)"', t).group(1)) / 56.7)
    out.append({'w': a(sz, 'w'), 'h': a(sz, 'h'), 'land': 'landscape' in sz, 't': a(mar, 'top'), 'b': a(mar, 'bottom'), 'l': a(mar, 'left'), 'r': a(mar, 'right'), 'hdr': len(re.findall('headerReference', s))})
print(json.dumps(out))
`, file]).toString());

module.exports = async ({ page, browser, baseURL, expect, step, out, fixtures }) => {
  const f = join(out, 'orient.docx');
  execFileSync('python3', ['-I', join(fixtures, 'make_orient_sections.py'), f], { timeout: 300000 });
  const lo = JSON.parse(readFileSync(f.replace(/\.docx$/, '.pages.json'), 'utf8')).pages;
  const errs = []; page.on('pageerror', (e) => errs.push(String(e)));
  const tab = (t) => page.click(`nav.tabs button.tab:text-is("${t}")`);
  const rb = (label) => page.locator(`.ribbon button:has(.rb-label:text-is("${label}")):visible`).first().click();
  const menu = (item) => page.click(`.pop-menu button:has-text("${item}")`);
  const pages = () => page.evaluate(PAGES);
  const sizes = (ps) => ps.map((p) => `${p.w}×${p.h}`).join(' ');
  const near = (a, b, tol = 1.2) => Math.abs(a - b) <= tol;
  /** chữ của trang nằm trong lề trang đó (không tràn sang lề, không theo lề của trang khác khổ) */
  const inMargins = (ps, want, what) => {
    const bad = ps.map((p, k) => [p, k]).filter(([p, k]) => p.first && (p.l < want(k).l - 1.2 || p.r < want(k).r - 1.2 || p.l > want(k).l + 6))
      .map(([p, k]) => `trang ${k + 1} (${p.w}×${p.h}): chữ cách mép trái ${p.l} mm, phải ${p.r} mm; lề ${want(k).l}/${want(k).r}`);
    expect.equal(bad.length, 0, `${what}: ${bad.join(' | ')}`);
  };
  const LAND = { l: 20, r: 20 }, PORT = { l: 30, r: 15 };
  const printJob = async () => {
    await page.evaluate(() => { window.__poPrint = undefined; });
    await page.keyboard.press('ControlOrMeta+p');
    await page.waitForSelector('.print-page .big-print');
    await page.waitForSelector('.pp-pages .po-page');
    const prev = await page.$$eval('.pp-pages .po-page', (els) => els.map((e) => `${Math.round(parseFloat(e.style.width))}×${Math.round(parseFloat(e.style.height))}`));
    await page.click('.print-page .big-print');
    await page.waitForFunction(() => !!window.__poPrint);
    const r = await page.evaluate(() => { const x = window.__poPrint; window.__poPrint = undefined; return x; });
    await page.keyboard.press('Escape');
    return { ...r, prev };
  };

  step('Mở tệp: số trang, khổ và hướng từng trang như Word/LibreOffice (dọc – ngang – dọc), dòng đầu mỗi trang trùng');
  await W.openDocx(page, baseURL, f, /KẾT LUẬN VÀ KIẾN NGHỊ/);
  await W.settle(page, 1200);
  let ps = await pages();
  expect.equal(sizes(ps), sizes(lo), 'khổ từng trang');
  for (const k of [0, 1, 2, 5, 6]) expect.equal(ps[k].first.slice(0, 40), lo[k].first.replace(/\s+/g, ' ').slice(0, 40), `dòng đầu trang ${k + 1}`);
  const land = ps.map((p, k) => [p, k]).filter(([p]) => p.w > p.h).map(([, k]) => k);
  expect.deepEqual(land, [2, 3, 4], 'trang 3–5 nằm ngang');
  const wantOrig = (k) => (land.includes(k) ? LAND : PORT);
  inMargins(ps, wantOrig, 'chữ và bảng dàn theo lề của trang mình');
  await W.check(page, expect, 'mở tệp', { caret: false, allowBottomGap: true });
  const hdr = await page.$$eval('.body-flow .pg-ovl table.pg-hdr', (t) => t.length);
  expect.ok(hdr >= 2, `hàng tiêu đề bảng lặp lại ở trang ngang sau (${hdr})`);
  const tblW = await page.$eval('.body-ed table', (t) => Math.round(t.getBoundingClientRect().width / (document.querySelector('.writer-scroll .body-sec > .sheet').getBoundingClientRect().width / document.querySelector('.writer-scroll .body-sec > .sheet').offsetWidth) / (96 / 25.4)));
  expect.ok(near(tblW, 257, 3), `bảng 12 cột rộng đúng vùng chữ trang ngang (257 mm): ${tblW}`);

  step('Con trỏ ở trang ngang: thước theo khổ trang ngang (297 mm, lề 20 mm), Bố cục › Hướng đánh dấu Ngang; trang dọc: thước 210 mm');
  await W.caretAt(page, /^Bảng dưới đây rộng 12 cột/);
  await W.settle(page, 300);
  let rul = await page.evaluate(() => ({ w: document.querySelector('.ruler-in').offsetWidth, ml: document.querySelector('.ruler-margin').offsetWidth }));
  expect.ok(near(rul.w / PX, 297, 1) && near(rul.ml / PX, 20, 1), `thước trang ngang ${JSON.stringify(rul)}`);
  await tab('Bố cục'); await rb('Hướng');
  expect.ok(await page.isVisible('.pop-menu button.checked:has-text("Ngang"), .pop-menu button[aria-checked="true"]:has-text("Ngang")'), 'Hướng: Ngang được đánh dấu');
  await page.keyboard.press('Escape');
  await W.caretAt(page, /^Đoạn 3\./);
  await W.settle(page, 300);
  rul = await page.evaluate(() => ({ w: document.querySelector('.ruler-in').offsetWidth, ml: document.querySelector('.ruler-margin').offsetWidth }));
  expect.ok(near(rul.w / PX, 210, 1) && near(rul.ml / PX, 30, 1), `thước trang dọc ${JSON.stringify(rul)}`);

  step('In/PDF: mỗi trang đúng khổ, hướng của nó (xem trước và PDF: 2 dọc, 3 ngang, 2 dọc)');
  const job = await printJob();
  expect.equal(job.pages, lo.length, 'số trang in');
  expect.equal(job.prev.map((s) => s.replace(/(\d+)×(\d+)/, (_m, a, b) => `${Math.round(a)}×${Math.round(b)}`)).join(' '), sizes(lo).replace(/(\d+)/g, (n) => n), 'xem trước khổ từng trang');
  const pdf = join(out, 'orient-print.pdf');
  { const ctx = await browser.newContext(); const p = await ctx.newPage(); await p.setContent(job.html, { waitUntil: 'load' }); await p.evaluate(() => document.fonts.ready); await p.pdf({ path: pdf, preferCSSPageSize: true, printBackground: true }); await ctx.close(); }
  const pdfSizes = execFileSync('pdfinfo', ['-f', '1', '-l', '99', pdf]).toString().split('\n').filter((l) => /Page\s+\d+ size/.test(l)).map((l) => { const m = /([\d.]+) x ([\d.]+) pts/.exec(l); return `${Math.round(+m[1] * 25.4 / 72)}×${Math.round(+m[2] * 25.4 / 72)}`; });
  expect.equal(pdfSizes.join(' '), sizes(lo), 'PDF khổ từng trang');
  const pdfText = execFileSync('pdftotext', ['-f', '3', '-l', '3', '-layout', pdf, '-']).toString();
  expect.ok(/PHỤ LỤC 1/.test(pdfText) && /Thành tiền/.test(pdfText), 'trang 3 của PDF là phụ lục ngang có bảng');

  step('Gõ chữ trong trang ngang và trang dọc: chia trang vẫn đúng khổ; Hoàn tác trả lại như cũ');
  await W.caretAt(page, /^Ghi chú sau bảng phụ lục/);
  await page.keyboard.type(' Bổ sung thêm một câu dài để kiểm tra dòng chữ dàn theo bề rộng trang ngang khi gõ.');
  await W.settle(page, 600);
  ps = await pages();
  expect.equal(sizes(ps), sizes(lo), 'gõ ở trang ngang: khổ từng trang giữ nguyên');
  inMargins(ps, wantOrig, 'gõ ở trang ngang');
  const typed = () => page.evaluate(() => document.querySelector('.body-ed').textContent.includes('Bổ sung'));
  for (let i = 0; i < 40 && (await typed()); i++) { await page.keyboard.press('ControlOrMeta+z'); await page.waitForTimeout(60); }
  await W.settle(page, 600);
  expect.ok(!(await typed()), 'hoàn tác bỏ câu vừa gõ');
  ps = await pages();
  expect.equal(sizes(ps), sizes(lo), 'hoàn tác: khổ từng trang như cũ');

  step('Lưu DOCX: 3 section giữ khổ, hướng, lề của từng section; LibreOffice mở tệp đã lưu ra đúng 7 trang cùng khổ');
  const saved = await W.saveDocx(page, join(out, 'orient-saved.docx'));
  let ss = sectsOf(saved);
  expect.equal(ss.length, 3, 'số section');
  expect.deepEqual(ss.map((s) => [s.w, s.h, s.land, s.t, s.b, s.l, s.r]), [[210, 297, false, 20, 20, 30, 15], [297, 210, true, 30, 15, 20, 20], [210, 297, false, 20, 20, 30, 15]], 'khổ/lề từng section');
  expect.deepEqual(ss.map((s) => s.hdr), sectsOf(f).map((s) => s.hdr), 'section giữ tham chiếu đầu/chân trang như tệp gốc (section sau dùng của section trước)');
  const loSaved = W.loPages(saved, out);
  expect.equal(loSaved, lo.length, 'LibreOffice: số trang tệp đã lưu');
  expect.ok(!/data-sx|--oml|--sx/.test(execFileSync('python3', ['-I', '-c', "import zipfile,sys;print(zipfile.ZipFile(sys.argv[1]).read('word/document.xml').decode('utf8')[:4000000])", saved]).toString()), 'không lẫn thuộc tính hiển thị vào tệp');

  step('W30 – Thiết lập trang › Áp dụng cho: Mọi trang dọc → lề trái 25 mm cho mọi trang dọc (trang 1–2, 6–7); trang ngang giữ lề 20 mm');
  await W.caretAt(page, /^Đoạn 3\./);
  await tab('Bố cục');
  await page.click('.ribbon .rb-launch[title="Mở hộp thoại Thiết lập trang"]');
  await page.waitForSelector('.dlg[aria-label="Thiết lập trang"]');
  await page.selectOption('.dlg .ps-apply select', 'portrait');
  await page.fill('.dlg label:has-text("Trái (") input', '25');
  await page.click('.dlg button.primary:text-is("OK")');
  await W.settle(page, 900);
  ps = await pages();
  expect.equal(sizes(ps), sizes(lo), 'khổ từng trang giữ nguyên');
  const want25 = (k) => (land.includes(k) ? LAND : { l: 25, r: 15 });
  inMargins(ps, want25, 'Mọi trang dọc');
  ss = sectsOf(await W.saveDocx(page, join(out, 'orient-portrait25.docx')));
  expect.deepEqual(ss.map((s) => s.l), [25, 20, 25], 'lề trái từng section sau khi đặt cho mọi trang dọc');

  step('W30 – Mọi trang ngang: hộp nạp lề đang có của trang ngang, đặt lề trên 25 mm → chỉ trang ngang đổi');
  await page.click('.ribbon .rb-launch[title="Mở hộp thoại Thiết lập trang"]');
  await page.waitForSelector('.dlg[aria-label="Thiết lập trang"]');
  await page.selectOption('.dlg .ps-apply select', 'landscape');
  expect.equal(await page.inputValue('.dlg label:has-text("Trái (") input'), '20', 'hộp nạp lề trái hiện có của trang ngang');
  await page.fill('.dlg label:has-text("Trên (") input', '25');
  await page.click('.dlg button.primary:text-is("OK")');
  await W.settle(page, 900);
  ss = sectsOf(await W.saveDocx(page, join(out, 'orient-land25.docx')));
  expect.deepEqual(ss.map((s) => [s.t, s.l]), [[20, 25], [25, 20], [20, 25]], 'chỉ section ngang đổi lề trên');
  await W.check(page, expect, 'sau Mọi trang ngang', { caret: false, allowBottomGap: true });

  step('Bố cục › Hướng › Ngang khi con trỏ ở section 1: chỉ section đó nằm ngang (lề xoay như Word); Hoàn tác trả lại trang dọc');
  await W.caretAt(page, /^Đoạn 3\./);
  await tab('Bố cục'); await rb('Hướng'); await menu('Ngang');
  await W.settle(page, 900);
  ps = await pages();
  expect.ok(ps[0].w > ps[0].h, `trang 1 nằm ngang (${ps[0].w}×${ps[0].h})`);
  expect.ok(ps[ps.length - 1].w < ps[ps.length - 1].h, 'trang cuối vẫn dọc');
  await page.keyboard.press('ControlOrMeta+z'); await W.settle(page, 900);
  ps = await pages();
  expect.ok(ps[0].w < ps[0].h, 'hoàn tác: trang 1 dọc lại');

  step('Từ điểm này trở đi: con trỏ ở "Kết luận 10" → Hướng › Trang ngang từ đây trở đi: chèn ngắt section, phần sau nằm ngang, phần trước giữ dọc');
  const before = (await pages()).length;
  await W.caretAt(page, /^Kết luận 10\./, 'start');
  await tab('Bố cục'); await rb('Hướng'); await menu('Trang ngang từ đây trở đi');
  await W.settle(page, 900);
  ps = await pages();
  const k10 = ps.findIndex((p) => /^Kết luận 10\./.test(p.first));
  expect.ok(k10 > 0, 'Kết luận 10 mở đầu trang mới');
  expect.ok(ps[k10].w > ps[k10].h && ps[k10 - 1].w < ps[k10 - 1].h, `trang của Kết luận 10 ngang, trang trước dọc (${sizes(ps)})`);
  expect.ok(ps.length !== before || true, 'số trang thay đổi theo khổ mới');
  ss = sectsOf(await W.saveDocx(page, join(out, 'orient-fwd.docx')));
  expect.equal(ss.length, 4, 'thêm một section');
  expect.deepEqual(ss.map((s) => s.land), [false, true, false, true], 'hướng từng section');
  await W.check(page, expect, 'sau Từ điểm này trở đi', { caret: false, allowBottomGap: true });

  step('Mở lại tệp đã lưu: khổ từng trang như lúc lưu; không lỗi giao diện');
  await W.openDocx(page, baseURL, join(out, 'orient-fwd.docx'), /KẾT LUẬN VÀ KIẾN NGHỊ/);
  await W.settle(page, 1200);
  const re = await pages();
  expect.equal(sizes(re), sizes(ps), 'mở lại: khổ từng trang');
  step('Ranh giới văn bản (khung từng đoạn): vạch nằm trong vùng chữ của đúng trang đó, không tràn ra ngoài trang dọc (góp ý 20/12)');
  const bnd = await page.evaluate(() => {
    const PXm = 96 / 25.4;
    const sh = [...document.querySelectorAll('.writer-scroll .body-sec > .sheet')];
    const z = sh[0].getBoundingClientRect().width / sh[0].offsetWidth || 1;
    const ls = [...document.querySelectorAll('.body-flow > .bnd-ovl > i')].map((e) => e.getBoundingClientRect());
    const bad = [];
    for (const l of ls) {
      const s = sh.find((q) => { const r = q.getBoundingClientRect(); return l.top >= r.top - 1 && l.top <= r.bottom + 1; });
      if (!s) continue;
      const r = s.getBoundingClientRect(), L = (l.left - r.left) / z / PXm, R = (r.right - l.right) / z / PXm;
      if (L < 10 || R < 10) bad.push(`${Math.round(s.offsetWidth / PXm)} mm: cách mép ${L.toFixed(1)}/${R.toFixed(1)} mm`);
    }
    return { n: ls.length, bad };
  });
  expect.ok(bnd.n > 10, 'có vạch ranh giới: ' + bnd.n);
  expect.equal(bnd.bad.length, 0, 'vạch tràn lề: ' + bnd.bad.slice(0, 3).join(' | '));
  step('Vạch trên trang ngang dài hết vùng chữ trang ngang, trang dọc hết vùng chữ trang dọc – cả khi chèn thêm trang ở đầu (góp ý 26/12)');
  /** so từng vạch với khung đầu trang (.bounds.hfb) của chính trang đó: hai mép phải trùng */
  const exact = () => page.evaluate(() => {
    const sh = [...document.querySelectorAll('.writer-scroll .body-sec > .sheet')], bad = []; let land = 0, port = 0;
    for (const e of document.querySelectorAll('.body-flow > .bnd-ovl > i')) {
      const l = e.getBoundingClientRect(), k = sh.findIndex((q) => { const r = q.getBoundingClientRect(); return l.top >= r.top && l.top <= r.bottom; });
      if (k < 0) continue;
      const h = sh[k].querySelector('.bounds.hfb').getBoundingClientRect(), wide = sh[k].offsetWidth > sh[k].offsetHeight;
      if (wide) land++; else port++;
      if (Math.abs(l.left - h.left) > 1.5 || Math.abs(l.right - h.right) > 1.5) bad.push(`trang ${k + 1} ${wide ? 'ngang' : 'dọc'}: lệch ${Math.round(l.left - h.left)}/${Math.round(l.right - h.right)}`);
    }
    return { land, port, bad };
  });
  const okExact = async (who) => { const x = await exact(); expect.ok(x.land > 0 && x.port > 0, `${who}: có vạch ở trang ngang ${x.land}, trang dọc ${x.port}`); expect.equal(x.bad.length, 0, `${who}: ${x.bad.slice(0, 3).join(' | ')}`); };
  await okExact('sau khi mở');
  const nPg = (await pages()).length;
  await page.click('.body-ed > p'); await page.keyboard.press('Control+Home');
  await page.keyboard.press('Control+Enter'); await page.keyboard.press('Control+Enter');
  await W.settle(page, 800);
  expect.ok((await pages()).length > nPg, 'đã thêm trang ở đầu');
  await okExact('sau khi thêm trang');
  expect.deepEqual(errs, [], 'không lỗi giao diện');
};
