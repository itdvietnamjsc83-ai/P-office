/* Góp ý 17/12/2026 (W24): "dữ liệu bảng dài sang nhiều trang thì bị tình trạng này, không ngắt tại vị trí kết thúc nội dung
   của trang" – hàng cao vắt qua khe giữa hai trang. Word: hàng được phép ngắt qua trang (mặc định) thì chữ trong ô chạy tiếp
   ở đầu trang sau, hàng tiêu đề (Lặp lại hàng tiêu đề / w:tblHeader) hiện lại ở đầu mỗi trang, hàng "không cho ngắt qua
   trang" (w:cantSplit) sang trang sau nguyên hàng. Kiểm trên tệp bảng giải trình nhiều trang (make_long_table.py):
   không dòng chữ nào của bảng nằm trong lề trên/dưới hay khe giữa hai trang; hàng tiêu đề lặp ở đầu mỗi trang bảng chạy tiếp;
   viền dưới/viền trên ở chỗ ngắt hàng; gõ chữ trong phần hàng ở trang sau; bật/tắt Lặp lại hàng tiêu đề và Cho phép hàng ngắt
   qua trang ở tab Bố cục bảng; lưu → XML giữ w:tblHeader, w:cantSplit; mở lại như cũ. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
const { readFileSync } = require('node:fs');
const JSZip = require('jszip');
const W = require('./lib/wedit.cjs');

/** vị trí mọi dòng chữ trong bảng so với trang (mm từ mép trên trang), hàng tiêu đề lặp lại, mặt nạ chỗ ngắt */
const GEO = () => {
  const pages = Array.from(document.querySelectorAll('.sheet-ov')).map((o) => o.getBoundingClientRect());
  const k = 297 / pages[0].height;
  const pageOf = (y) => pages.findIndex((p) => y >= p.top - 2 && y <= p.bottom + 2);
  const t = document.querySelector('.body-ed table');
  const rows = Array.from(t.rows).filter((r) => !r.classList.contains('pg-gap'));
  const rg = document.createRange();
  const lines = []; const rowPages = rows.map(() => new Set());
  rows.forEach((r, ri) => {
    const tw = document.createTreeWalker(r, NodeFilter.SHOW_TEXT);
    for (let n; (n = tw.nextNode());) {
      if (!n.data.trim() || n.parentElement.closest('.pg-gap')) continue;
      rg.selectNodeContents(n);
      for (const rc of rg.getClientRects()) {
        if (rc.height < 2) continue;
        const pg = pageOf(rc.top); const p = pages[pg];
        lines.push({ ri, pg, top: p ? (rc.top - p.top) * k : -1, bottom: p ? (rc.bottom - p.top) * k : -1, inGap: pg < 0, text: n.data.slice(0, 24) });
        rowPages[ri].add(pg);
      }
    }
  });
  const hdrs = Array.from(document.querySelectorAll('.pg-ovl table.pg-hdr')).map((h) => { const r = h.getBoundingClientRect(); const pg = pageOf(r.top); return { pg, top: (r.top - pages[pg].top) * k, bottom: (r.bottom - pages[pg].top) * k, text: h.textContent.replace(/\s+/g, ' ').trim(), cols: h.querySelectorAll('colgroup col').length }; });
  const masks = document.querySelectorAll('.pg-ovl .pg-mask').length;
  const cols = t.querySelectorAll(':scope > colgroup col').length;
  return { pages: pages.length, cols, lines, rowPages: rowPages.map((s) => [...s].sort((a, b) => a - b)), hdrs, masks, rowText: rows.map((r) => r.cells[0]?.textContent.trim().slice(0, 12)) };
};

module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const f = join(out, 'long-table.docx');
  execFileSync('python3', ['-I', join(fixtures, 'make_long_table.py'), f]);
  const errs = []; page.on('pageerror', (e) => errs.push(String(e)));
  const check = async (what) => {
    const g = await page.evaluate(GEO);
    const hdrBot = {}; g.hdrs.forEach((h) => { hdrBot[h.pg] = Math.max(hdrBot[h.pg] ?? 0, h.bottom); });
    // W33: dòng chữ không được nằm khuất dưới hàng tiêu đề lặp lại (ảnh 22:08 17/12: dòng bị cắt nửa ngay dưới tiêu đề)
    const bad = g.lines.filter((l) => l.inGap || l.top < 20 - 0.6 || l.bottom > 297 - 20 + 0.6 || (hdrBot[l.pg] && l.ri > 0 && l.top < hdrBot[l.pg] - 0.6));
    expect.equal(bad.length, 0, `${what}: dòng chữ của bảng nằm ngoài vùng chữ của trang: ${JSON.stringify(bad.slice(0, 3))}`);
    // mọi trang mà bảng chạy tiếp (trừ trang đầu của bảng) có hàng tiêu đề lặp lại ở ngay mép trên vùng chữ
    const tp = [...new Set(g.lines.map((l) => l.pg))].sort((a, b) => a - b);
    const want = tp.slice(1);
    const got = g.hdrs.filter((h) => /Ý kiến thẩm định/.test(h.text) && Math.abs(h.top - 20) < 0.8).map((h) => h.pg);
    return { g, want, got };
  };

  step('Mở tệp: hàng cao ngắt theo dòng qua trang (không dòng nào rơi vào lề/khe giữa trang), hàng tiêu đề lặp ở đầu mỗi trang');
  await W.openDocx(page, baseURL, f, /Ý kiến thẩm định/);
  let { g, want, got } = await check('mở tệp');
  expect.ok(g.pages >= 8, `bảng dài nhiều trang (${g.pages} trang)`);
  expect.deepEqual(got, want, 'hàng tiêu đề lặp ở đầu mỗi trang bảng chạy tiếp');
  const split = g.rowPages.map((p, i) => [i, p]).filter(([, p]) => p.length > 1);
  expect.ok(split.length >= 4, `nhiều hàng ngắt qua trang (${JSON.stringify(split)})`);
  expect.ok(g.masks >= split.length, `viền ở chỗ ngắt hàng (${g.masks} chỗ)`);
  const r7 = g.rowText.findIndex((t) => /^7\.1/.test(t));
  expect.equal(g.rowPages[r7].length, 1, 'hàng "không cho ngắt qua trang" (7) nằm trọn một trang');
  // hàng 7 sang trang sau → trang mới bắt đầu bằng hàng tiêu đề rồi tới hàng 7
  const p7 = g.rowPages[r7][0];
  expect.ok(g.hdrs.some((h) => h.pg === p7), 'trang của hàng 7 có hàng tiêu đề lặp lại');
  expect.ok(g.hdrs.every((h) => h.cols === g.cols), `hàng tiêu đề lặp lại chia cột theo lưới của bảng (${g.cols} cột): ${g.hdrs.map((h) => h.cols)}`);
  // ảnh chụp các chỗ ngắt (để xem bằng mắt khi cần)
  await page.screenshot({ path: join(out, 'table-pages.png') });

  step('Gõ chữ ở phần hàng chạy tiếp trên trang sau → bố cục cập nhật, vẫn không dòng nào tràn; Hoàn tác về như cũ');
  const [ri, pgs] = split[0];
  const pos = await page.evaluate(([ri, pg]) => {
    const pages = Array.from(document.querySelectorAll('.sheet-ov')).map((o) => o.getBoundingClientRect());
    const t = document.querySelector('.body-ed table');
    const row = Array.from(t.rows).filter((r) => !r.classList.contains('pg-gap'))[ri];
    const tw = document.createTreeWalker(row, NodeFilter.SHOW_TEXT); const rg = document.createRange();
    for (let n; (n = tw.nextNode());) {
      if (!n.data.trim() || n.parentElement.closest('.pg-gap')) continue;
      rg.selectNodeContents(n);
      const i = Array.from(rg.getClientRects()).findIndex((x) => x.top > pages[pg].top && x.bottom < pages[pg].bottom);
      if (i < 0) continue;
      // cuộn tới dòng đó rồi đo lại (tọa độ màn hình)
      const sc = document.querySelector('.writer-scroll'); sc.scrollTop += rg.getClientRects()[i].top - innerHeight / 2;
      const rc = rg.getClientRects()[i];
      return { x: rc.right - 2, y: rc.top + rc.height / 2 };
    }
    return null;
  }, [ri, pgs[1]]);
  expect.ok(pos, 'có chữ của hàng ở trang sau');
  await page.mouse.click(pos.x, pos.y); await page.keyboard.press('End');
  await page.keyboard.type(' bổ sung thêm nội dung giải trình', { delay: 5 }); await W.settle(page, 600);
  ({ g, want, got } = await check('sau khi gõ'));
  expect.deepEqual(got, want, 'sau khi gõ: hàng tiêu đề vẫn lặp đúng');
  expect.ok(await page.evaluate(() => /bổ sung thêm nội dung giải trình/.test(document.querySelector('.body-ed table').textContent)), 'chữ đã gõ vào ô');
  for (let i = 0; i < 12 && await page.evaluate(() => /bổ sung thêm/.test(document.querySelector('.body-ed table').textContent)); i++) { await page.keyboard.press('ControlOrMeta+z'); await W.settle(page, 250); }
  expect.ok(!(await page.evaluate(() => /bổ sung thêm/.test(document.querySelector('.body-ed table').textContent))), 'Hoàn tác bỏ chữ đã gõ');

  step('W33: gõ thêm dòng ở phần hàng trên trang TRƯỚC chỗ ngắt (dòng cuối trang bị đẩy sang trang sau) – không dòng nào khuất dưới tiêu đề lặp, ở 100% và khi thu phóng');
  for (const zoomStep of [0, -20, 30]) {
    if (zoomStep) { await page.evaluate((d) => window.dispatchEvent(new CustomEvent('po-zoom', { detail: d })), zoomStep); await W.settle(page, 400); }
    const [ri2, pgs2] = split[1] ?? split[0];
    const p2 = await page.evaluate(([ri, pg]) => {
      const pages = Array.from(document.querySelectorAll('.sheet-ov')).map((o) => o.getBoundingClientRect());
      const row = Array.from(document.querySelector('.body-ed table').rows).filter((r) => !r.classList.contains('pg-gap'))[ri];
      const cell = row.cells[row.cells.length - 1];
      const tw = document.createTreeWalker(cell, NodeFilter.SHOW_TEXT); const rg = document.createRange(); let last = null;
      for (let n; (n = tw.nextNode());) { if (!n.data.trim()) continue; rg.selectNodeContents(n); for (const rc of rg.getClientRects()) if (rc.top > pages[pg].top && rc.bottom < pages[pg].bottom) last = n; }
      if (!last) return null;
      rg.selectNodeContents(last); const rcs = rg.getClientRects(); const rc0 = rcs[0];
      const sc = document.querySelector('.writer-scroll'); sc.scrollTop += rc0.top - innerHeight / 2;
      const rc = rg.getClientRects()[0];
      return { x: rc.left + 3, y: rc.top + rc.height / 2 };
    }, [ri2, pgs2[0]]);
    expect.ok(p2, 'có chữ của hàng ở trang trước chỗ ngắt');
    await page.mouse.click(p2.x, p2.y); await page.keyboard.press('Home');
    await page.keyboard.type('Dòng thêm một rất dài để chắc chắn xuống dòng mới trong ô bảng này. ', { delay: 2 }); await W.settle(page, 600);
    await page.keyboard.press('Enter'); await page.keyboard.type('Đoạn chèn thêm.', { delay: 2 }); await W.settle(page, 600);
    ({ g, want, got } = await check(`gõ ở trang trước chỗ ngắt (thu phóng ${zoomStep})`));
    expect.deepEqual(got, want, 'hàng tiêu đề vẫn lặp đúng');
    for (let i = 0; i < 30 && await page.evaluate(() => /Dòng thêm một|Đoạn chèn thêm/.test(document.querySelector('.body-ed table').textContent)); i++) { await page.keyboard.press('ControlOrMeta+z'); await W.settle(page, 200); }
  }
  await page.evaluate(() => window.dispatchEvent(new CustomEvent('po-zoom', { detail: 'reset' }))); await W.settle(page, 400);

  step('Bố cục bảng › Cho phép hàng ngắt qua trang: tắt ở hàng đang ngắt → cả hàng sang trang sau; bật lại → ngắt như cũ');
  const cellOf = (ri) => page.evaluate((ri) => { const t = document.querySelector('.body-ed table'); const row = Array.from(t.rows).filter((r) => !r.classList.contains('pg-gap'))[ri]; const p = row.cells[0].querySelector('p') || row.cells[0]; const r = document.createRange(); r.selectNodeContents(p); r.collapse(true); const s = getSelection(); s.removeAllRanges(); s.addRange(r); p.closest('.ed').focus(); }, ri);
  await cellOf(ri);
  await page.locator('.tabs button:text-is("Bố cục bảng"):visible').first().click();
  const btn = page.locator('.ribbon button:has-text("Cho phép hàng ngắt qua trang")').first();
  await btn.click(); await W.settle(page, 500);
  ({ g } = await check('tắt ngắt hàng'));
  expect.equal(g.rowPages[ri].length, 1, `hàng ${ri + 1} nằm trọn một trang khi không cho ngắt`);
  expect.ok(await page.evaluate((ri) => Array.from(document.querySelector('.body-ed table').rows).filter((r) => !r.classList.contains('pg-gap'))[ri].dataset.nosplit === '1', ri), 'đánh dấu data-nosplit');
  await cellOf(ri); await page.locator('.tabs button:text-is("Bố cục bảng"):visible').first().click();
  await btn.click(); await W.settle(page, 500);
  ({ g } = await check('bật lại ngắt hàng'));
  expect.ok(g.rowPages[ri].length > 1, 'bật lại: hàng ngắt qua trang như cũ');

  step('Bố cục bảng › Lặp lại hàng tiêu đề: bấm ở hàng tiêu đề → bỏ lặp (không còn hàng tiêu đề ở trang sau); bấm lại → lặp lại');
  await cellOf(0); await page.locator('.tabs button:text-is("Bố cục bảng"):visible').first().click();
  const rep = page.locator('.ribbon button:has-text("Lặp lại hàng tiêu đề")').first();
  await rep.click(); await W.settle(page, 500);
  expect.equal(await page.locator('.pg-ovl table.pg-hdr').count(), 0, 'bỏ lặp: không còn hàng tiêu đề lặp');
  ({ g } = await check('bỏ lặp tiêu đề'));
  await cellOf(0); await page.locator('.tabs button:text-is("Bố cục bảng"):visible').first().click();
  await rep.click(); await W.settle(page, 500);
  ({ g, want, got } = await check('lặp lại tiêu đề'));
  expect.deepEqual(got, want, 'lặp lại: hàng tiêu đề ở đầu mỗi trang');

  step('Lưu → XML giữ hàng tiêu đề (w:tblHeader) và hàng không ngắt (w:cantSplit); mở lại: cùng số trang, tiêu đề lặp như trước');
  const pagesBefore = g.pages;
  const saved = await W.saveDocx(page, join(out, 'long-table-saved.docx'));
  const x = await (await JSZip.loadAsync(readFileSync(saved))).file('word/document.xml').async('string');
  expect.equal((x.match(/<w:tblHeader\/>/g) || []).length, 1, 'một hàng tiêu đề');
  expect.equal((x.match(/<w:cantSplit\/>/g) || []).length, 1, 'một hàng không cho ngắt (hàng 7)');
  await W.openDocx(page, baseURL, saved, /Ý kiến thẩm định/);
  ({ g, want, got } = await check('mở lại'));
  expect.equal(g.pages, pagesBefore, 'cùng số trang');
  expect.deepEqual(got, want, 'mở lại: hàng tiêu đề lặp');
  expect.equal(errs.length, 0, `lỗi trang: ${errs.slice(0, 3).join(' | ')}`);
};
