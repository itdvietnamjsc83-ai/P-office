/* W128 (27/12/2026 22:12, tệp Tập 8: "bảng gần cuối, nó là lỗi lặp lại tiêu đề, tôi tắt chức năng lặp lại tiêu đề đi, xong mở lại là hết lỗi"):
   lề đối xứng, bảng đang nằm gọn ở trang chẵn (dời trái) rồi chạy qua trang – hàng tiêu đề lặp lại lệch trái 19 px so với thân bảng, đường kẻ
   thừa ở lề dưới. Kiểm: trên mọi trang, hàng tiêu đề lặp lại và dải che chỗ ngắt thẳng mép với bảng của nó, cột thẳng cột. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const f = join(out, 'mirror-landscape.docx');
  execFileSync('python3', ['-I', join(fixtures, 'make_mirror_landscape.py'), f]);
  await W.openDocx(page, baseURL, f, /./); await W.settle(page, 1200);
  const check = async (min) => {
    const g = await page.evaluate(() => {
      const H = '.doc-host:not([hidden]) ', T = [...document.querySelectorAll(H + '.body-ed > table')], bad = []; let hdr = 0, mask = 0;
      for (const o of document.querySelectorAll(H + '.pg-ovl > *')) {
        const t = o.__t, q = o.getBoundingClientRect(), row = [...t.rows].find((r) => !r.classList.contains('pg-gap') && r.getBoundingClientRect().top >= q.bottom - 3); // hàng đầu tiên nằm trọn ở trang của lớp phủ
        const b = t.getBoundingClientRect();
        if (o.classList.contains('pg-mask')) { mask++; if (Math.abs(q.left + 1 - b.left) > 1.5) bad.push(['dải che', T.indexOf(t), Math.round(q.left - b.left)]); continue; }
        hdr++; if (!row) continue;
        [...o.rows[0].cells].forEach((c, i) => { const d = c.getBoundingClientRect().left - row.cells[i].getBoundingClientRect().left; if (Math.abs(d) > 1.2) bad.push(['cột', T.indexOf(t), i, Math.round(d)]); });
      }
      return { hdr, mask, bad };
    });
    expect.ok(g.hdr >= min, JSON.stringify(g)); expect.equal(g.bad.length, 0, JSON.stringify(g.bad.slice(0, 8)));
  };
  await step('Mở tệp: hàng tiêu đề lặp lại thẳng cột với thân bảng', () => check(3));
  await step('Tắt rồi bật Lặp lại hàng tiêu đề: vẫn thẳng cột', async () => {
    const T = page.locator('.doc-host:not([hidden]) .body-ed > table');
    for (const on of ['', '1']) { await T.nth(2).evaluate((t, v) => [...t.rows[0].cells].forEach((c) => { if (v) c.dataset.hdr = v; else delete c.dataset.hdr; }), on); await W.settle(page, 500); }
    await T.nth(1).locator('td').nth(1).click(); await page.keyboard.press('End'); await page.keyboard.type(' bổ sung'); await W.settle(page, 700);
    await check(3);
  });
  await step('Bảng nằm gọn ở trang chẵn bị đẩy vắt sang trang lẻ khi gõ thêm phía trên: thẳng cột ở mọi lần chia trang', async () => {
    const cap = page.locator('.doc-host:not([hidden]) .body-ed > p', { hasText: 'Bảng 0.' }).first(), n0 = await page.locator('.doc-host:not([hidden]) .pg-ovl .pg-hdr').count();
    await cap.click(); await page.keyboard.press('Home'); let most = n0;
    for (let i = 0; i < 9; i++) { await page.keyboard.type('Đoạn thêm '.repeat(30)); await page.keyboard.press('Enter'); await W.settle(page, 400); await check(3); most = Math.max(most, await page.locator('.doc-host:not([hidden]) .pg-ovl .pg-hdr').count()); }
    expect.ok(most > n0, 'bảng 0 chưa lần nào vắt trang');
  });
};
