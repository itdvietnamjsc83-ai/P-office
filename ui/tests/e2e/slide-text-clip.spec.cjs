/* 26/12/2026 – đang gõ chữ trên trang chiếu: Cắt/Sao chép/Dán của thanh lệnh tác động lên chữ đang chọn, không cắt mất trang chiếu,
   không dán thành khung mới; không gõ chữ thì vẫn chép cả trang như cũ. */
module.exports = async ({ page, browser, baseURL, expect, step }) => {
  void page; const ctx = await browser.newContext({ viewport: { width: 1300, height: 850 } }); await ctx.grantPermissions(['clipboard-read', 'clipboard-write'], { origin: new URL(baseURL).origin }).catch(() => undefined); // WebKit: không có quyền này, clipboard dùng được sẵn
  const p = await ctx.newPage();
  await p.goto(baseURL + '#slide'); await p.waitForSelector('.slide-stage .sl-ph'); await p.waitForTimeout(700);
  const st = () => p.evaluate(() => ({ n: document.querySelectorAll('.thumbs .thumb').length, sh: document.querySelectorAll('.slide-stage .sl-shape').length, t: document.querySelector('.slide-stage .sl-ph').innerText.replace(/\u00a0/g, ' ').replace(/ +/g, ' ').trim() }));
  const cmd = async (t) => { await p.locator(`.ribbon button[title^="${t}"]`).first().click(); await p.waitForTimeout(500); };
  const a = await st(); const q = await p.locator('.slide-stage .sl-ph').first().boundingBox();
  step('Cắt chữ đang chọn'); await p.mouse.dblclick(q.x + q.width / 2, q.y + q.height / 2); await p.waitForTimeout(200);
  const w = await p.evaluate(() => getSelection().toString().trim()); expect.ok(w.length > 1);
  await cmd('Cắt'); let b = await st(); expect.equal(b.n, a.n, 'còn đủ trang chiếu'); expect.ok(!b.t.includes(w), 'chữ đã cắt');
  step('Dán lại vào chỗ con trỏ'); await cmd('Dán'); b = await st(); expect.equal(b.t, a.t); expect.equal(b.sh, a.sh, 'không sinh khung mới');
  step('Sao chép chữ rồi dán'); await p.mouse.dblclick(q.x + q.width / 2, q.y + q.height / 2); await cmd('Sao chép'); await p.keyboard.press('End'); await cmd('Dán'); b = await st();
  expect.equal(b.t.split(w).length, a.t.split(w).length + 1, 'thêm đúng một lần'); expect.equal(b.n, a.n); expect.equal(b.sh, a.sh);
  step('Không gõ chữ: chép, dán cả trang chiếu'); await p.keyboard.press('Escape'); await p.keyboard.press('Escape'); await p.locator('.thumbs .thumb').nth(1).click(); await p.waitForTimeout(200); await cmd('Sao chép'); await cmd('Dán'); expect.equal((await st()).n, a.n + 1);
  await ctx.close();
};
