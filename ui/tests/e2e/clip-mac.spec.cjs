/* 26/12/2026 – Nút Dán trên bản cài đặt macOS đọc bộ nhớ tạm qua vỏ (shell/clipboard.ts): chạy lại kịch bản clip-field với vỏ macOS giả lập,
   rồi dán HTML từ phần mềm khác vào Writer: giữ định dạng, bỏ mã chạy được. */
const { clipContext } = require('./lib/mac-clip.cjs');

module.exports = async (o) => {
  const { browser, baseURL, expect, step } = o;
  await require('./clip-field.spec.cjs')({ ...o, mac: true });
  step('Writer: nút Dán nhận HTML của phần mềm khác qua vỏ, bỏ mã chạy được');
  const ctx = await clipContext(browser, baseURL, true), p = await ctx.newPage();
  await p.goto(baseURL + '#writer'); await p.waitForSelector('.body-ed p'); await p.waitForTimeout(500);
  await p.evaluate(() => {
    Object.assign(window.__clip, { html: '<html><body><p>Chữ <b onclick="window.__bad=1">đậm ngoài</b><img src="x:y" onerror="window.__bad=1"><script>window.__bad=1</script></p></body></html>', text: 'Chữ đậm ngoài' });
    const l = [...document.querySelectorAll('.body-ed > p')].filter((x) => x.textContent.length > 20)[0], r = document.createRange(); r.selectNodeContents(l); r.collapse(false);
    document.querySelector('.body-ed').focus(); const s = getSelection(); s.removeAllRanges(); s.addRange(r);
  });
  await p.locator('.ribbon button[title^="Dán"]').first().click(); await p.waitForTimeout(600);
  const g = await p.evaluate(() => ({ reads: window.__clipReads, bad: window.__bad ?? 0, on: document.querySelectorAll('.body-ed [onclick], .body-ed [onerror], .body-ed script').length, b: [...document.querySelectorAll('.body-ed b, .body-ed strong, .body-ed span')].some((e) => e.textContent === 'đậm ngoài' && +getComputedStyle(e).fontWeight >= 600) }));
  expect.deepEqual(g, { reads: 1, bad: 0, on: 0, b: true });
  await ctx.close();
};
