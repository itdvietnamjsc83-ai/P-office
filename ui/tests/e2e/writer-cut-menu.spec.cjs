/* 26/12/2026 – Cắt bằng menu chuột phải/thanh lệnh phải xóa chữ đang chọn (execCommand('delete') lồng trong execCommand('cut') bị trình duyệt
   từ chối khi vùng chọn nằm gọn trong một đoạn); Hoàn tác một lần trả lại; Dán ra đúng chữ. Ctrl+X vẫn như cũ. Sheet: bấm ô tên chọn sẵn chữ. */
module.exports = async ({ page, browser, baseURL, expect, step }) => {
  const ctx = await browser.newContext({ viewport: { width: 1300, height: 850 } }); if (browser.browserType().name() === 'chromium') await ctx.grantPermissions(['clipboard-read', 'clipboard-write'], { origin: new URL(baseURL).origin }); // WebKit không có quyền này
  const p = await ctx.newPage(); void page;
  await p.goto(baseURL + '#writer'); await p.waitForSelector('.body-ed p'); await p.waitForTimeout(500);
  const pick = () => p.evaluate(() => { const e = [...document.querySelectorAll('.body-ed p')].find((x) => x.textContent.length > 60); e.id = 'zz'; e.scrollIntoView({ block: 'center' }); const t = document.createTreeWalker(e, 4).nextNode(); const r = document.createRange(); r.setStart(t, 4); r.setEnd(t, 12); e.closest('[contenteditable="true"]').focus(); const s = getSelection(); s.removeAllRanges(); s.addRange(r); const q = r.getBoundingClientRect(); return { x: q.x + 8, y: q.y + q.height / 2, t: s.toString(), all: e.textContent }; });
  const txt = () => p.evaluate(() => (document.getElementById('zz') ?? [...document.querySelectorAll('.body-ed p')].find((x) => x.textContent.length > 50)).textContent);
  for (const how of ['menu chuột phải', 'thanh lệnh', 'Ctrl+X']) {
    step('Cắt bằng ' + how); const a = await pick(); await p.waitForTimeout(150);
    if (how === 'menu chuột phải') { await p.mouse.click(a.x, a.y, { button: 'right' }); await p.locator('[role=menu] >> text="Cắt"').first().click(); }
    else if (how === 'thanh lệnh') await p.locator('.ribbon button[title^="Cắt"]').first().click(); else await p.keyboard.press('Control+x');
    await p.waitForTimeout(300); expect.equal(await txt(), a.all.slice(0, 4) + a.all.slice(12), how + ' phải xóa chữ');
    await p.keyboard.press('Control+v'); await p.waitForTimeout(300); expect.equal(await txt(), a.all, how + ' rồi dán');
    await p.keyboard.press('Control+z'); await p.keyboard.press('Control+z'); await p.waitForTimeout(300); expect.equal(await txt(), a.all, how + ' hoàn tác');
  }
  step('Sheet: bấm ô tên, gõ C10, Enter → tới C10');
  await p.goto('about:blank'); await p.goto(baseURL + '#sheet'); await p.waitForSelector('td[data-a="A1"]'); await p.click('.namebox'); await p.keyboard.type('C10'); await p.keyboard.press('Enter'); await p.waitForTimeout(200);
  expect.equal(await p.evaluate(() => document.querySelector('td.focus')?.dataset.a), 'C10');
  await ctx.close();
};
