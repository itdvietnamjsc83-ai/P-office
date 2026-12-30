/* 30/12/2026 11:04 (W165): bảng dài qua nhiều trang, chọn hàng rồi Xóa hàng thì mất hàng bên dưới. Mỗi khe sang trang trong bảng là một hàng ẩn,
   số hàng tính lẫn cả hàng ẩn nên lệch đúng bằng số trang bảng đã qua. Xóa, chèn, chọn hàng phải trúng hàng đang chọn ở mọi trang. */
module.exports = async ({ page, baseURL, expect, step }) => {
  const ED = '.doc-host:not([hidden]) .body-ed ', bad = []; await page.setViewportSize({ width: 1400, height: 900 });
  const build = async (hdr, span) => {
    await page.goto('about:blank'); await page.goto(baseURL + '#writer'); await page.waitForSelector('.body-ed p'); await page.locator('.body-ed p').first().click();
    const rows = Array.from({ length: 90 }, (_, i) => `<tr>${span && i % 3 === 0 ? `<td rowspan="3">N${i}</td>` : span ? '' : `<td>${i}</td>`}<td>hàng ${i}</td><td>ghi ${i}</td></tr>`).join('');
    await page.evaluate((h) => { const d = new DataTransfer(); d.setData('text/html', h); d.setData('text/plain', 'x'); document.activeElement.dispatchEvent(new ClipboardEvent('paste', { clipboardData: d, bubbles: true, cancelable: true })); }, `<table border="1"><tbody>${rows}</tbody></table><p>cuối</p>`);
    await page.waitForFunction(() => document.querySelectorAll('.pg-gap').length >= 2, null, { timeout: 15000 });
    if (hdr) { await cell(0).click(); await ribbon('Lặp lại hàng tiêu đề'); await page.waitForTimeout(500); }
  };
  const cell = (i) => page.locator(ED + 'td').filter({ hasText: new RegExp(`^hàng ${i}$`) }).first();
  const list = () => page.evaluate(() => [...document.querySelector('.body-ed table').rows].filter((r) => !r.classList.contains('pg-gap')).map((r) => (r.dataset.rv || r.querySelector('del') ? '-' : '') + ([...r.cells].map((c) => c.textContent.trim()).find((x) => /^hàng \d/.test(x)) ?? '+').replace('hàng ', '')));
  const ribbon = async (n) => { await page.locator('.doc-host:not([hidden]) nav.tabs button').filter({ hasText: 'Bố cục bảng' }).first().click(); await page.locator('.ribbon button:visible').filter({ hasText: n }).first().click(); };
  const menu = async (i, n) => { await cell(i).scrollIntoViewIfNeeded(); await cell(i).click({ button: 'right' }); await page.locator('.pop-menu [role="menuitem"]:visible').filter({ hasText: n }).first().click(); await page.waitForTimeout(350); };
  const drag = async (a, b) => { await cell(a).scrollIntoViewIfNeeded(); const p = await cell(a).boundingBox(), q = await cell(b).boundingBox(); await page.mouse.move(p.x + 8, p.y + p.height / 2); await page.mouse.down(); await page.mouse.move(p.x + 30, q.y + q.height / 2, { steps: 6 }); await page.mouse.up(); await page.waitForTimeout(100); };
  const want = async (what, exp) => { const l = await list(); if (l.join() !== exp.join()) { const i = exp.findIndex((x, k) => x !== l[k]); bad.push(`${what}: từ hàng ${i} đúng ra ${exp.slice(Math.max(0, i - 1), i + 4)} nhưng là ${l.slice(Math.max(0, i - 1), i + 4)}`); } };
  const all = Array.from({ length: 90 }, (_, i) => String(i)), no = (...x) => all.filter((v) => !x.includes(+v));
  for (const [name, hdr, span] of [['bảng thường', 0, 0], ['có hàng tiêu đề lặp lại', 1, 0], ['có ô gộp dọc', 0, 1]]) {
    step(name + ': xóa, chèn hàng ở trang 1, 2, 3 bằng menu chuột phải');
    await build(hdr, span); await want('bảng ban đầu', all);
    for (const i of [10, 50, 82]) {
      await menu(i, /^Xóa hàng$/); await want(`${name}, xóa hàng ${i}`, no(i)); await page.keyboard.press('Control+z'); await page.waitForTimeout(300); await want(`${name}, Hoàn tác ${i}`, all);
      await menu(i, /^Chèn hàng phía trên$/); await want(`${name}, chèn trên ${i}`, [...all.slice(0, i), '+', ...all.slice(i)]); await page.keyboard.press('Control+z'); await page.waitForTimeout(300);
      await menu(i, /^Chèn hàng phía dưới$/); await want(`${name}, chèn dưới ${i}`, [...all.slice(0, i + 1), '+', ...all.slice(i + 1)]); await page.keyboard.press('Control+z'); await page.waitForTimeout(300);
    }
    if (!span) {
      step(name + ': kéo chọn nhiều hàng rồi xóa; Chọn hàng');
      await drag(50, 52); await menu(51, /^Xóa các hàng đã chọn$/); await want(`${name}, xóa 50–52`, no(50, 51, 52)); await page.keyboard.press('Control+z'); await page.waitForTimeout(300);
      await menu(82, /^Chọn hàng$/); const sel = await page.evaluate(() => [...document.querySelectorAll('.body-ed td.tsel')].map((c) => c.textContent.trim()).join('|')); if (sel !== '82|hàng 82|ghi 82') bad.push(`${name}, Chọn hàng 82: ${sel}`);
      await page.keyboard.press('Backspace'); await page.waitForTimeout(350); await want(`${name}, Backspace hàng 82`, no(82)); await page.keyboard.press('Control+z'); await page.waitForTimeout(300);
      await drag(10, 11); await menu(50, /^Xóa (hàng|các hàng đã chọn)$/); await want(`${name}, chọn 10–11 rồi bấm chuột phải ở hàng 50`, no(50));
    }
  }
  step('Chọn hàng ở mép trái bảng: xóa liên tiếp bằng nút Xóa trên thanh lệnh, chuột phải ở mép trái, Hoàn tác rồi chọn lại');
  await build(0, 0);
  const seld = () => page.evaluate(() => [...new Set([...document.querySelectorAll('.body-ed td.tsel')].map((c) => c.parentElement))].map((r) => r.cells[1].textContent.replace('hàng ', '')).join());
  const edge = async (i, o) => { await cell(i).scrollIntoViewIfNeeded(); const f = await page.locator(ED + 'td').filter({ hasText: new RegExp(`^${i}$`) }).first().boundingBox(); await page.mouse.move(f.x + 30, f.y + f.height / 2); await page.waitForTimeout(80); await page.mouse.move(f.x - 10, f.y + f.height / 2, { steps: 3 }); await page.waitForTimeout(80); await page.mouse.down(o); await page.mouse.up(o); await page.waitForTimeout(100); };
  const del = async () => { await page.locator('.doc-host:not([hidden]) nav.tabs button').filter({ hasText: 'Bố cục bảng' }).first().click(); await page.locator('.ribbon button:visible').filter({ hasText: /^Xóa/ }).first().click(); await page.locator('.pop-menu [role="menuitem"]:visible').filter({ hasText: /^Xóa hàng$/ }).first().click(); await page.waitForTimeout(350); };
  for (const i of [10, 50, 82]) {
    await edge(i); if (await seld() !== String(i)) bad.push(`mép trái hàng ${i}: chọn ${await seld()}`);
    await del(); await want(`mép trái, nút Xóa ${i}`, no(i));
    await del(); await want(`xóa tiếp không chọn lại sau ${i}`, no(i, i + 1)); // như Word: con trỏ nằm ở hàng kế
    await edge(i + 3); if (await seld() !== String(i + 3)) bad.push(`mép trái hàng ${i + 3} sau khi xóa: chọn ${await seld()}`);
    await del(); await want(`xóa ${i + 3} sau khi đã xóa`, no(i, i + 1, i + 3));
    for (let k = 0; k < 3; k++) { await page.keyboard.press('Control+z'); await page.waitForTimeout(300); }
    await want('Hoàn tác ba lần', all);
    await edge(i); if (await seld() !== String(i)) bad.push(`mép trái hàng ${i} sau Hoàn tác: chọn ${await seld()}`);
    await edge(i + 4, { button: 'right' }); if (await seld() !== String(i + 4)) bad.push(`chuột phải ở mép trái hàng ${i + 4} khi đang chọn hàng ${i}: chọn ${await seld()}`);
    await page.locator('.pop-menu [role="menuitem"]:visible').filter({ hasText: /^Xóa (hàng|các hàng đã chọn)$/ }).first().click(); await page.waitForTimeout(350); await want(`chuột phải ở mép trái, xóa ${i + 4}`, no(i + 4));
    await page.keyboard.press('Control+z'); await page.waitForTimeout(300);
  }
  expect.equal(bad.join('\n'), '', 'lệnh hàng trúng hàng đang chọn');
};
