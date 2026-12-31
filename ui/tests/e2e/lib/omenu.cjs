/* Mở và chọn lệnh trong bảng lệnh chuột phải theo tên, đi qua từng mục con: cmd('Số trang', 'Kiểu số', 'i') */
const W = require('./wedit.cjs');
const esc = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
module.exports = (page, H = '.doc-host:not([hidden])') => {
  const o = {
    item: (t) => page.locator('.pop-menu').last().locator('[role="menuitem"]').filter({ hasText: new RegExp('^\\s*' + esc(t)) }).first(),
    cmd: async (...path) => { for (const t of path) { const n = page.locator('.pop-menu').last().locator(`[role="menuitem"]`); const no = await n.evaluateAll((x) => x.filter((e) => e.querySelector('.pm-label') && !e.querySelector('svg, img, .bu-prev, .ca-prev, .pm-sw, i, b')).map((e) => e.textContent.trim())); if (no.length) throw new Error('Lệnh thiếu biểu tượng: ' + no.join(' | ')); const i = await n.evaluateAll((x, w) => x.findIndex((e) => (e.querySelector('.pm-label')?.textContent ?? e.textContent).trim() === w || (w.includes(' – ') && e.textContent.trim().endsWith(w)) || (e.getAttribute('title') ?? e.getAttribute('aria-label')) === w), t); if (i < 0) throw new Error(`Không có lệnh "${t}" trong: ` + (await n.allTextContents()).join(' | ')); await n.nth(i).click(); await page.waitForTimeout(170); } await W.settle(page, 300); },
    close: async () => { while (await page.locator('.pop-menu').count()) { await page.keyboard.press('Escape'); await page.waitForTimeout(60); } },
    head: () => page.locator('.pop-menu .pm-head').first().textContent(),
    names: () => page.locator('.pop-menu').first().locator('[role="menuitem"]').evaluateAll((x) => x.map((e) => (e.querySelector('.pm-label')?.textContent ?? e.textContent).trim())),
    right: async (sel, i = 0) => { const l = page.locator(`${H} ${sel}`).nth(i); await l.scrollIntoViewIfNeeded(); const p = await l.evaluate((el) => { const w = document.createTreeWalker(el, 4); let t = null, n; while ((n = w.nextNode())) if (n.data.trim()) t = n; const b = el.getBoundingClientRect(); if (!t) return [b.x + Math.min(30, b.width / 2), b.y + b.height / 2]; const r = document.createRange(), k = t.data.trimEnd().length; r.setStart(t, k - 1); r.setEnd(t, k); const q = r.getBoundingClientRect(); return [q.x + q.width / 2, q.y + q.height / 2]; }); await page.mouse.click(p[0], p[1], { button: 'right' }); await page.waitForSelector('.pop-menu'); await page.waitForTimeout(120); },
    set: async (html) => { await page.evaluate(([h, H]) => { document.querySelector(H + ' .body-ed').innerHTML = h; }, [html, H]); await page.locator(`${H} .body-ed p`).last().click(); await page.keyboard.press('End'); await page.keyboard.type('y'); await W.settle(page, 400); },
    undo: async () => { await page.keyboard.press('Control+z'); await W.settle(page, 400); },
    redo: async () => { await page.keyboard.press('Control+y'); await W.settle(page, 400); },
  };
  return o;
};
