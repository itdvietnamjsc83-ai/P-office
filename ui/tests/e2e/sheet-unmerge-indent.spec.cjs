/* 30/12/2026 10:24 (S82): bảng tính đã chỉnh gọn, bỏ gộp ô bên dưới thì các cột giãn lung tung. Ô gộp có mức thụt lề lớn ở mọi ô;
   bỏ gộp thì phần thụt rộng hơn cột đẩy cột giãn ra trên màn hình (số đo trong tệp không đổi). Cột, hàng phải đứng yên tuyệt đối, chữ không được mất, bản in cũng vậy. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const G = '.doc-host:not([hidden]) .sheet-scroll:not(.pane) ', MG = '.ribbon button:has(.rb-label:text-is("Gộp & căn giữa")):visible', bad = [];
  await page.setViewportSize({ width: 1500, height: 900 });
  const f = join(out, 'unmerge-indent.xlsx'); execFileSync('python3', ['-I', join(fixtures, 'make_unmerge_indent.py'), f]);
  await page.goto(baseURL); await page.waitForSelector('button.launch.open');
  const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.locator('button.launch.open:visible').first().click()]); await ch.setFiles(f);
  await page.waitForSelector(G + 'td[data-a="C8"]'); await page.waitForSelector('.work-loading', { state: 'detached' }); await page.waitForTimeout(300);
  const size = () => page.evaluate((G) => { const t = document.querySelector(G + 'table.cells'), z = document.querySelectorAll(G + 'col'); return {
    dom: [...t.querySelectorAll('thead th')].slice(1, 9).map((d) => d.getBoundingClientRect().width.toFixed(1)).join(' ') + ' | ' + [...t.querySelectorAll('tbody tr[data-r]')].slice(0, 16).map((d) => d.getBoundingClientRect().height.toFixed(1)).join(' '),
    lech: [...t.querySelectorAll('thead th')].slice(1, 9).filter((d, i) => Math.abs(d.getBoundingClientRect().width - parseFloat(z[i + 1].style.width)) > 1).length }; }, G);
  const go = async (a) => { const n = page.locator('.doc-host:not([hidden]) .namebox').first(); await n.fill(a); await n.press('Enter'); await page.waitForTimeout(120); };
  const s0 = await size(); expect.equal(s0.lech, 0, 'cột vẽ đúng số đo');
  for (const view of ['Bình thường', 'Xem ngắt trang']) {
    step(`${view}: bỏ gộp từng ô có thụt lề lớn, Hoàn tác, Làm lại → không cột, hàng nào đổi`);
    if (view !== 'Bình thường') { await page.locator('.tabs button:text-is("Xem")').click(); await page.locator('.ribbon button:visible', { hasText: view }).first().click(); await page.waitForTimeout(300); await page.locator('.tabs button:text-is("Trang đầu")').click(); }
    for (const a of ['C8', 'C10', 'C12', 'C14']) {
      await go(a);
      for (const [n, k] of [['bỏ gộp'], ['Hoàn tác', 'Control+z'], ['Làm lại', 'Control+y']]) {
        if (k) await page.keyboard.press(k); else await page.locator(MG).first().click();
        await page.waitForTimeout(150); const s = await size(); if (s.dom !== s0.dom || s.lech) bad.push(`${view} ${n} ${a}: ${s.dom}`);
      }
    }
    const seen = await page.evaluate((G) => { const td = document.querySelector(G + 'td[data-a="C10"]'), g = document.createRange(); g.selectNodeContents(td); const b = td.getBoundingClientRect(), q = [...g.getClientRects()].filter((x) => x.width > 5); return q.length > 0 && q[0].left >= b.left - 1 && q[0].left < b.right - 20; }, G);
    if (!seen) bad.push(view + ': C10 (Xuống dòng, thụt lề hơn cột) không thấy chữ');
    if (view === 'Bình thường') for (let i = 0; i < 4; i++) { await page.keyboard.press('Control+z'); await page.waitForTimeout(80); }
  }
  expect.equal(await page.locator(G + 'td[data-a="D8"]').count(), 1, 'đã bỏ gộp');
  step('Bản in: cột đúng tỉ lệ như lưới, C10 vẫn có chữ');
  await page.keyboard.press('Control+p'); await page.waitForSelector('.print-preview .po-page table.po-grid'); await page.waitForTimeout(300);
  const p = await page.evaluate(() => { const t = document.querySelector('.print-preview .po-page table.po-grid'), W = [...t.rows[2].cells].map((x) => x.getBoundingClientRect().width), td = [...t.rows[9].cells].find((x) => x.textContent.trim()), b = td.getBoundingClientRect(), g = document.createRange(); g.selectNodeContents(td);
    const q = [...g.getClientRects()].filter((x) => x.width > 2); const S = W.reduce((a, x) => a + x, 0); return { r: W.map((x) => x / S), txt: q.length > 0 && q[0].left < b.right - 5 }; });
  const w = s0.dom.split(' ').slice(0, 6).map(Number), S = w.reduce((a, x) => a + x, 0); p.r.forEach((x, i) => { if (Math.abs(x - w[i] / S) > 0.006) bad.push(`bản in cột ${i + 1}: ${x.toFixed(4)} so ${(w[i] / S).toFixed(4)}`); }); // phần của từng cột trên cả bề rộng
  if (!p.txt) bad.push('bản in: C10 mất chữ');
  expect.equal(bad.join('\n'), '', 'bỏ gộp: trang tính đứng yên');
};
