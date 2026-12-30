/* 30/12/2026 11:19 (W168): chọn toàn bộ rồi chạy một lệnh mà lệnh chỉ ăn một phần. Ctrl+A rồi chạy liên tiếp các lệnh hay dùng, không chọn lại:
   mọi chữ trong thân bài (đoạn, đề mục, ô bảng, mục danh sách mọi cấp) phải đổi, vùng chọn phải còn nguyên sau từng lệnh. Mục lục tự động theo kiểu của mục lục nên không tính. */
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, fixtures }) => {
  await page.setViewportSize({ width: 1500, height: 900 }); const H = '.doc-host:not([hidden]) ', bad = [];
  const len = () => page.evaluate(() => getSelection().toString().replace(/\s/g, '').length);
  const miss = (fn) => page.evaluate(([H, fn]) => { const f = eval(fn), out = [], tw = document.createTreeWalker(document.querySelector(H + '.body-ed'), 4); for (let x; (x = tw.nextNode());) { const e = x.parentElement; if (!x.data.trim() || e.closest('.pg-gap, .wsh, .sec-tag, .brk, svg, .eq, .kobj, .hf-box, .hid, .toc, [hidden]') || !e.getClientRects().length) continue; if (!f(e, e.closest('li, p, h1, h2, h3, h4, h5, h6, blockquote, td') ?? e)) out.push(x.data.trim().slice(0, 20)); } return out; }, [H, '(' + fn.toString() + ')']);
  const sel = (i, v) => page.locator(H + '.ribbon select:visible').nth(i).selectOption(v);
  for (const f of ['d01_co_ban', 'd02_bang', 'd05_muc_luc_lien_ket', 'd06_kieu_danh_so', 'd08_cong_van_nd30']) {
    step(f + ': Ctrl+A rồi chạy lần lượt từng lệnh');
    await page.goto('about:blank'); await page.goto(baseURL); await page.waitForSelector('button.launch.open'); const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.locator('button.launch.open:visible').first().click()]); await ch.setFiles(join(fixtures, 'compat', f + '.docx')); await page.waitForSelector(H + '.body-ed p'); await page.waitForSelector('.work-loading', { state: 'detached' }); await page.waitForTimeout(700);
    await page.locator('.tabs button:text-is("Trang đầu"):visible').click(); await page.locator(H + '.body-ed p').first().click(); await page.keyboard.press('Control+a'); await page.waitForTimeout(150); const n0 = await len();
    const one = async (n, act, fn) => { await act(); await page.waitForTimeout(300); const m = await miss(fn), n1 = await len(); if (m.length) bad.push(`${f}, ${n}: sót ${m.length}: ${m.slice(0, 5).join(' | ')}`); if (n1 !== n0) bad.push(`${f}, ${n}: vùng chọn từ ${n0} còn ${n1} chữ`); };
    await one('phông', () => sel(0, 'Arial'), (e) => /^"?Arial/.test(getComputedStyle(e).fontFamily));
    await one('cỡ chữ', () => sel(1, '16'), (e) => Math.abs(parseFloat(getComputedStyle(e).fontSize) - 21.33) < 0.3 || !!e.closest('sup, sub'));
    await one('đậm', () => page.keyboard.press('Control+b'), (e) => +getComputedStyle(e).fontWeight >= 600);
    await one('nghiêng', () => page.keyboard.press('Control+i'), (e) => getComputedStyle(e).fontStyle === 'italic');
    await one('căn giữa', () => page.keyboard.press('Control+e'), (e, b) => getComputedStyle(b).textAlign === 'center');
    await one('căn đều', () => page.keyboard.press('Control+j'), (e, b) => getComputedStyle(b).textAlign === 'justify');
    await one('giãn dòng 1,5', () => page.keyboard.press('Control+5'), (e, b) => /1\.5/.test(b.style.cssText));
    await one('giãn dòng đơn', () => page.keyboard.press('Control+1'), (e, b) => !/1\.5/.test(b.style.cssText));
  }
  expect.equal(bad.join('\n'), '', 'lệnh ăn trên toàn bộ vùng chọn');
};
