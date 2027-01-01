/* Writer: chọn nhiều vùng rời nhau bằng Ctrl (⌘ trên macOS) rồi định dạng cùng lúc như Word (góp ý chạy thử 1.0.0).
   Kiểm cả khi WebView có CSS Custom Highlight (Chromium) và khi không có (vẽ lớp phủ). */
const { join } = require('node:path');

module.exports = async ({ page, ctx, baseURL, expect, step, out }) => {
  const words = ['Xây dựng bộ', 'Tập trung các', 'Giao diện tiếng Việt'];
  const rectOf = (p, w) => p.evaluate((w) => {
    const root = document.querySelector('.writer-scroll .body-flow') || document.querySelector('.writer-scroll');
    const tw = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
    for (let n = tw.nextNode(); n; n = tw.nextNode()) {
      const i = n.data.indexOf(w);
      if (i >= 0) {
        n.parentElement.scrollIntoView({ block: 'center' });
        const r = document.createRange(); r.setStart(n, i); r.setEnd(n, i + w.length);
        const b = r.getBoundingClientRect();
        return { x0: b.left + 1, x1: b.right - 1, y: b.top + b.height / 2 };
      }
    }
    return null;
  }, w);
  const drag = async (p, w, withCtrl) => {
    const r = await rectOf(p, w);
    expect.ok(r, 'tìm thấy chữ ' + w);
    if (withCtrl) await p.keyboard.down('ControlOrMeta');
    await p.mouse.move(r.x0, r.y); await p.mouse.down(); await p.mouse.move((r.x0 + r.x1) / 2, r.y, { steps: 3 }); await p.mouse.move(r.x1, r.y, { steps: 3 }); await p.mouse.up();
    if (withCtrl) await p.keyboard.up('ControlOrMeta');
  };
  const fmtOf = (p, w) => p.evaluate((w) => {
    const root = document.querySelector('.writer-scroll');
    const tw = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
    let txt = ''; const nodes = [];
    for (let n = tw.nextNode(); n; n = tw.nextNode()) { nodes.push([n, txt.length]); txt += n.data; }
    const i = txt.indexOf(w);
    if (i < 0) return null;
    const pick = (k) => { const [n] = nodes.filter(([, o]) => o <= k).pop(); return getComputedStyle(n.parentElement); };
    const a = pick(i), b = pick(i + w.length - 1);
    return { bold: +a.fontWeight >= 600 && +b.fontWeight >= 600, italic: a.fontStyle === 'italic' && b.fontStyle === 'italic', size: a.fontSize };
  }, w);
  const badge = (p) => p.evaluate(() => Array.from(document.querySelectorAll('.st-badge')).map((b) => b.textContent).find((t) => /vùng đang chọn/.test(t)) ?? '');

  await page.goto(baseURL + '#writer');
  await page.waitForSelector('.writer-scroll .body-sec > .sheet');
  const before = await fmtOf(page, 'Tập trung các');

  step('Bôi đen vùng 1, giữ Ctrl bôi đen vùng 2 và 3 → thanh trạng thái báo 3 vùng, vùng trước vẫn tô màu chọn');
  await drag(page, words[0], false);
  await drag(page, words[1], true);
  await drag(page, words[2], true);
  expect.match(await badge(page), /3 vùng đang chọn \((Ctrl|⌘)\)/);
  expect.equal(await page.evaluate(() => CSS.highlights.get('po-multi')?.size), 2, 'hai vùng trước được tô bằng CSS Highlight');
  await page.screenshot({ path: join(out, 'writer-multisel.png') });

  step('Ctrl+B → cả ba vùng in đậm; nút Nghiêng trên Ribbon → cả ba vùng in nghiêng; phần chữ khác không đổi');
  await page.keyboard.press('ControlOrMeta+b');
  await page.waitForTimeout(150);
  for (const w of words) expect.ok((await fmtOf(page, w)).bold, 'đậm: ' + w);
  expect.match(await badge(page), /3 vùng/, 'vẫn giữ nhiều vùng sau khi định dạng (như Word)');
  await page.click('.ribbon button[aria-label^="Nghiêng"], .ribbon button[title^="Nghiêng"]');
  await page.waitForTimeout(150);
  for (const w of words) expect.ok((await fmtOf(page, w)).italic, 'nghiêng: ' + w);
  const after = await fmtOf(page, 'ăn phòng thông dụng');
  expect.ok(!after.bold && !after.italic, 'chữ ngoài vùng chọn không đổi');

  step('Cỡ chữ 16 trên Ribbon → áp cho cả ba vùng');
  { const b = page.locator('.ribbon input.rb-combo-in[aria-label^="Cỡ chữ"]').first(); await b.fill('16'); await b.press('Enter'); }
  await page.waitForTimeout(150);
  for (const w of words) expect.equal((await fmtOf(page, w)).size, (await fmtOf(page, words[0])).size);
  expect.notEqual((await fmtOf(page, words[1])).size, before.size, 'cỡ chữ đã đổi');

  step('Bấm chuột không giữ Ctrl → bỏ chọn nhiều vùng');
  const r = await rectOf(page, 'ăn phòng thông dụng');
  await page.mouse.click(r.x0 + 5, r.y);
  expect.equal(await badge(page), '');
  expect.ok(!(await page.evaluate(() => CSS.highlights.has('po-multi'))));

  step('Esc cũng bỏ chọn nhiều vùng');
  await drag(page, words[0], false);
  await drag(page, words[1], true);
  expect.match(await badge(page), /2 vùng/);
  await page.keyboard.press('Escape');
  expect.equal(await badge(page), '');

  step('WebView không có CSS Highlight (WebKit cũ) → vẽ lớp phủ tô màu cho vùng trước, định dạng vẫn áp cho mọi vùng');
  const p2 = await ctx.newPage();
  await p2.addInitScript(() => { try { delete window.Highlight; Object.defineProperty(CSS, 'highlights', { value: undefined }); } catch { /* bỏ qua */ } });
  await p2.goto(baseURL + '#writer');
  await p2.waitForSelector('.writer-scroll .body-sec > .sheet');
  await drag(p2, words[0], false);
  await drag(p2, words[1], true);
  expect.ok((await p2.$$('.multi-sel-layer > div')).length >= 1, 'có khung tô vùng trước');
  await p2.screenshot({ path: join(out, 'writer-multisel-overlay.png') });
  await p2.keyboard.press('ControlOrMeta+b');
  await p2.waitForTimeout(150);
  for (const w of words.slice(0, 2)) expect.ok((await fmtOf(p2, w)).bold, 'đậm (lớp phủ): ' + w);
  await p2.close();
};
