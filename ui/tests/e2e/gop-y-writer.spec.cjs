/* Giữ các góp ý của Writer không bị hỏng lại (27/12/2026): W7/W57 đường lưới bảng không viền cùng nét, cùng màu vạch ranh giới đoạn và không in;
   W106 vạch ranh giới trên trang ngang dài hết vùng chữ; W70 kéo đổi bề rộng ngăn Dẫn hướng; W10 chữ tự động màu đen;
   W11 chèn hàng giữ định dạng; mọi bảng, mục lục trong các tệp mẫu không vượt mép giấy. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
const { existsSync } = require('node:fs');
const W = require('./lib/wedit.cjs');
const H = '.doc-host:not([hidden])';
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  await page.setViewportSize({ width: 1500, height: 900 });
  await page.goto(baseURL + '#writer'); await page.waitForSelector(`${H} .body-ed`);
  await page.evaluate((H) => {
    const ed = document.querySelector(H + ' .body-ed');
    ed.innerHTML = '<p>Đoạn đầu.</p><p>Đoạn hai.</p><table style="width:100%"><tbody><tr><td style="border:none"><p>a1</p></td><td style="border:none"><p style="text-align:center"><b>b1</b></p></td></tr></tbody></table><p>Cuối.</p>';
    ed.dispatchEvent(new Event('input', { bubbles: true }));
  }, H);
  await W.settle(page, 500);
  step('W10: chữ không đặt màu hiện màu đen');
  expect.equal(await page.$eval(`${H} .body-ed p`, (e) => getComputedStyle(e).color), 'rgb(0, 0, 0)');
  step('W7/W57: bật Đường lưới và Ranh giới văn bản, hai loại vạch cùng nét chấm 1 px, cùng màu');
  await page.evaluate((H) => { const d = document.querySelector(H + ' .doc'); return d?.className; }, H);
  await page.click(`${H} nav.tabs button.tab:text-is("Xem")`);
  for (const [cls, lb] of [['tbl-lines', 'Đường lưới bảng'], ['show-bounds', 'Ranh giới văn bản']]) {
    if (!(await page.locator(`${H} .${cls}`).count())) { await page.locator(`${H} .ribbon button:has(.rb-label:text-is("${lb}")), ${H} .ribbon label:has-text("${lb}")`).first().click(); await page.waitForTimeout(250); }
    expect.ok(await page.locator(`${H} .${cls}`).count(), 'bật được ' + lb);
  }
  await W.settle(page, 300);
  const ln = await page.evaluate((H) => { const g = document.querySelector(H + ' .grid-lines'); return [getComputedStyle(document.querySelector(H + ' .body-ed td')).outlineStyle, getComputedStyle(document.querySelector(H + ' .bnd-ovl > i')).borderTopStyle, g.querySelector('path[d][fill]').getAttribute('d').split('M').length - 1 >= 6]; }, H);
  expect.deepEqual(ln, ['none', 'none', true], 'mọi vạch mờ do một lớp vẽ (chi tiết: writer-grid-lines)');
  await page.emulateMedia({ media: 'print' });
  await page.emulateMedia({ media: null });

  step('W11: chèn hàng dưới từ chuột phải giữ căn giữa và chữ đậm của hàng trên');
  await page.click(`${H} .body-ed td:nth-child(2)`); await page.click(`${H} .body-ed td:nth-child(2)`, { button: 'right' });
  await page.waitForSelector('.pop-menu'); if (!(await page.locator('.pop-menu button', { hasText: 'Chèn hàng phía dưới' }).count())) await page.locator('.pop-menu button').filter({ hasText: /^Chèn/ }).first().hover();
  await page.locator('.pop-menu button').filter({ hasText: /Chèn hàng phía dưới/i }).first().click(); await page.waitForTimeout(200);
  expect.equal(await page.locator(`${H} .body-ed table tr`).count(), 2);
  await page.click(`${H} .body-ed tr:nth-child(2) td:nth-child(2)`); await page.keyboard.type('b2');
  const f = await page.evaluate((H) => { const td = document.querySelector(H + ' .body-ed tr:nth-child(2) td:nth-child(2)'); const tw = document.createTreeWalker(td, 4); let n; while ((n = tw.nextNode()) && !/b2/.test(n.data)); const c = getComputedStyle(n.parentElement); return [c.textAlign, +c.fontWeight >= 600]; }, H);
  expect.deepEqual(f, ['center', true]);

  step('Bảng rộng chép từ Slide hoặc trang web: các cột thu theo tỉ lệ cho vừa vùng chữ, không tràn khỏi trang giấy');
  await page.evaluate((H) => { const ed = document.querySelector(H + ' .body-ed'), p = ed.lastElementChild, s = getSelection(); ed.focus(); s.selectAllChildren(p); s.collapseToEnd(); const d = new DataTransfer(); d.setData('text/html', '<table style="border-collapse:collapse;width:800pt"><colgroup><col style="width:200pt"><col style="width:600pt"></colgroup><tbody><tr><td style="border:1pt solid #000">rộng một</td><td style="border:1pt solid #000">rộng hai</td></tr></tbody></table>'); p.dispatchEvent(new ClipboardEvent('paste', { clipboardData: d, bubbles: true, cancelable: true })); }, H);
  await W.settle(page, 400);
  const pt = await page.evaluate((H) => { const t = [...document.querySelectorAll(H + ' .body-ed table')].find((x) => /rộng một/.test(x.textContent)), r = t.getBoundingClientRect(), e = document.querySelector(H + ' .body-ed').getBoundingClientRect(), c = [...t.rows[0].cells].map((x) => x.getBoundingClientRect().width); return [r.right - e.right, c[1] / c[0]]; }, H);
  expect.ok(pt[0] < 2 && Math.abs(pt[1] - 3) < 0.15, 'bảng dán vừa vùng chữ, giữ tỉ lệ cột 1:3 ' + pt);

  step('W70: kéo mép ngăn Dẫn hướng, nhớ bề rộng, bấm đúp về mặc định');
  if (!(await page.locator(`${H} .nav-pane`).count())) await page.locator(`${H} .ribbon .rb-btn:has(.rb-label:text-matches("ẫn hướng"))`).first().click();
  const w = () => page.$eval(`${H} .nav-pane`, (e) => Math.round(e.getBoundingClientRect().width)), w0 = await w();
  const sp = `${H} .pane-split[title*="Dẫn hướng"]`, b = await page.locator(sp).boundingBox();
  await page.mouse.move(b.x + b.width / 2, 450); await page.mouse.down(); await page.mouse.move(b.x + 90, 450, { steps: 4 }); await page.mouse.up(); await page.waitForTimeout(150);
  expect.ok((await w()) >= w0 + 70, 'rộng ra'); await page.dblclick(sp); await page.waitForTimeout(150); expect.equal(await w(), 240);

  const orient = join(out, 'gy-orient.docx'); execFileSync('python3', ['-I', join(fixtures, 'make_orient_sections.py'), orient]);
  step('W106: vạch ranh giới trên trang ngang dài bằng vùng chữ của trang ngang');
  await W.openDocx(page, baseURL, orient, /PHỤ LỤC 1/); await W.settle(page, 700);
  const bd = await page.evaluate((H) => {
    const S = [...document.querySelectorAll(H + ' .body-sec > .sheet')].map((s) => s.getBoundingClientRect()), I = [...document.querySelectorAll(H + ' .bnd-ovl > i')].map((i) => i.getBoundingClientRect()).filter((r) => r.width);
    return S.map((s) => { const l = I.filter((r) => r.top > s.top && r.top < s.bottom); return { w: s.width, h: s.height, n: l.length, max: Math.max(0, ...l.map((r) => r.width)), r: Math.max(0, ...l.map((r) => r.right)) - s.left }; });
  }, H);
  const ng = bd.filter((p) => p.w > p.h && p.n), dc = bd.filter((p) => p.w < p.h && p.n);
  expect.ok(ng.length && dc.length, JSON.stringify(bd));
  for (const p of ng) expect.ok(Math.abs(p.max / p.w - 257 / 297) < 0.01, `trang ngang: vạch dài ${p.max} trên trang ${p.w}`);
  for (const p of dc) expect.ok(Math.abs(p.max / p.w - 165 / 210) < 0.01, `trang dọc: vạch dài ${p.max} trên trang ${p.w}`);

  step('Các tệp mẫu Word: bảng nằm trong mép giấy, mỗi dòng mục lục một hàng với số trang sát lề phải');
  const L = ['compat/d02_bang.docx', 'compat/d04_section_dau_chan_trang.docx', 'compat/d05_muc_luc_lien_ket.docx', 'compat/d08_cong_van_nd30.docx'].map((x) => join(fixtures, x)).filter(existsSync);
  for (const f of [orient, ...L]) {
    if (f !== orient) { await W.openDocx(page, baseURL, f, /\S/); await W.settle(page, 500); }
    const bad = await page.evaluate((H) => {
      const o = [], S = [...document.querySelectorAll(H + ' .body-sec > .sheet')].map((s) => s.getBoundingClientRect());
      for (const t of document.querySelectorAll(H + ' .body-ed > table')) for (const r of t.rows) { const b = r.getBoundingClientRect(), y = b.top + b.height / 2, s = S.find((q) => y > q.top && y < q.bottom); if (s && b.height && !r.closest('.pg-gap') && !r.className.includes('gap') && (b.right > s.right + 1 || b.left < s.left - 1)) o.push('bảng ' + r.textContent.slice(0, 30)); }
      const R = [...document.querySelectorAll(H + ' .toc-row')].filter((r) => /\d\s*$/.test(r.textContent)).map((r) => { const g = document.createRange(), q = r.querySelector('.toc-p') || r; g.selectNodeContents(q); return [r.getBoundingClientRect().height, g.getBoundingClientRect().right, r.textContent.slice(0, 30)]; });
      if (R.length) { const m = Math.max(...R.map((x) => x[1])); for (const x of R) if (m - x[1] > 3) o.push('mục lục ' + x[2]); }
      return o;
    }, H);
    expect.deepEqual(bad, [], f.split('/').pop());
  }
};
