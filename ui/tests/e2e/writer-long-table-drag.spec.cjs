/* Bảng dài hơn trăm trang (W174, 31/12/2026): "kéo ra đến đâu thì cái chữ và các thanh nó phải giãn ra đến đấy", "quan trọng nhất là tốc độ dàn trang".
   - trong lúc kéo bảng thật đứng yên và ẩn đi, bảng đóng thế (.po-live) chỉ dàn các hàng quanh vùng đang xem; đường kẻ, chữ, hàng tiêu đề lặp lại đi đúng theo chuột; chỗ sang trang đứng yên
   - thả chuột: mọi hàng về đủ, chia trang giống hệt chia lại từ đầu, không sót dấu tạm; Hoàn tác trả đúng như cũ
   - luật ::selection riêng cho bảng làm trình duyệt tính lại kiểu mọi chữ mỗi lần dàn trang: không được có lại */
const { execFileSync } = require('child_process');
const { join } = require('path');
const W = require('./lib/wedit.cjs');

module.exports = async ({ page, baseURL, expect, step, out }) => {
  const f = join(out, 'long-table.docx');
  execFileSync('python3', ['-I', join(__dirname, '../fixtures/make_long_table_doc.py'), f, '260']);
  await W.openDocx(page, baseURL, f, /./);
  await W.settle(page, 1200);
  const frame = () => page.evaluate(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))));
  const state = () => page.evaluate(() => {
    const t0 = document.querySelector('.body-ed table'), live = document.querySelector('.po-live > table'), t = live ?? t0, rows = [...t.rows].filter((r) => !r.classList.contains('pg-gap')), nth = new Map([...t0.rows].filter((r) => !r.classList.contains('pg-gap')).map((r, i) => [r.dataset.ox, i])), host = document.querySelector('.writer-scroll').getBoundingClientRect();
    const see = rows.filter((r) => { const q = r.getBoundingClientRect(); return q.height && q.bottom > host.top + 40 && q.top < host.bottom; });
    const xs = (r) => [...r.cells].map((c) => c.getBoundingClientRect().right);
    const hdr = [...document.querySelectorAll('.pg-ovl table.pg-hdr')].filter((h) => { const q = h.getBoundingClientRect(); return q.bottom > host.top && q.top < host.bottom; });
    return {
      shown: rows.filter((r) => r.getClientRects().length).length, all: nth.size, folded: t0.classList.contains('po-drag') && !!live, seen: getComputedStyle(t0).clipPath === 'none', gaps: t.querySelectorAll('.pg-gap-tr').length,
      xs: xs(see[1]), hdr: hdr.map((h) => xs(h.rows[0])), over: see.some((r) => [...r.cells].some((c) => c.scrollWidth > c.clientWidth + 2)),
      tops: Object.fromEntries(rows.map((r) => [nth.get(r.dataset.ox), r.getBoundingClientRect().top]).filter(([, y]) => y > host.top && y < host.bottom)), tidy: t0.outerHTML.includes('po-drag') || !!live,
      pages: document.querySelectorAll('.body-sec > .sheet').length, w: t.getBoundingClientRect().width,
    };
  });
  /** đưa chỗ sang trang 3 vào giữa màn hình rồi chờ tay nắm hiện */
  const hover = async () => {
    const c = await page.evaluate(() => {
      const s = document.querySelectorAll('.body-sec > .sheet')[2], host = document.querySelector('.writer-scroll'); host.scrollTop += s.getBoundingClientRect().top - host.getBoundingClientRect().top - 260;
      const t = document.querySelector('.body-ed table'), y = s.getBoundingClientRect().top + 120, r = [...t.rows].find((x) => !x.classList.contains('pg-gap') && x.getBoundingClientRect().top > y), q = r.cells[2].getBoundingClientRect();
      return { x: q.left + q.width / 2, y: q.top + q.height / 2, l: q.left, b: q.bottom, i: [...t.rows].filter((x) => !x.classList.contains('pg-gap')).indexOf(r) };
    });
    await W.settle(page, 200);
    await page.mouse.move(c.x, c.y); await page.mouse.move(c.x + 2, c.y); await page.waitForSelector('.tt-colresize'); await frame();
    return c;
  };
  const near = (a, b, tol, m) => expect.ok(Math.abs(a - b) <= tol, `${m}: ${a} ≈ ${b}`);

  step('Không có luật ::selection riêng cho bảng');
  const bad = await page.evaluate(() => [...document.styleSheets].flatMap((s) => { try { return [...s.cssRules].map((r) => r.selectorText ?? ''); } catch { return []; } }).filter((s) => /\btable[^,]*\s::selection/.test(s)));
  expect.deepEqual(bad, []);

  step('Kéo đường kẻ dọc: đường kẻ, chữ, hàng tiêu đề đi theo chuột từng bước');
  let c = await hover(); const s0 = await state();
  expect.ok(s0.pages > 15 && s0.hdr.length >= 1, `bảng nhiều trang (${s0.pages}), có hàng tiêu đề lặp`);
  const y = c.y; await page.mouse.move(c.l, y); await page.mouse.down();
  for (const d of [12, 30, 48, 20, -30]) {
    await page.mouse.move(c.l + d, y); await frame();
    const s = await state();
    near(s.xs[1], s0.xs[1] + d, 1.5, `đường kẻ khi kéo ${d}`); near(s.xs[2], s0.xs[2], 1.5, 'cột kế bên bù lại'); near(s.w, s0.w, 1.5, 'bề rộng bảng');
    s.hdr.forEach((h) => h.forEach((x, i) => near(x, s.xs[i], 1.5, `hàng tiêu đề lặp, cột ${i + 1}`)));
    expect.ok(!s.over, 'chữ nằm trong ô'); expect.ok(s.folded && s.shown < 90, `chỉ dàn ${s.shown}/${s.all} hàng`);
  }
  await page.mouse.up(); await W.settle(page, 600);
  const s1 = await state();
  expect.ok(!s1.folded && !s1.tidy && s1.seen, 'gỡ dấu tạm'); expect.equal(s1.shown, s1.all, 'đủ mọi hàng');
  near(s1.xs[1], s0.xs[1] - 30, 1.5, 'thả ra giữ đúng chỗ'); near(s1.hdr[0][1], s1.xs[1], 1.5, 'hàng tiêu đề lặp sau khi thả');
  const cut = () => page.evaluate(() => { const fl = document.querySelector('.body-flow').getBoundingClientRect(); return [...document.querySelector('.body-ed table').rows].filter((r) => !r.classList.contains('pg-gap')).map((r) => Math.round(r.getBoundingClientRect().top - fl.top)); });
  const a = await cut();
  await page.evaluate(() => { window.__pgFull = true; });
  await page.keyboard.press('Escape'); await page.evaluate(() => { const p = document.querySelector('.body-ed').lastElementChild; p.setAttribute('data-x', '1'); p.removeAttribute('data-x'); window.dispatchEvent(new Event('resize')); }); await W.settle(page, 600);
  const b = await cut(); expect.ok(a.every((v, i) => Math.abs(v - b[i]) <= 1), 'chia trang như chia lại từ đầu');
  await page.evaluate(() => { delete window.__pgFull; });

  step('Hoàn tác trả đúng độ rộng và số trang cũ');
  await page.evaluate(() => document.querySelector('.body-ed').focus()); await page.keyboard.press('Control+z'); await W.settle(page, 600);
  c = await hover(); let s2 = await state(); near(s2.xs[1], s0.xs[1], 1, 'cột như cũ'); expect.equal(s2.pages, s0.pages);

  step('Kéo đi rồi kéo về chỗ cũ: tài liệu không đổi');
  const html = () => page.evaluate(() => { const x = document.querySelector('.body-ed table'); return [...x.querySelectorAll('.pg-gap, [data-push]')].map((e) => e.style.height + e.style.marginTop).join() + document.querySelector('.pg-ovl').innerHTML.length; });
  const h0 = await html(); await page.mouse.move(c.l, c.y); await page.mouse.down(); await page.mouse.move(c.l + 40, c.y, { steps: 3 }); await frame(); await page.mouse.move(c.l, c.y); await frame(); await page.mouse.up(); await W.settle(page, 400);
  expect.equal(await html(), h0, 'khoảng sang trang, lớp phủ như cũ'); expect.equal((await state()).shown, s0.all);

  step('Kéo đường kẻ ngang: hàng cao theo chuột, các hàng trên đứng yên');
  c = await hover(); s2 = await state();
  await page.mouse.move(c.x, c.b); await page.mouse.down();
  for (const d of [15, 42]) {
    await page.mouse.move(c.x, c.b + d); await frame(); const s = await state();
    near(s.tops[c.i + 1], s2.tops[c.i + 1] + d, 1.5, `đường kẻ ngang khi kéo ${d}`); near(s.tops[c.i], s2.tops[c.i], 1, 'hàng đang kéo đứng yên'); expect.ok(s.folded, 'đang gấp');
  }
  await page.mouse.up(); await W.settle(page, 600);
  const s3 = await state(); expect.ok(!s3.folded && !s3.tidy && s3.shown === s3.all, 'đủ mọi hàng');
  near(s3.tops[c.i + 1] - s3.tops[c.i], s2.tops[c.i + 1] - s2.tops[c.i] + 42, 1.5, 'chiều cao hàng');

  step('Kéo vạch cột trên thước (L42-01) ở bảng dài: cột giãn, cả bảng rộng theo ngay khi kéo, con trỏ trên thước đi theo');
  c = await hover(); await page.mouse.click(c.x, c.y); await W.settle(page, 400); const s4 = await state();
  expect.ok(await page.evaluate(() => [...document.querySelectorAll('.rm-tcol')].every((m) => { const q = m.getBoundingClientRect(); return document.elementFromPoint(q.left + q.width / 2, q.top + q.height / 2) === m; })), 'vạch cột trên thước không bị tay nắm của bảng che');
  const mark = page.locator('.doc-host:not([hidden]) .rm-tcol').nth(2), mb = await mark.boundingBox(); await page.mouse.move(mb.x + mb.width / 2, mb.y + mb.height / 2); await page.mouse.down();
  for (const d of [10, 24]) {
    await page.mouse.move(mb.x + mb.width / 2 + d, mb.y + mb.height / 2); await frame(); await frame(); const s = await state();
    near(s.xs[1], s4.xs[1] + d, 2, `cột 2 giãn ${d}`); near(s.w, s4.w + d, 2, 'cả bảng rộng theo'); near(s.xs[3] - s.xs[2], s4.xs[3] - s4.xs[2], 1.5, 'cột khác giữ nguyên'); expect.ok(s.folded, 'đang gấp');
    near((await mark.boundingBox()).x, mb.x + d, 2.5, 'vạch trên thước đi theo');
  }
  await page.mouse.up(); await W.settle(page, 600);
  const s5 = await state(); expect.ok(!s5.tidy && s5.shown === s5.all, 'đủ mọi hàng'); near(s5.w, s4.w + 24, 2, 'bảng rộng thêm sau khi thả'); near(s5.hdr[0]?.[1] ?? s5.xs[1], s5.xs[1], 1.5, 'hàng tiêu đề lặp');
  await page.keyboard.press('Control+z'); await W.settle(page, 600); near((await state()).w, s4.w, 1, 'Hoàn tác');

  step('Hoàn tác, Làm lại sau khi sửa một ô: chỉ ô đó đổi (bản chụp từng hàng)');
  const cellTxt = () => page.evaluate(() => [...document.querySelectorAll('.body-ed table tr:not(.pg-gap)')].map((x) => x.textContent).join('|')), t0 = await cellTxt();
  c = await hover(); await page.mouse.click(c.x, c.y); await page.keyboard.press('End'); await page.keyboard.type(' moi'); await W.settle(page, 500);
  const t1 = await cellTxt(); expect.ok(t1 !== t0 && t1.length === t0.length + 4, 'gõ vào một ô');
  await page.keyboard.press('Control+z'); await W.settle(page, 500); expect.equal(await cellTxt(), t0, 'Hoàn tác'); await page.keyboard.press('Control+y'); await W.settle(page, 500); expect.equal(await cellTxt(), t1, 'Làm lại');
  await page.keyboard.press('Control+z'); await W.settle(page, 500);

  step('Chọn cả bảng bằng nút góc, chọn một cột: đổi phông, đậm cho mọi ô mà không đặt vùng chọn từng ô (bảng 142 trang từng treo máy)');
  await page.evaluate(() => { const o = Selection.prototype.addRange; window.__ar = 0; Selection.prototype.addRange = function (r) { window.__ar++; return o.call(this, r); }; });
  const calls = () => page.evaluate(() => { const n = window.__ar; window.__ar = 0; return n; });
  const look = (k) => page.evaluate((key) => { const o = {}; document.querySelectorAll('.body-ed table tr:not(.pg-gap)').forEach((r, i) => { if (i) [...r.cells].forEach((c, j) => { const w = document.createTreeWalker(c, NodeFilter.SHOW_TEXT, { acceptNode: (n) => (n.data.trim() ? 1 : 2) }), n = w.nextNode(); if (n) (o[j] ??= new Set()).add(getComputedStyle(n.parentElement)[key]); }); }); return Object.values(o).map((x) => [...x].join('|')); }, k);
  const bold = () => page.locator('.doc-host:not([hidden]) .ribbon button[title^="Đậm"]').first().click();
  await page.locator('.tab:text-is("Trang đầu"):visible').first().click();
  await page.evaluate(() => { document.querySelector('.writer-scroll').scrollTop = 0; }); await W.settle(page, 300);
  const top = await page.evaluate(() => { const q = document.querySelector('.body-ed table').rows[1].cells[1].getBoundingClientRect(); return { x: q.left + 20, y: q.top + 8 }; });
  await page.mouse.move(top.x, top.y); await page.mouse.move(top.x + 3, top.y); await page.locator('.tt-handle').click(); await calls();
  await page.locator('.doc-host:not([hidden]) .ribbon select[aria-label*="hông"]').first().selectOption({ label: 'Arial' }); await W.settle(page, 500);
  expect.ok((await calls()) < 40, 'không đặt vùng chọn từng ô'); expect.ok((await look('fontFamily')).every((x) => /^"?Arial"?[^|]*$/.test(x)), 'mọi ô phông Arial');
  await bold(); await W.settle(page, 500); expect.ok((await look('fontWeight')).every((x) => x === '700'), 'mọi ô đậm');
  await bold(); await W.settle(page, 500); expect.ok((await look('fontWeight')).every((x) => x === '400'), 'bấm lại: bỏ đậm hết');
  await page.mouse.move(top.x, top.y); await page.mouse.move(top.x + 2, top.y); const cs = await page.locator('.tt-colsel').nth(1).boundingBox(); await page.mouse.click(cs.x + cs.width / 2, cs.y + 4); await calls();
  await bold(); await W.settle(page, 500); const wt = await look('fontWeight'); expect.ok((await calls()) < 40, 'chọn cột: không đặt vùng chọn từng ô');
  expect.deepEqual(wt.map((x) => x === '700'), wt.map((_, j) => j === 1), 'chỉ cột đang chọn đậm');
  await page.keyboard.press('Control+z'); await W.settle(page, 400); expect.ok((await look('fontWeight')).every((x) => x === '400'), 'Hoàn tác một bước');
};
