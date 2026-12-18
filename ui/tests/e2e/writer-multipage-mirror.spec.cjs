/* Góp ý 08:07 18/12/2026 (Mac): "thu nhỏ không tự sắp xếp hiển thị nhiều trang". WebKit (Mac/iPhone) chưa có column-wrap nên
   lưới nhiều trang dựng bằng bản sao từng trang (.mp-mirror). Kịch bản ép trình duyệt "không có column-wrap" để chạy được cả
   trên Chromium, và chạy thật trên WebKit (PW_BROWSER=webkit):
   - thu nhỏ → các trang tự xếp hàng ngang như Word (trang 1, 2 cùng hàng, thứ tự theo hàng), ô trang thẳng hàng đều nhau
   - mỗi ô hiện ĐÚNG trang của nó: từng dòng chữ cùng trang, cùng vị trí so với mép trang như tài liệu thật
   - bấm vào chữ ở trang 3 → về một cột cùng mức thu phóng, con trỏ đặt đúng đoạn vừa bấm; gõ được; thu nhỏ lại → lưới hiện lại
   - mở tệp mới nạp nội dung khác → lưới cập nhật theo */
const W = require('./lib/wedit.cjs');

module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.addInitScript(() => {
    const orig = CSS.supports.bind(CSS);
    CSS.supports = (a, b) => (/column-wrap|column-height/.test(String(a)) ? false : b === undefined ? orig(a) : orig(a, b));
  });
  await page.setViewportSize({ width: 1500, height: 900 });
  const f = W.makeAdminDoc(out, 'mirror.docx', 30);
  await W.openDocx(page, baseURL, f);
  const zoomTo = async (pct) => {
    await page.evaluate(() => window.dispatchEvent(new CustomEvent('po-zoom', { detail: 'reset' })));
    const n = Math.round((pct - 100) / 10);
    for (let i = 0; i < Math.abs(n); i++) await page.evaluate((d) => window.dispatchEvent(new CustomEvent('po-zoom', { detail: d })), n > 0 ? 10 : -10);
    await W.settle(page, 500);
  };
  // dòng chữ của trang k: [x, y] so với góc trang (px ở 100%) – ở tài liệu thật (ẩn) và trong ô bản sao
  const pageLines = (k) => page.evaluate((k) => {
    const sec = document.querySelector('.mp-wrap > .body-sec');
    const z = sec.getBoundingClientRect().width / sec.offsetWidth;
    const collect = (root, sheet, clip) => {
      const S = sheet.getBoundingClientRect(); const out = [];
      const tw = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
      for (let n; (n = tw.nextNode());) {
        if (!n.data.trim() || n.parentElement.closest('.pg-gap, .pg-ovl, .sec-tag')) continue;
        const rg = document.createRange(); rg.selectNodeContents(n);
        for (const rc of rg.getClientRects()) {
          if (rc.width < 0.5) continue;
          const cy = rc.top + rc.height / 2;
          if (cy < S.top || cy > S.bottom) continue;
          if (clip && (cy < clip.top || cy > clip.bottom)) continue;
          out.push(`${Math.round((rc.left - S.left) / z)},${Math.round((rc.top - S.top) / z)},${n.data.slice(0, 6)}`);
        }
      }
      return out;
    };
    const real = collect(sec.querySelector('.body-ed'), sec.querySelectorAll(':scope > .sheet')[k], null);
    const cells = [...document.querySelectorAll('.mp-mirror > .mp-cell:not(.cover)')];
    const cell = cells[k]; if (!cell) return { real, mir: null };
    cell.scrollIntoView({ block: 'center' });
    const cs = cell.querySelector('.mpm-sec');
    const mir = cs ? collect(cs.querySelector('.body-ed'), cs.querySelectorAll(':scope > .sheet')[k], cell.getBoundingClientRect()) : [];
    return { real, mir };
  }, k);

  step('Thu nhỏ 50% → các trang tự xếp hàng ngang (bản sao từng trang), hàng lối thẳng, thứ tự theo hàng như Word');
  await zoomTo(50);
  await page.waitForSelector('.mp-mirror .mp-cell');
  const g = await page.evaluate(() => {
    const cells = [...document.querySelectorAll('.mp-mirror > .mp-cell')].map((c) => c.getBoundingClientRect());
    const sheets = document.querySelectorAll('.mp-wrap > .body-sec > .sheet').length;
    const tops = [...new Set(cells.map((r) => Math.round(r.top)))];
    return { n: cells.length, sheets, perRow: cells.filter((r) => Math.round(r.top) === Math.round(cells[0].top)).length, rows: tops.length, sameW: cells.every((r) => Math.abs(r.width - cells[0].width) < 1), x01: [cells[0].left, cells[1]?.left], realHidden: getComputedStyle(document.querySelector('.mp-wrap')).visibility };
  });
  expect.equal(g.n, g.sheets, `mỗi trang một ô (${g.n} ô / ${g.sheets} trang)`);
  expect.ok(g.perRow >= 2, `nhiều trang trên một hàng (${g.perRow})`);
  expect.ok(g.x01[1] > g.x01[0], 'trang 2 nằm bên phải trang 1 (thứ tự theo hàng)');
  expect.ok(g.sameW, 'các ô trang đều nhau');
  expect.equal(g.realHidden, 'hidden', 'tài liệu thật (một cột) ẩn sau lưới');

  step('Mỗi ô hiện đúng trang của nó: từng dòng chữ cùng vị trí so với mép trang như tài liệu thật (trang 1, 2, 5, cuối)');
  for (const k of [0, 1, 4, g.sheets - 1]) {
    await W.settle(page, 150);
    const { real, mir } = await pageLines(k);
    expect.ok(real.length > 0, `trang ${k + 1} có chữ (${real.length}, bản sao ${mir && mir.length})`);
    // WebKit làm tròn điểm ảnh khác nhau giữa bản sao và bản thật khi thu nhỏ → cho lệch ≤ 3 px (ở 100%), cùng chữ, cùng thứ tự
    const near = (a, b) => { const [x1, y1, t1] = a.split(','), [x2, y2, t2] = b.split(','); return t1 === t2 && Math.abs(x1 - x2) <= 3 && Math.abs(y1 - y2) <= 3; };
    const bad = real.map((r, i) => (mir[i] && near(r, mir[i]) ? null : `${r} ≠ ${mir[i]}`)).filter(Boolean);
    expect.ok(mir.length === real.length && !bad.length, `trang ${k + 1}: bản sao khác tài liệu thật (${mir.length}/${real.length} dòng) ${bad.slice(0, 3).join(' | ')}`);
  }

  step('Bấm vào chữ ở trang 3 → về một cột cùng mức 50%, con trỏ đặt tại đoạn vừa bấm; gõ được');
  const target = await page.evaluate(() => {
    const cell = document.querySelectorAll('.mp-mirror > .mp-cell')[2]; cell.scrollIntoView({ block: 'center' });
    const ps = [...cell.querySelectorAll('.body-ed > p')]; const cr = cell.getBoundingClientRect();
    const p = ps.find((x) => { const r = x.getBoundingClientRect(); return r.top > cr.top + 120 && r.bottom < cr.bottom - 60 && x.textContent.trim().length > 30; });
    const tw = document.createTreeWalker(p, NodeFilter.SHOW_TEXT); const t = tw.nextNode();
    const rg = document.createRange(); rg.setStart(t, 3); rg.setEnd(t, 4); const r = rg.getBoundingClientRect();
    return { x: r.left + r.width / 2, y: r.top + r.height / 2, text: p.textContent.slice(0, 40) };
  });
  await page.mouse.click(target.x, target.y);
  await W.settle(page, 400);
  const after = await page.evaluate(() => {
    const s = getSelection(); const blk = s.anchorNode && (s.anchorNode.nodeType === 1 ? s.anchorNode : s.anchorNode.parentElement).closest('.body-ed > *');
    return { mirror: !!document.querySelector('.mp-mirror'), text: blk?.textContent.slice(0, 40), inReal: !!blk?.closest('.mp-wrap'), pct: document.querySelector('.st-pct')?.textContent };
  });
  expect.ok(!after.mirror, 'về xem một cột');
  expect.equal(after.pct?.trim(), '50%', 'giữ mức thu phóng');
  expect.ok(after.inReal && after.text === target.text, `con trỏ ở đúng đoạn vừa bấm: ${after.text} / ${target.text}`);
  await page.keyboard.type('XYZ');
  await W.settle(page, 300);
  expect.ok(await page.evaluate(() => document.querySelector('.mp-wrap .body-ed').textContent.includes('XYZ')), 'gõ được tại chỗ bấm');

  step('Thu nhỏ lại (40%) → lưới bản sao hiện lại và có chữ vừa gõ');
  await zoomTo(40);
  await page.waitForSelector('.mp-mirror .mp-cell');
  await W.settle(page, 300);
  const has = await page.evaluate(() => { const c = document.querySelectorAll('.mp-mirror > .mp-cell')[2]; c.scrollIntoView({ block: 'center' }); return new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(() => r(c.textContent.includes('XYZ'))))); });
  expect.ok(has, 'bản sao trang 3 có chữ vừa gõ');
  await zoomTo(100);
};
