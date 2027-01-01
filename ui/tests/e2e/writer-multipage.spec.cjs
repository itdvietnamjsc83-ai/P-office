/* Xem nhiều trang (góp ý W18, 17/12/2026): "trên màn hình rộng hoặc khi thu nhỏ trang thì có thể hiện nhiều trang trên một
   màn hình / đảm bảo các trang hiển thị vừa trong khung hình" – như Word: thu nhỏ đủ chỗ thì các trang tự xếp cạnh nhau,
   Xem › Nhiều trang, Xem › Một trang. Vẫn soạn thảo bình thường trong lưới trang:
   - mọi dòng chữ nằm đúng chỗ trên trang của nó, y hệt khi xem một trang (đo vị trí từng dòng so với mép trang)
   - số trang hiện tại theo ô giấy chứa con trỏ; đầu/chân trang trên đúng trang
   - gõ chữ dài thêm trang; Backspace ở đầu trang gộp với đoạn trước, Backspace đầu dòng sau khoảng trống chia trang xóa
     ký tự cuối dòng trên (như Word); lưu DOCX không lẫn khoảng trống chia trang */
const { join } = require('path');
const W = require('./lib/wedit.cjs');

module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.setViewportSize({ width: 1600, height: 900 });
  const f = W.makeAdminDoc(out, 'multipage.docx');
  await W.openDocx(page, baseURL, f);
  const view = async () => { await page.locator('.tabs button:text-is("Xem"):visible').first().click(); };
  const btn = (t) => page.locator(`.ribbon button:has-text("${t}")`).first();

  /** vị trí từng dòng chữ thân bài: trang (ô giấy chứa tâm dòng) + tọa độ so với góc trang (px ở 100%) */
  const lines = (flat = false) => page.evaluate((flat) => {
    // flat: đo ở bố cục một cột cùng mức thu phóng (bỏ lưới tạm thời) – để so đúng vị trí, không lệch do làm tròn khi thu phóng
    const mpw = document.querySelector('.mp-wrap'); const was = mpw.classList.contains('on'); const sc = document.querySelector('.writer-scroll'); const st = sc.scrollTop;
    if (flat) mpw.classList.remove('on');
    const fl = document.querySelector('.body-flow'); const z = fl.getBoundingClientRect().width / fl.offsetWidth;
    const S = [...document.querySelectorAll('.body-sec > .sheet')].map((s) => s.getBoundingClientRect());
    const M = JSON.parse(fl.dataset.margins);
    const pageOf = (x, y) => S.findIndex((r) => x >= r.left - 0.5 && x <= r.right + 0.5 && y >= r.top - 0.5 && y <= r.bottom + 0.5);
    const out = []; const bad = [];
    const tw = document.createTreeWalker(document.querySelector('.body-ed'), NodeFilter.SHOW_TEXT);
    for (let n; (n = tw.nextNode());) {
      if (!n.data.trim() || n.parentElement.closest('.pg-gap, .pg-ovl, [contenteditable="false"]')) continue;
      const rg = document.createRange(); rg.selectNodeContents(n);
      for (const rc of rg.getClientRects()) {
        if (rc.width < 0.5 || rc.height < 0.5) continue;
        const k = pageOf(rc.left + rc.width / 2, rc.top + rc.height / 2);
        if (k < 0) { bad.push('ngoài trang: ' + n.data.slice(0, 20)); continue; }
        const y = (rc.top - S[k].top) / z, yb = (rc.bottom - S[k].top) / z;
        if (y < M.t[k] - 1.5 || yb > S[k].height / z - M.b[k] + 1.5) bad.push(`trang ${k + 1} lấn lề: ${n.data.slice(0, 20)}`);
        out.push([k, Math.round((rc.left - S[k].left) / z), Math.round(y), n.data.slice(0, 8)]);
      }
    }
    if (flat && was) { mpw.classList.add('on'); sc.scrollTop = st; }
    return { out, bad, n: S.length, grid: S.map((r) => [Math.round(r.left), Math.round(r.top)]) };
  }, flat);
  const same = (a, b, msg) => {
    expect.equal(a.out.length, b.out.length, `${msg}: số dòng`);
    const diff = a.out.map((x, i) => [x, b.out[i]]).filter(([x, y]) => x[0] !== y[0] || Math.abs(x[1] - y[1]) > 1 || Math.abs(x[2] - y[2]) > 1);
    expect.deepEqual(diff.slice(0, 5), [], `${msg}: dòng chữ cùng trang, cùng vị trí trên trang`);
  };

  step('Mặc định (100%, khung nhìn chưa đủ hai trang): một trang mỗi hàng, có thước');
  expect.equal(await page.locator('.mp-wrap.on').count(), 0, 'chưa xếp lưới');
  const one = await lines();
  expect.deepEqual(one.bad, [], 'chữ trong lề');
  expect.ok(one.n >= 3, `tài liệu nhiều trang (${one.n})`);
  expect.ok(await page.locator('.ruler').count() > 0, 'có thước');

  step('Xem › Nhiều trang: các trang xếp cạnh nhau vừa khung nhìn; mọi dòng chữ đúng trang, đúng chỗ như xem một trang');
  const gridOk = await page.evaluate(() => CSS.supports('column-wrap', 'wrap') && CSS.supports('column-height', '1px'));
  await view(); await btn('Nhiều trang').click(); await W.settle(page, 700);
  if (!gridOk) {
    // WebKit (bản macOS) chưa có column-wrap: giữ một cột thẳng hàng, chữ đúng chỗ như xem một trang
    expect.equal(await page.locator('.mp-wrap.on').count(), 0, 'WebKit: không xếp lưới khi trình duyệt chưa hỗ trợ');
    const one2 = await lines();
    expect.deepEqual(one2.bad, [], 'WebKit: chữ trong lề sau khi bấm Nhiều trang');
    return;
  }
  expect.equal(await page.locator('.mp-wrap.on').count(), 1, 'đã xếp lưới');
  let mp = await lines();
  expect.equal(mp.grid[0][1], mp.grid[1][1], 'trang 1 và 2 cùng hàng'); expect.ok(mp.grid[1][0] > mp.grid[0][0], 'trang 2 bên phải trang 1');
  expect.ok(mp.grid[2][1] > mp.grid[0][1] || mp.grid[2][0] > mp.grid[1][0], 'trang 3 xếp tiếp');
  const sc = await page.evaluate(() => { const s = document.querySelector('.writer-scroll'); const w = document.querySelector('.mp-wrap').getBoundingClientRect(); const r = s.getBoundingClientRect(); return { fit: w.left >= r.left && w.right <= r.right, rows: document.querySelectorAll('.body-sec > .sheet').length }; });
  expect.ok(sc.fit, 'lưới trang vừa bề ngang khung nhìn (không phải cuộn ngang)');
  expect.deepEqual(mp.bad, [], 'chữ trong lề');
  expect.equal(mp.n, one.n, 'số trang như khi xem một trang');
  same(mp, await lines(true), 'lưới nhiều trang so với một cột cùng mức thu phóng');
  // thước đặt trên trang có con trỏ (như Word): con trỏ ở trang 2 (cột phải) → thước nằm trên trang 2, số đo theo trang đó
  await W.caretAt(page, /^Nhiệm vụ 9:/, 'start');
  await page.waitForTimeout(200);
  const ru = await page.evaluate(() => {
    const S = [...document.querySelectorAll('.body-sec > .sheet')].map((s) => s.getBoundingClientRect());
    const sel = getSelection(); const rc = sel.getRangeAt(0).getBoundingClientRect(); const p = sel.anchorNode.parentElement.closest('p').getBoundingClientRect();
    const k = S.findIndex((r) => p.left >= r.left - 1 && p.left <= r.right && p.top >= r.top && p.top <= r.bottom);
    const ri = document.querySelector('.ruler-in').getBoundingClientRect(); const first = document.querySelector('.ruler .rm-first').getBoundingClientRect();
    const ti = parseFloat(getComputedStyle(sel.anchorNode.parentElement.closest('p')).textIndent) * (S[0].width / document.querySelector('.body-sec > .sheet').offsetWidth);
    return { k, dl: Math.round(ri.left - S[k].left), dr: Math.round(ri.right - S[k].right), first: Math.round(first.left + first.width / 2 - (p.left + ti)), rc: !!rc };
  });
  expect.ok(ru.k >= 1, `đoạn ở trang ${ru.k + 1}`);
  expect.ok(Math.abs(ru.dl) <= 2 && Math.abs(ru.dr) <= 2, `thước thẳng hàng với trang có con trỏ (lệch ${ru.dl}/${ru.dr} px)`);
  expect.ok(Math.abs(ru.first) <= 2, `dấu Thụt dòng đầu đúng chỗ (lệch ${ru.first} px)`);
  const ovOk = await page.evaluate(() => { const S = [...document.querySelectorAll('.body-sec > .sheet')].map((s) => s.getBoundingClientRect()); const O = [...document.querySelectorAll('.body-sec > .sheet-ov')].map((s) => s.getBoundingClientRect()); return O.every((o, k) => Math.abs(o.left - S[k].left) < 1 && Math.abs(o.top - S[k].top) < 1); });
  expect.ok(ovOk, 'đầu/chân trang nằm đúng trên trang của nó');

  step('Lưu DOCX khi đang xem nhiều trang: định dạng từng đoạn như tệp gốc (không lẫn khoảng trống chia trang)');
  const saved = await W.saveDocx(page, join(out, 'multipage-saved.docx'));
  const diffs = W.cmpPySig(W.pySig(f), W.pySig(saved));
  expect.deepEqual(diffs.slice(0, 5), [], 'tệp lưu giữ nguyên đoạn');

  step('Bấm vào đoạn ở trang 2 (cột phải): thanh trạng thái báo Trang 2');
  const p2 = await page.evaluate(() => { const S = [...document.querySelectorAll('.body-sec > .sheet')].map((s) => s.getBoundingClientRect()); const p = [...document.querySelectorAll('.body-ed > p')].find((x) => { const r = x.getBoundingClientRect(); return r.left > S[1].left && r.top > S[1].top + 120 && r.top < S[1].bottom - 120; }); return p ? (p.textContent || '').slice(0, 14) : null; });
  expect.ok(p2, 'có đoạn giữa trang 2');
  await W.caretAt(page, new RegExp('^' + p2.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')), 'end');
  await page.waitForFunction(() => /Trang 2 \//.test(document.querySelector('.statusbar, .status-bar, footer')?.textContent || document.body.textContent));
  expect.ok(/Trang 2 \//.test(await page.evaluate(() => [...document.querySelectorAll('span')].map((s) => s.textContent).find((t) => /^Trang \d+ \//.test(t || '')) || '')), 'Trang 2');

  step('Backspace ở đầu đoạn đầu trang 2 → gộp với đoạn cuối trang 1 (như Word); Ctrl+Z trả lại');
  const top2 = await page.evaluate(() => { const S = document.querySelectorAll('.body-sec > .sheet')[1].getBoundingClientRect(); const ps = [...document.querySelectorAll('.body-ed > p')].filter((x) => { const r = x.getClientRects()[0]; return r && r.left > S.left && r.top >= S.top && r.top < S.top + 140; }); return ps.length ? { t: ps[0].textContent.slice(0, 14), sp: ps[0].previousElementSibling?.classList.contains('pg-sp') || false } : null; });
  expect.ok(top2 && top2.sp, 'đoạn đầu trang 2 có khối đệm chia trang đứng trước');
  const nP = await page.$$eval('.body-ed > p', (e) => e.length);
  await W.caretAt(page, new RegExp('^' + top2.t.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')), 'start');
  await page.keyboard.press('Backspace'); await W.settle(page, 500);
  expect.equal(await page.$$eval('.body-ed > p', (e) => e.length), nP - 1, 'bớt một đoạn (đã gộp)');
  expect.ok(await page.evaluate((t) => [...document.querySelectorAll('.body-ed > p')].some((p) => p.textContent.includes(t) && !p.textContent.startsWith(t)), top2.t), 'chữ đầu trang 2 nối vào đoạn trước');
  await page.keyboard.press('ControlOrMeta+z'); await W.settle(page, 500);
  expect.equal(await page.$$eval('.body-ed > p', (e) => e.length), nP, 'Ctrl+Z tách lại');
  mp = await lines(); expect.deepEqual(mp.bad, [], 'chữ trong lề sau Hoàn tác');

  step('Gõ đoạn rất dài khi xem nhiều trang → thêm trang, mọi dòng trong lề; vị trí y hệt khi xem một trang');
  await W.caretAt(page, /^Nhiệm vụ 8:/, 'end');
  const pN = mp.n;
  await page.keyboard.insertText((' Nội dung bổ sung để kiểm tra xem nhiều trang khi soạn thảo văn bản dài.').repeat(70));
  await W.settle(page, 900);
  mp = await lines();
  expect.ok(mp.n >= pN + 2, `thêm trang (${pN} → ${mp.n})`);
  expect.deepEqual(mp.bad, [], 'chữ trong lề');
  same(mp, await lines(true), 'sau khi gõ: lưới so với một cột');

  step('Backspace ở đầu dòng ngay sau khoảng trống chia trang trong đoạn dài → xóa ký tự cuối dòng trên (không "nuốt" phím)');
  const g = await page.evaluate(() => {
    const gap = [...document.querySelectorAll('.body-ed > p span.pg-gap')][0]; if (!gap) return null;
    let t = gap.nextSibling; while (t && t.nodeType !== 3) t = t.nextSibling; if (!t) return null;
    const p = gap.closest('p'); const r = document.createRange(); r.setStart(p, 0); r.setEndBefore(gap);
    const before = r.toString();
    const s = getSelection(); const c = document.createRange(); c.setStart(t, 0); c.collapse(true); s.removeAllRanges(); s.addRange(c);
    return { len: p.textContent.length, last: before.slice(-1), before: before.length };
  });
  expect.ok(g, 'có khoảng trống chia trang trong đoạn');
  await page.keyboard.press('Backspace'); await W.settle(page, 700);
  const after = await page.evaluate(() => { const p = [...document.querySelectorAll('.body-ed > p')].find((x) => /^Nhiệm vụ 8:/.test(x.textContent)); return p.textContent.length; });
  expect.equal(after, g.len - 1, `xóa đúng một ký tự (“${g.last}”)`);
  mp = await lines(); expect.deepEqual(mp.bad, [], 'chữ trong lề');

  step('Xem › Một trang: mỗi hàng một trang, thước hiện lại; chữ trong lề, số trang như khi xem nhiều trang');
  const mpNow = mp;
  await view(); await btn('Một trang').click(); await W.settle(page, 700);
  expect.equal(await page.locator('.mp-wrap.on').count(), 0, 'bỏ lưới');
  const one2 = await lines();
  expect.deepEqual(one2.bad, [], 'chữ trong lề'); expect.equal(one2.n, mpNow.n, 'cùng số trang');
  expect.ok(await page.locator('.ruler').count() > 0, 'thước hiện lại');

  step('Thu nhỏ bằng thanh thu phóng (40%) → tự xếp nhiều trang mỗi hàng như Word');
  await page.locator('input[aria-label="Thu phóng"]').fill('40'); await W.settle(page, 700);
  const n40 = await page.evaluate(() => getComputedStyle(document.querySelector('.mp-wrap')).columnCount);
  expect.ok(+n40 >= 3, `40%: ${n40} trang mỗi hàng`);
  mp = await lines(); expect.deepEqual(mp.bad, [], 'chữ trong lề'); same(mp, await lines(true), '40%: lưới so với một cột');
};
