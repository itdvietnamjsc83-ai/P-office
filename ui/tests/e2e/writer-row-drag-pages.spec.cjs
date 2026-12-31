/* Kéo đường kẻ hàng ở mọi loại hàng quanh chỗ sang trang (W179, 31/12/2026 20:35): "dòng mà vắt sang 2 trang là không thể co kéo được".
   Năm bảng tự dựng (tiêu đề lặp, chiều cao ít nhất, hàng dài hơn trang, ô gộp dọc, không ngắt và chính xác). Với TỪNG hàng: có tay nắm ở đúng đáy hàng, kéo
   giãn thì đường kẻ đi theo chuột ngay lúc kéo, thả ra đúng chỗ, hàng khác giữ nguyên chiều cao; kéo thu lại thì mọi thứ về như cũ. Rồi Hoàn tác, lưu, mở lại. */
const { execFileSync } = require('child_process');
const { join } = require('path');
const W = require('./lib/wedit.cjs');

module.exports = async ({ page, baseURL, expect, step, out }) => {
  const f = join(out, 'split-rows.docx');
  execFileSync('python3', ['-I', join(__dirname, '../fixtures/make_split_rows.py'), f]);
  await W.openDocx(page, baseURL, f, /Hết tài liệu thử/); await W.settle(page, 900);
  /** mọi hàng: trang đầu, trang cuối, chiều cao phần ở trang cuối (h), chiều cao đặt được (cả hàng nếu gọn một trang) */
  const read = () => page.evaluate(() => {
    const sh = [...document.querySelectorAll('.body-sec > .sheet')].map((s) => s.getBoundingClientRect()), z = sh[0].height / document.querySelector('.body-sec > .sheet').offsetHeight;
    const M = JSON.parse(document.querySelector('.body-flow').dataset.margins).t, hd = [...document.querySelectorAll('.pg-ovl > table.pg-hdr')].map((h) => h.getBoundingClientRect());
    const at = (y) => sh.findIndex((s) => y <= s.bottom);
    return [...document.querySelectorAll('.body-ed table')].map((t) => [...t.rows].filter((r) => !r.classList.contains('pg-gap')).map((r) => {
      const q = r.getBoundingClientRect(), a = at(q.top + 1), b = at(q.bottom - 1); let top = q.top;
      if (a !== b) { top = sh[b].top + M[b] * z; const h = hd.find((x) => x.top >= sh[b].top && x.bottom <= sh[b].bottom); if (h && t.rows[0].cells[0].dataset.hdr === '1') top = h.bottom; }
      return { whole: [...r.cells].every((c) => c.rowSpan > 1 || c.querySelector(':scope > [data-push]:first-child')), a, b, h: +((q.bottom - top) / z).toFixed(1), top: +((q.top - sh[a].top) / z).toFixed(1), st: r.style.height };
    }));
  });
  /** kéo đáy hàng r của bảng t một đoạn dy; trả về đường kẻ lúc còn giữ chuột lệch chuột bao nhiêu */
  const pull = async (t, r, dy) => {
    const c = await page.evaluate(([t, r]) => {
      const row = [...document.querySelectorAll('.body-ed table')][t], x = [...row.rows].filter((k) => !k.classList.contains('pg-gap'))[r], host = document.querySelector('.writer-scroll'), H = host.getBoundingClientRect();
      host.scrollTop += x.getBoundingClientRect().bottom - (H.top + H.height * 0.45); const q = x.getBoundingClientRect(), l = x.cells[x.cells.length - 1].getBoundingClientRect(); return { x: l.left + l.width / 2, y: q.bottom };
    }, [t, r]);
    await W.settle(page, 60); await page.mouse.move(c.x + 3, c.y - 9); await page.mouse.move(c.x, c.y - 7); await W.settle(page, 40);
    const has = await page.evaluate(([x, y]) => { const e = document.elementFromPoint(x, y); return e?.className ?? ''; }, [c.x, c.y - 0.5]);
    if (!/tt-rowresize/.test(has)) return { has };
    await page.mouse.move(c.x, c.y - 0.5); await page.mouse.down(); await page.mouse.move(c.x, c.y + dy / 2); await page.mouse.move(c.x, c.y - 0.5 + dy); await W.settle(page, 30);
    const live = await page.evaluate(([t, r]) => [...[...document.querySelectorAll('.body-ed table')][t].rows].filter((k) => !k.classList.contains('pg-gap'))[r].getBoundingClientRect().bottom, [t, r]);
    await page.mouse.up(); await W.settle(page, 330);
    return { has, live: +(live - c.y - dy).toFixed(1) };
  };
  const names = 'ABCDE', s0 = await read(), bad = []; let split = 0, last = 0, moved = 0;
  const only = process.env.ROWS ? process.env.ROWS.split(',') : null;
  for (let t = 0; t < s0.length; t++) {
    step(`Bảng ${names[t]}: kéo giãn rồi thu từng hàng (${s0[t].length} hàng, vắt trang: ${s0[t].map((x, i) => (x.a !== x.b ? i : '')).filter((x) => x !== '').join(', ')})`);
    for (let r = 0; r < s0[t].length; r++) {
      if (only && !only.includes(names[t] + r)) continue;
      const a = await read(), A = a[t][r], cut = A.a !== A.b, end = r + 1 < a[t].length && A.b !== a[t][r + 1].a;
      if (!only && !cut && !end && r % 4 !== 1 && names[t] !== 'E') continue; // hàng thường: thử một phần tư
      if (cut) split++; if (end) last++;
      const w = `${names[t]}${r}${cut ? ' (vắt trang)' : end ? ' (cuối trang)' : ''}`, p = await pull(t, r, 40);
      if (p.live === undefined) { bad.push(`${w}: không có tay nắm (${p.has})`); continue; }
      if (Math.abs(p.live) > 2) bad.push(`${w}: lúc kéo đường kẻ lệch chuột ${p.live}`);
      const b = await read(), B = b[t][r], z = 1, jump = B.a !== A.a || (cut && B.whole && !A.whole);
      if (jump) { moved++; if (B.h < A.h + 38) bad.push(`${w}: sang trang mà chỉ cao ${B.h}, cần ít nhất ${A.h + 40}`); }
      else if (Math.abs(B.h - A.h - 40 / z) > 2 && !(B.b !== A.b)) bad.push(`${w}: kéo 40 mà ${A.h} → ${B.h}`);
      b[t].forEach((x, i) => { const o = a[t][i]; if (i !== r && x.a === x.b && o.a === o.b && Math.abs(x.h - o.h) > 1.2) bad.push(`${w}: hàng ${i} đổi theo ${o.h} → ${x.h}`); if (i !== r && x.st !== o.st) bad.push(`${w}: hàng ${i} bị đặt chiều cao`); });
      // thu lại đúng số đã kéo (hàng đã sang trang trọn vẹn thì cao theo chữ: Hoàn tác)
      if (jump || B.b !== A.b) { await page.keyboard.press('Control+z'); await W.settle(page, 400); }
      else { const q = await pull(t, r, -40); if (q.live === undefined) bad.push(`${w}: không thu lại được (${q.has})`); }
      const c = await read();
      c.forEach((T, i) => T.forEach((x, j) => { const o = a[i][j]; if (x.a !== o.a || x.b !== o.b || Math.abs(x.h - o.h) > 1.6 || Math.abs(x.top - o.top) > 3) bad.push(`${w}: thu lại mà ${names[i]}${j} khác: ${JSON.stringify([o.a, o.b, o.h, o.top])} → ${JSON.stringify([x.a, x.b, x.h, x.top])}`); }));
      if (bad.length > 25) break;
    }
  }
  console.log(`      vắt trang ${split}, cuối trang ${last}, chuyển trang ${moved}`);
  expect.ok(!bad.length, '\n' + bad.join('\n'));
};
