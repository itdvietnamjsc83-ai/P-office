/* Dòng vừa khít như Word (24/12/2026): đoạn không căn đều giữ chữ cuối khi tổng bề rộng ≤ bề rộng dòng, thiếu 1–2 twip (≤ 0,1 px) là xuống dòng; tên hình
   đánh số có tab căn giữa cả dòng; dấu cách liền nhau, dấu trang; khổ giấy đúng twip; hàng có chiều cao tối thiểu ngắt qua trang.
   Lưu rồi mở lại phải ra đúng như trước khi lưu. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  step('Tính bề rộng dòng dư / thiếu 1–2 twip (lề trang lưu theo 0,01 mm nên không thử sát hơn nửa twip)');
  await page.goto(baseURL);
  const cases = [];
  for (const [t, last] of [['Phần mềm quản lý văn bản và điều hành', 'điều hành'], ['Hệ thống thông tin quản lý dự án đầu tư xây dựng', 'dựng'], ['Thời gian bảo hành thiết bị, 36 tháng', 'tháng']]) {
    const last1 = last.split(' ').pop();
    const px = await page.evaluate((s) => { const c = document.createElement('canvas').getContext('2d'); c.font = '1000px "Times New Roman"'; c.fontKerning = 'none'; return c.measureText(s).width * 13 / 1000 / 0.75; }, t);
    const tw = px * 15;
    for (const jc of ['left', 'center', 'right']) for (const keep of [true, false]) cases.push({ t: t + ' nằm ở dòng dưới', w: keep ? Math.ceil(tw + 0.5) : Math.floor(tw - 0.5), jc, keep, last: last1 });
  }
  const f = join(out, 'line-fit.docx');
  execFileSync('python3', ['-I', join(fixtures, 'make_line_fit.py'), f, JSON.stringify(cases.map((c) => [c.t, c.w, c.jc]))]);
  const read = () => page.evaluate((lasts) => {
    const H = document.querySelector('.doc-host:not([hidden])'), r = document.createRange();
    const at = (p, re) => { const tw = document.createTreeWalker(p, NodeFilter.SHOW_TEXT); for (let n = tw.nextNode(); n; n = tw.nextNode()) { const m = re.exec(n.data); if (m) { r.setStart(n, m.index); r.setEnd(n, m.index + m[0].length); const b = r.getBoundingClientRect(); return { x: b.left, r: b.right, y: b.top, b: b.bottom }; } } return null; };
    const fit = [...H.querySelectorAll('.body-ed p')].filter((p) => /nằm ở dòng dưới/.test(p.textContent)).map((p, i) => Math.abs(at(p, new RegExp(lasts[i % lasts.length] + '(?=\\s|$)')).y - at(p, /\S/).y) < 4);
    const find = (re) => [...H.querySelectorAll('.body-ed p')].find((p) => re.test(p.textContent));
    const sh = H.querySelector('.body-sec .sheet').getBoundingClientRect(), hk = find(/hacker/);
    const cap = find(/Sơ đồ kết nối/), a = at(cap, /Sơ/), z = at(cap, /nối/), cb = cap.getBoundingClientRect();
    const sheets = [...H.querySelectorAll('.sheet-ov')].map((s) => s.getBoundingClientRect()), pg = (y) => sheets.findIndex((s) => y >= s.top && y <= s.bottom);
    const rows = [...H.querySelectorAll('.body-ed tr')].filter((t) => /STT\d/.test(t.textContent)).map((t) => [...t.querySelectorAll('td')[1].querySelectorAll('p')].filter((p) => /dòng \d/.test(p.textContent)).map((p) => { const q = at(p, /Hàng/); return [pg(q.y), +(q.y - sheets[pg(q.y)].top).toFixed(1)]; }));
    return { fit, sheet: [sh.width, sh.height], hacker: hk.textContent.replace(/\u200b/g, ''), gap: at(hk, /hacker/).x - at(hk, /những/).r, capL: a.x - cb.left, capR: cb.right - z.r, word: Math.abs(at(find(/liền/), /liền/).y - at(find(/liền/), /mạch/).y), empty: [...H.querySelectorAll('.body-ed p')].find((p) => p.querySelector('.bm') && !p.textContent.replace(/\u200b/g, '').trim()).getBoundingClientRect().height, rows, pages: sheets.length };
  }, cases.map((c) => c.last));
  await W.openDocx(page, baseURL, f, /Phần mềm/); await W.settle(page, 1200);
  const g = await read();
  step('Chữ cuối dòng ở lại khi vừa khít, xuống dòng khi thiếu 1–2 twip (đoạn và ô bảng; trái, giữa, phải)');
  expect.equal(g.fit.length, 36);
  g.fit.forEach((k, i) => { const c = cases[i % 18]; expect.equal(k, c.keep, `${i < 18 ? 'đoạn' : 'ô bảng'} ${c.jc} "${c.last}" ${c.w} twip`); });
  step('Khổ giấy 11907 × 16839 twip; dấu cách liền nhau hiện đủ; đoạn chỉ có dấu trang cao một dòng');
  expect.ok(Math.abs(g.sheet[0] - 11907 / 15) < 0.1, `rộng ${g.sheet[0]}`);
  const sp = await page.evaluate(() => { const c = document.createElement('canvas').getContext('2d'); c.font = '1000px "Times New Roman"'; return c.measureText(' ').width * 13 / 750; });
  expect.ok(Math.abs(g.gap - 3 * sp) < 0.4, `ba dấu cách: ${g.gap} so với ${3 * sp}`);
  expect.ok(g.word < 1, 'dấu trang không cắt chữ'); expect.ok(g.empty > 15, `đoạn trống ${g.empty}`);
  step('Tên hình đánh số có tab: cả dòng "Hình 8:" + tab + chữ nằm giữa');
  expect.ok(g.capL > g.capR + 40, 'chữ lệch phải vì có số và tab ở trước');
  const nw = await page.evaluate(() => { const c = document.createElement('canvas').getContext('2d'); c.font = '1000px "Times New Roman"'; c.fontKerning = 'none'; return c.measureText('Hình 8:').width * 13 / 750; });
  const tab = Math.ceil(nw / 48) * 48; // điểm dừng mặc định 720 twip kế tiếp sau số
  expect.ok(Math.abs(g.capL - tab - g.capR) < 1.5, `trái ${g.capL} − ${tab} = phải ${g.capR}`);
  step('Hàng ngắt qua trang: mọi dòng còn đủ, đúng thứ tự, không chồng nhau');
  expect.equal(g.rows.length, 24);
  for (const [i, r] of g.rows.entries()) { expect.equal(r.length, 4); for (let k = 1; k < 4; k++) expect.ok(r[k][0] > r[k - 1][0] || r[k][1] > r[k - 1][1] + 12, `hàng ${i + 1} dòng ${k + 1}: ${JSON.stringify(r)}`); }
  step('Sửa một chữ, lưu, mở lại: bố cục giống hệt');
  await W.caretAt(page, /những/, 'end'); await page.keyboard.type(' x'); await W.settle(page, 600);
  const b = await read(); const f2 = join(out, 'line-fit-2.docx'); await W.saveDocx(page, f2);
  await W.openDocx(page, baseURL, f2, /Phần mềm/); await W.settle(page, 1200);
  const c = await read();
  expect.equal(c.hacker.replace(/\u00a0/g, ' '), b.hacker.replace(/\u00a0/g, ' ')); expect.deepEqual(c.fit, b.fit); expect.equal(c.pages, b.pages); expect.deepEqual(c.sheet, b.sheet);
  c.rows.forEach((r, i) => r.forEach((q, k) => { expect.equal(q[0], b.rows[i][k][0]); expect.ok(Math.abs(q[1] - b.rows[i][k][1]) < 0.6, `hàng ${i + 1} dòng ${k + 1}: ${q} / ${b.rows[i][k]}`); }));
  expect.ok(Math.abs(c.capL - b.capL) < 0.6 && Math.abs(c.empty - b.empty) < 0.6);
};
