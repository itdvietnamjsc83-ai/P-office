/* Góp ý 17/12/2026 (W26): "khi tôi chọn toàn bộ tài liệu để chuyển sang font chữ mới thì xử lý chậm mất 5 giây mới xử lý xong.
   trên word rất nhanh". Tệp 44 trang nhiều run + bảng dài: Ctrl+A rồi đổi phông, cỡ chữ, Đậm, Nghiêng, màu chữ, tô sáng –
   mỗi lệnh xong dưới 2 giây (trước đây 10–23 giây), đúng định dạng trên mọi chữ, vùng chọn giữ nguyên, Hoàn tác từng lệnh về
   đúng trạng thái trước; bôi đen một phần đoạn (giữa một run, qua nhiều run, qua ô bảng) chỉ đổi đúng phần đó;
   Đậm bật/tắt như Word (chưa đậm hết → đậm cả vùng, đậm hết → bỏ đậm); hộp văn bản không bị đổi khi chọn cả thân bài;
   lưu → python-docx đọc đúng phông, cỡ chữ. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
const W = require('./lib/wedit.cjs');

/** định dạng hiển thị của từng nút chữ trong thân bài (không tính chữ trong hình/hộp văn bản) */
const RUNS = () => {
  const ed = document.querySelector('.body-ed'); const out = [];
  const tw = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT);
  for (let n; (n = tw.nextNode());) {
    if (!n.data || n.parentElement.closest('.pg-gap, .wsh') || (!n.data.trim() && !/^(P|H\d|SPAN|B|I|U|STRONG|EM|A|FONT|MARK|S|SUB|SUP)$/.test(n.parentElement.tagName))) continue;
    const s = getComputedStyle(n.parentElement);
    out.push([n.data, s.fontFamily.split(',')[0].replace(/["']/g, ''), s.fontSize, +s.fontWeight >= 600 ? 'b' : '', s.fontStyle === 'italic' ? 'i' : '', s.color, s.backgroundColor]);
  }
  return out;
};
/** định dạng theo từng ký tự có nghĩa (khoảng trắng tách/gộp nút chữ khác nhau giữa các lần → không so) */
const sig = (rs) => JSON.stringify(rs.filter((r) => r[0].trim()).flatMap((r) => [...r[0]].filter((ch) => ch.trim()).map(() => [r[1], r[2], r[3], r[4], r[5], r[6]].join('|'))));
const textOf = (rs) => rs.map((r) => r[0]).join('').replace(/\s+/g, ' ');

module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const f = join(out, 'heavy.docx');
  execFileSync('python3', ['-I', join(fixtures, 'make_heavy_docx.py'), f]);
  const errs = []; page.on('pageerror', (e) => errs.push(String(e)));
  await W.openDocx(page, baseURL, f, /Ý kiến thẩm định/);
  const r0 = await page.evaluate(RUNS);
  const t0 = textOf(r0);
  expect.ok(r0.length > 1500 && (await page.evaluate(() => document.querySelectorAll('.sheet-ov').length)) >= 30, `tệp dài nhiều run (${r0.length} run)`);
  const idle = () => page.evaluate(() => new Promise((r) => { let n = 0; const t = () => { const a = performance.now(); setTimeout(() => { if (performance.now() - a < 60) { if (++n > 6) r(); else t(); } else { n = 0; t(); } }, 50); }; t(); }));
  const timed = async (act) => { const a = Date.now(); await act(); await idle(); return Date.now() - a - 350; };
  await page.click('.body-ed p'); await page.keyboard.press('ControlOrMeta+a'); await W.settle(page);
  const selLen = await page.evaluate(() => window.getSelection().toString().length);

  const states = [r0];
  for (const [name, act, test] of [
    ['Phông chữ Arial', () => page.selectOption('select[aria-label="Phông chữ"]', 'Arial'), (r) => r[1] === 'Arial'],
    ['Cỡ chữ 14', () => page.selectOption('select[aria-label="Cỡ chữ"]', '14'), (r) => Math.abs(parseFloat(r[2]) - 18.67) < 0.1],
    ['Đậm (Ctrl+B) khi đang có chỗ đậm chỗ thường → đậm hết', () => page.keyboard.press('ControlOrMeta+b'), (r) => r[3] === 'b'],
    ['Đậm lần nữa → bỏ đậm hết', () => page.keyboard.press('ControlOrMeta+b'), (r) => r[3] === ''],
    ['Nghiêng (Ctrl+I)', () => page.keyboard.press('ControlOrMeta+i'), (r) => r[4] === 'i'],
  ]) {
    step(`Ctrl+A cả tài liệu → ${name}: xong dưới 2 giây, mọi chữ đúng định dạng, vùng chọn giữ nguyên`);
    const ms = await timed(act);
    const rs = await page.evaluate(RUNS);
    const bad = rs.filter((r) => r[0].trim() && !test(r));
    expect.equal(bad.length, 0, `${name}: ${bad.length} run sai, vd ${JSON.stringify(bad.slice(0, 2))}`);
    expect.equal(textOf(rs), t0, 'chữ không đổi');
    expect.ok(ms < 2000, `${name}: ${ms} ms`);
    // WebKit đếm dòng trắng giữa khối trong toString() khác Chromium sau khi tách span → so phạm vi: vẫn phủ từ khối đầu tới khối cuối
    const cover = await page.evaluate(() => {
      const s = window.getSelection(); const ed = document.querySelector('.doc-host:not([hidden]) .body-ed');
      const bl = ed ? [...ed.querySelectorAll('p, h1, h2, h3, h4, li, td')].filter((e) => e.textContent.trim()) : [];
      return { len: s.toString().length, first: !!bl[0] && s.containsNode(bl[0], true), last: !!bl.length && s.containsNode(bl[bl.length - 1], true) };
    });
    expect.ok(cover.first && cover.last && Math.abs(cover.len - selLen) <= selLen * 0.001, `vẫn chọn cả tài liệu: ${JSON.stringify(cover)} / ${selLen}`);
    step(`  ${name}: ${ms} ms`);
    states.push(rs);
  }

  step('Hoàn tác từng lệnh (Ctrl+Z) → đúng định dạng trước lệnh đó, về tới tệp gốc; Làm lại (Ctrl+Y) → lại như sau lệnh');
  for (let k = states.length - 2; k >= 0; k--) {
    await page.keyboard.press('ControlOrMeta+z'); await idle();
    expect.equal(sig(await page.evaluate(RUNS)), sig(states[k]), `Hoàn tác về bước ${k}`);
  }
  await page.keyboard.press('ControlOrMeta+y'); await idle();
  expect.equal(sig(await page.evaluate(RUNS)), sig(states[1]), 'Làm lại: phông Arial');
  await page.keyboard.press('ControlOrMeta+z'); await idle();

  step('Bôi đen giữa một run, qua nhiều run trong đoạn, và qua hai ô bảng → màu đỏ, tô sáng vàng chỉ đổi đúng phần chọn; vùng chọn giữ nguyên');
  const pick = (spec) => page.evaluate((spec) => {
    const ed = document.querySelector('.body-ed');
    const texts = []; const tw = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT); for (let n; (n = tw.nextNode());) if (n.data.trim() && !n.parentElement.closest('.pg-gap, .wsh')) texts.push(n);
    const a = texts[spec.a], b = texts[spec.b];
    const r = document.createRange(); r.setStart(a, spec.ao); r.setEnd(b, spec.bo);
    const s = window.getSelection(); s.removeAllRanges(); s.addRange(r);
    return s.toString();
  }, spec);
  const cases = [
    { name: 'giữa một run', a: 5, ao: 2, b: 5, bo: 6 },
    { name: 'qua nhiều run', a: 7, ao: 3, b: 11, bo: 2 },
    { name: 'qua hai ô bảng', a: r0.findIndex((r) => /Ý kiến thẩm định/.test(r[0])) + 6, ao: 1, b: r0.findIndex((r) => /Ý kiến thẩm định/.test(r[0])) + 14, bo: 3 },
  ];
  /** màu chữ / nền của từng ký tự (cùng thứ tự với chữ của tài liệu) */
  const perChar = (rs, k) => rs.flatMap((r) => [...r[0]].map((ch) => [ch, r[k]]));
  for (const c of cases) {
    for (const [what, k, btn] of [['màu chữ', 5, 'Màu chữ'], ['tô sáng', 6, 'Tô sáng']]) {
      const before = await page.evaluate(RUNS);
      const picked = await pick(c);
      const ms = await timed(() => page.locator(`.ribbon button[title="${btn}"]`).first().click());
      const after = await page.evaluate(RUNS);
      expect.equal(textOf(after), t0, 'chữ không đổi');
      expect.equal(await page.evaluate(() => window.getSelection().toString()), picked, `${c.name}, ${what}: vùng chọn giữ nguyên`);
      const b0 = perChar(before, k), b1 = perChar(after, k);
      const changed = b1.map(([ch, v], i) => (v !== b0[i][1] ? ch : '')).join('');
      expect.equal(changed.replace(/\s+/g, ''), picked.replace(/\s+/g, ''), `${c.name}, ${what}: chỉ phần chọn đổi (${ms} ms)`);
      await page.keyboard.press('ControlOrMeta+z'); await idle();
      expect.equal(sig(await page.evaluate(RUNS)), sig(before), `${c.name}, ${what}: Hoàn tác`);
    }
  }

  step('Lưu (Ctrl+S) sau khi đổi phông Times New Roman → Arial cả tài liệu: python-docx đọc mọi run là Arial');
  await page.click('.body-ed p'); await page.keyboard.press('ControlOrMeta+a');
  await page.selectOption('select[aria-label="Phông chữ"]', 'Arial'); await idle();
  const saved = await W.saveDocx(page, join(out, 'heavy-arial.docx'));
  const py = W.pySig(saved);
  const runs = py.paras.flatMap((p) => p.runs); // gồm cả đoạn trong ô bảng
  const notArial = runs.filter((r) => r[0].trim() && r[5] !== 'Arial');
  expect.equal(notArial.length, 0, `run không phải Arial: ${JSON.stringify(notArial.slice(0, 3))}`);

  step('Tệp có hộp văn bản: Ctrl+A ở thân bài rồi đổi phông → chữ thân bài đổi, chữ trong hộp văn bản giữ nguyên (như Word)');
  const sh = join(out, 'shapes-font.docx');
  execFileSync('python3', [join(fixtures, 'make_shapes_docx.py'), sh]);
  await W.openDocx(page, baseURL, sh, /QUYẾT ĐỊNH/);
  const tbFont = () => page.evaluate(() => getComputedStyle(Array.from(document.querySelectorAll('.body-ed .wsh-tx span, .body-ed .wsh-tx b')).find((x) => /Mẫu số/.test(x.textContent))).fontFamily);
  const tb0 = await tbFont();
  await W.caretAt(page, /^Căn cứ Luật/, 'start'); await page.keyboard.press('ControlOrMeta+a');
  expect.ok((await page.evaluate(() => window.getSelection().toString().length)) > 300, 'Ctrl+A chọn cả thân bài');
  await page.selectOption('select[aria-label="Phông chữ"]', 'Arial'); await idle();
  expect.equal(await tbFont(), tb0, 'hộp văn bản giữ phông');
  expect.ok((await page.evaluate(RUNS)).every((r) => r[1] === 'Arial'), 'thân bài (cả trong bảng) đổi sang Arial');
  expect.equal(errs.length, 0, `lỗi trang: ${errs.slice(0, 3).join(' | ')}`);
};
