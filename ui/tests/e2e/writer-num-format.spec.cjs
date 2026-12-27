/* Góp ý 26/12/2026 (tệp BCĐXCT và các hồ sơ đã gửi): vị trí và định dạng số đề mục, số danh sách như Word.
   – số dài gần hết khoảng thụt treo: chữ không dính vào số (đo số không co cặp chữ);
   – w:suff space: sau số luôn có dấu cách dù đoạn đặt thụt treo riêng;
   – đậm, cỡ, màu của số theo dấu đoạn và cấp danh sách; chọn trọn đoạn rồi định dạng thì số đổi theo, lưu lại còn nguyên. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const f = join(out, 'num-format.docx');
  execFileSync('python3', ['-I', join(fixtures, 'make_num_format_docx.py'), f]);
  const read = () => page.evaluate(() => Object.fromEntries([...document.querySelectorAll('.doc-host:not([hidden]) .body-ed :is(h1,h2,p,li)')].map((e) => {
    const b = getComputedStyle(e, '::before'), c = getComputedStyle(e), g = document.createRange(), d = e.closest('.doc'), z = d.getBoundingClientRect().width / d.offsetWidth || 1;
    g.selectNodeContents(e); const x0 = e.getBoundingClientRect().left / z + parseFloat(c.paddingLeft) + parseFloat(c.textIndent);
    return [e.textContent.trim(), { gap: +(g.getClientRects()[0].left / z - x0).toFixed(1), w: b.fontWeight, pt: Math.round(parseFloat(b.fontSize) * 1.5) / 2, col: b.color, mrpr: e.dataset.mrpr ?? '' }];
  })));
  const chk = (r) => {
    expect.ok(Math.abs(r['Lựa chọn giải pháp'].gap - 48) < 1, 'IV.1. dài qua điểm dừng 1 cm, chữ ở 36 pt: ' + JSON.stringify(r['Lựa chọn giải pháp']));
    const s = r['Căn cứ lập tổng mức']; expect.ok(s.gap > 29 && s.gap < 33, '2.1. rồi một dấu cách: ' + JSON.stringify(s));
    const a = r['Mục đậm cả dấu đoạn']; expect.ok(+a.w >= 700 && a.pt === 16 && a.col === 'rgb(0, 0, 255)', 'số theo dấu đoạn: ' + JSON.stringify(a));
    const b = r['Mục chỉ đậm chữ']; expect.ok(+b.w < 600 && b.pt === 13, 'dấu đoạn không đậm thì số không đậm: ' + JSON.stringify(b));
    const c = r['Dấu gạch màu theo cấp']; expect.ok(c.pt === 18 && c.col === 'rgb(255, 0, 0)', 'dấu theo cấp và dấu đoạn: ' + JSON.stringify(c));
  };
  step('Mở tệp: vị trí và định dạng số');
  await W.openDocx(page, baseURL, f, /./); await page.waitForTimeout(800);
  chk(await read());
  step('Chọn trọn đoạn rồi bấm Đậm: số đậm theo; chọn một phần: số giữ nguyên');
  const sel = (t, part) => page.evaluate(([t, part]) => { const e = [...document.querySelectorAll('.doc-host:not([hidden]) .body-ed li')].find((x) => x.textContent.trim() === t); const w = document.createTreeWalker(e, NodeFilter.SHOW_TEXT); const n = w.nextNode(); const r = document.createRange(); r.setStart(n, 0); r.setEnd(n, part ? 3 : n.length); e.closest('.ed').focus(); const s = getSelection(); s.removeAllRanges(); s.addRange(r); }, [t, part]);
  await sel('Mục thường', true); await page.keyboard.press('Control+b'); await page.waitForTimeout(300);
  expect.ok(+(await read())['Mục thường'].w < 600, 'chọn một phần');
  await page.keyboard.press('Control+z'); await page.waitForTimeout(300);
  await sel('Mục thường'); await page.keyboard.press('Control+b'); await page.waitForTimeout(300);
  let m = (await read())['Mục thường']; expect.ok(+m.w >= 700 && /<w:b\/>/.test(m.mrpr), 'chọn trọn đoạn: ' + JSON.stringify(m));
  await page.keyboard.press('Control+z'); await page.waitForTimeout(300);
  m = (await read())['Mục thường']; expect.ok(+m.w < 600, 'Hoàn tác trả số về như cũ: ' + JSON.stringify(m));
  await sel('Mục thường'); await page.keyboard.press('Control+b'); await page.waitForTimeout(300);
  step('Lưu rồi mở lại');
  const g = join(out, 'num-format-luu.docx'); await W.saveDocx(page, g);
  await page.goto(baseURL); await W.openDocx(page, baseURL, g, /./); await page.waitForTimeout(800);
  const r = await read(); chk(r); expect.ok(+r['Mục thường'].w >= 700, 'số đậm còn nguyên sau khi lưu');
};
