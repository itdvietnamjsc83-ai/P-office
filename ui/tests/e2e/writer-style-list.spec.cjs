/* Góp ý 18/12/2026 (8 tập thiết kế): mục lục phải có số như Word; đề mục không bị thụt lung tung.
   Tệp dùng kiểu riêng NTTH1/NTTH2 gắn danh sách nhiều cấp qua w:lvl/w:pStyle, NTTH2 chỉ ghi ilvl; kiểu gạch đầu dòng có thụt
   riêng; mục lục \o "1-2" và danh mục hình \t "Hinh,1" (make_style_list_docx.py). */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const f = join(out, 'style-list.docx');
  execFileSync('python3', ['-I', join(fixtures, 'make_style_list_docx.py'), f]);
  await page.goto(baseURL);
  const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]);
  await ch.setFiles(f);
  await page.waitForSelector('.doc-host:not([hidden]) .body-ed [data-ps]');
  await page.waitForTimeout(800);
  const H = '.doc-host:not([hidden])';
  step('Đề mục kiểu NTTH1/NTTH2 đánh số 1., 1.1., 1.2., 2., 2.1. – sát lề trái');
  const heads = await page.$$eval(`${H} .body-ed [data-ps^="NTTH"]`, (els) => els.map((e) => {
    const ed = e.closest('.body-ed').getBoundingClientRect(), r = e.getBoundingClientRect(), cs = getComputedStyle(e);
    return { sn: e.dataset.sn || e.dataset.hn || '', t: e.textContent.trim(), dx: Math.round(r.left - ed.left), ti: parseFloat(cs.textIndent) || 0, pl: parseFloat(cs.paddingLeft) || 0 };
  }));
  expect.deepEqual(heads.map((h) => h.sn.trim()), ['1.', '1.1.', '1.2.', '2.', '2.1.'], JSON.stringify(heads));
  expect.ok(heads.every((h) => Math.abs(h.dx + h.ti + h.pl - heads[0].dx) <= 1), 'đề mục bị thụt: ' + JSON.stringify(heads));
  step('Gạch đầu dòng theo thụt của kiểu (1 cm, treo 0,5 cm) – không theo thụt của cấp danh sách (1,27 cm)');
  const g = await page.$eval(`${H} .body-ed [data-ps="Gach"]`, (e) => {
    const host = e.closest('li') ?? e; const cs = getComputedStyle(host);
    const ed = e.closest('.body-ed').getBoundingClientRect();
    const r = document.createRange(); r.selectNodeContents(e); const tr = r.getClientRects()[0];
    return { text: Math.round(tr.left - ed.left) };
  });
  expect.ok(Math.abs(g.text - 37.8) <= 3, 'chữ gạch đầu dòng ở ' + g.text + ' px (mong 37,8 = 1 cm)');
  step('Mục lục có số đề mục; danh mục hình chỉ gồm đoạn kiểu Hinh');
  const tocs = await page.$$eval(`${H} .body-ed .toc`, (ts) => ts.map((t) => [...t.querySelectorAll('.toc-row')].map((r) => r.textContent.replace(/\s+/g, ' ').trim())));
  expect.equal(tocs.length, 2, 'hai mục lục');
  expect.ok(/^1\.\s*Tổng quan/.test(tocs[0][0]) && /^1\.1\.\s*Mục tiêu/.test(tocs[0][1]) && /^2\.1\.\s*Kiến trúc/.test(tocs[0][4]), 'mục lục: ' + tocs[0].join(' | '));
  expect.equal(tocs[1].length, 2, 'danh mục hình: ' + tocs[1].join(' | '));
  expect.ok(/^Hình 1\. Sơ đồ/.test(tocs[1][0]) && /^Hình 2\./.test(tocs[1][1]), 'danh mục hình: ' + tocs[1].join(' | '));
  step('Ngăn Dẫn hướng hiện số như trong trang');
  const nav = await page.$$eval(`${H} .nav-list button`, (b) => b.map((x) => x.textContent.replace(/\s+/g, ' ').trim()));
  if (nav.length) expect.ok(nav.some((t) => /^1\.1\.\s*Mục tiêu/.test(t)), 'dẫn hướng: ' + nav.join(' | '));
};
