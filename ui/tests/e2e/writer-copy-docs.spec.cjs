/* Chép một phần tài liệu sang tài liệu khác đang mở cùng cửa sổ rồi lưu, mở lại: ảnh đúng ảnh nguồn, kiểu trùng tên theo tài liệu đích,
   kiểu chỉ nguồn có thì mang theo, hai kiểu đánh số vẫn chung một danh sách, bảng không viền vẫn không viền; hai tài liệu mở cùng lúc
   không dính kiểu của nhau. */
const { execFileSync } = require('node:child_process');
const { join } = require('node:path');
const { tmpdir } = require('node:os');
const W = require('./lib/wedit.cjs');
const H = '.doc-host:not([hidden])';
module.exports = async ({ page, baseURL, expect, step }) => {
  const a = join(tmpdir(), 'po-nguon.docx'), b = join(tmpdir(), 'po-dich.docx'), out = join(tmpdir(), 'po-dich-luu.docx');
  execFileSync('python3', [join(__dirname, '..', 'fixtures', 'make_copy_pair.py'), a, b]);
  await page.context().grantPermissions(['clipboard-read', 'clipboard-write'], { origin: new URL(baseURL).origin }).catch(() => 0);
  const look = () => page.evaluate((H) => {
    const ed = document.querySelector(H + ' .body-ed'), px = (e) => Math.round(parseFloat(getComputedStyle(e).fontSize) * 7.5) / 10;
    const c = document.createElement('canvas').getContext('2d');
    return {
      ps: [...ed.querySelectorAll('p')].filter((p) => !p.closest('td')).map((p) => `${p.dataset.sn ? p.dataset.sn + ' ' : ''}${p.textContent.replace(/\u200b/g, '')}|${px(p)}`).filter((x) => x[0] !== '|'),
      imgs: [...ed.querySelectorAll('img')].map((i) => { c.drawImage(i, 0, 0, 1, 1); return [...c.getImageData(0, 0, 1, 1).data].slice(0, 3).join() + '/' + i.offsetWidth; }),
      cell: [...ed.querySelectorAll('td')].map((t) => getComputedStyle(t).borderTopWidth + ' ' + t.textContent.trim()),
    };
  }, H);
  step('Mở hai tệp cùng lúc: kiểu "Chung" của mỗi tệp giữ cỡ chữ riêng');
  await W.openDocx(page, baseURL, a, /Nguồn đầu/); await W.settle(page);
  const src = await look();
  await page.evaluate((H) => { const ed = document.querySelector(H + ' .body-ed'), r = document.createRange(); const k = [...ed.children].find((x) => /Mục lớn/.test(x.textContent)); r.setStart(k, 0); const l = [...ed.children].find((x) => /Nguồn cuối/.test(x.textContent)); r.setEnd(l, l.childNodes.length); const s = getSelection(); ed.focus(); s.removeAllRanges(); s.addRange(r); }, H);
  await page.keyboard.press('ControlOrMeta+c');
  await page.locator('.doc-tabs > *').filter({ hasText: 'Trang chủ' }).first().click();
  const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]); await ch.setFiles(b);
  await page.waitForFunction((H) => /Đích đầu/.test(document.querySelector(H + ' .body-ed')?.textContent ?? ''), H); await W.settle(page);
  expect.ok((await look()).ps.includes('Đích kiểu chung|12'), 'không dính cỡ 16 của tệp kia');

  step('Dán vào tệp thứ hai rồi lưu, mở lại');
  await page.evaluate((H) => { const ed = document.querySelector(H + ' .body-ed'), p = [...ed.children].find((x) => /Đích đầu/.test(x.textContent)), r = document.createRange(); r.selectNodeContents(p); r.collapse(false); const s = getSelection(); ed.focus(); s.removeAllRanges(); s.addRange(r); }, H);
  await page.keyboard.press('Enter'); await page.keyboard.press('ControlOrMeta+v'); await W.settle(page, 600);
  const v = await look();
  expect.deepEqual(v.ps.slice(0, 6), ['Đích đầu|13', '1. Mục lớn|13', '1.1. Mục nhỏ|13', 'Nguồn kiểu chung|12', 'Đoạn kiểu riêng|20', 'Nguồn cuối|13'], 'nội dung, số, kiểu sau khi dán');
  expect.deepEqual(v.imgs, [src.imgs[0], '0,0,255/76'], 'ảnh nguồn đứng trước ảnh đích');
  expect.ok(v.cell.every((x) => x.startsWith('0px')), 'bảng không viền');
  await W.saveDocx(page, out);
  await W.openDocx(page, baseURL, out, /Đích đầu/); await W.settle(page);
  expect.deepEqual(await look(), v, 'mở lại giống lúc trước khi lưu');
};
