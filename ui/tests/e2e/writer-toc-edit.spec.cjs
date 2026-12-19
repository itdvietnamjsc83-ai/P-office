/* Góp ý 10:39 19/12/2026: cho bỏ 1 hoặc vài dòng trong mục lục, chỉ chỉnh được sau khi chuột phải › Sửa mục lục (tránh sửa nhầm).
   Dòng đã bỏ giữ qua mỗi lần mục lục tự cập nhật, lưu DOCX rồi mở lại vẫn giữ (w:docVar POfficeTocSkip). */
const { execFileSync } = require('child_process');
const { join } = require('path');
const W = require('./lib/wedit.cjs');

const PY = `
import sys
from docx import Document
d = Document()
d.add_paragraph('Mở đầu tài liệu')
for t, l in [('Một', 1), ('Một chấm một', 2), ('Một chấm hai', 2), ('Hai', 1), ('Hai chấm một', 2), ('Ba', 1)]:
    d.add_heading(t, l)
    d.add_paragraph('Nội dung của ' + t)
d.save(sys.argv[1])
`;

module.exports = async ({ page, baseURL, expect, step, out }) => {
  const f = join(out, 'toc-edit.docx');
  execFileSync('python3', ['-I', '-c', PY, f]);
  await W.openDocx(page, baseURL, f, /Mở đầu tài liệu/);
  const H = '.doc-host:not([hidden])';
  const rowsText = () => page.$$eval(`${H} .toc .toc-row`, (r) => r.map((x) => x.querySelector('.toc-t').textContent.trim() + (x.classList.contains('off') ? '~' : '')));

  step('Chèn mục lục 2 cấp ở đầu tài liệu');
  await page.evaluate(() => { const ed = document.querySelector('.doc-host:not([hidden]) .body-ed'); const r = document.createRange(); r.setStart(ed.firstElementChild, 0); r.collapse(true); getSelection().removeAllRanges(); getSelection().addRange(r); ed.focus(); });
  await page.click(`${H} nav.tabs button.tab:text-is("Tham chiếu")`);
  await page.click(`${H} .ribbon .rb-split:has(.rb-label:text-is("Mục lục")) .rb-caret`);
  await page.click('.pop-menu button:has-text("2 cấp")');
  await W.settle(page, 600);
  expect.equal((await rowsText()).length, 6, 'mục lục 6 dòng: ' + (await rowsText()).join(' | '));

  step('Chưa vào Sửa mục lục: bấm vào dòng không bỏ được dòng nào');
  await page.click(`${H} .toc .toc-row:has-text("Một chấm hai")`);
  await W.settle(page);
  expect.equal((await rowsText()).length, 6, 'vẫn 6 dòng');

  step('Chuột phải › Sửa mục lục → bấm bỏ "Một chấm hai", Shift+bấm bỏ "Hai" … "Hai chấm một"');
  await page.click(`${H} .toc .toc-row:has-text("Một chấm một")`, { button: 'right' });
  await page.click('.pop-menu button:has-text("Sửa mục lục")');
  await W.settle(page);
  expect.ok(await page.$(`${H} .toc[data-tedit] .toc-bar`), 'có thanh Sửa mục lục');
  await page.click(`${H} .toc .toc-row:has-text("Một chấm hai")`);
  await page.click(`${H} .toc .toc-row:has-text("Hai") >> nth=1`); // "Hai" (sau "Một chấm hai")
  await page.click(`${H} .toc .toc-row:has-text("Hai chấm một")`, { modifiers: ['Shift'] });
  await W.settle(page);
  expect.equal((await rowsText()).join(' | '), 'Một | Một chấm một | Một chấm hai~ | Hai~ | Hai chấm một~ | Ba', 'đánh dấu bỏ');

  step('Bấm lại một dòng đã bỏ → khôi phục; chuột phải trên dòng → Bỏ dòng này');
  await page.click(`${H} .toc .toc-row:has-text("Hai chấm một")`);
  await page.click(`${H} .toc .toc-row:has-text("Ba")`, { button: 'right' });
  await page.click('.pop-menu button:has-text("Bỏ dòng này khỏi mục lục")');
  await W.settle(page);
  expect.equal((await rowsText()).join(' | '), 'Một | Một chấm một | Một chấm hai~ | Hai~ | Hai chấm một | Ba~', 'sau khôi phục/bỏ');

  step('Bấm ra ngoài → thoát chế độ sửa, dòng đã bỏ ẩn hẳn');
  await page.click(`${H} .body-ed p:has-text("Nội dung của Hai")`);
  await W.settle(page, 500);
  expect.ok(!(await page.$(`${H} .toc[data-tedit]`)), 'đã thoát');
  expect.equal((await rowsText()).join(' | '), 'Một | Một chấm một | Hai chấm một', 'mục lục còn 3 dòng');

  step('Sửa đề mục khác → mục lục tự cập nhật vẫn giữ dòng đã bỏ');
  await page.keyboard.press('End');
  await page.keyboard.type(' thêm');
  await page.evaluate(() => { const h = [...document.querySelectorAll('.doc-host:not([hidden]) .body-ed h1')].find((x) => x.textContent === 'Một'); h.textContent = 'Một mới'; h.dispatchEvent(new Event('input', { bubbles: true })); });
  await W.settle(page, 700);
  expect.equal((await rowsText()).join(' | '), 'Một mới | Một chấm một | Hai chấm một', 'vẫn bỏ đúng dòng');

  step('Lưu DOCX, mở lại: mục lục vẫn không có các dòng đã bỏ; Khôi phục mọi dòng đã bỏ');
  const saved = join(out, 'toc-edit-saved.docx');
  await W.saveDocx(page, saved);
  const xml = execFileSync('unzip', ['-p', saved, 'word/settings.xml']).toString();
  expect.ok(/<w:docVar w:name="POfficeTocSkip"/.test(xml), 'có docVar');
  const order = xml.indexOf('</w:compat>') >= 0 ? xml.indexOf('</w:compat>') < xml.indexOf('<w:docVars>') : true;
  expect.ok(order, 'docVars đứng sau w:compat');
  const doc = execFileSync('unzip', ['-p', saved, 'word/document.xml']).toString();
  expect.ok(!/>Một chấm hai<\/w:t>(?:(?!<\/w:p>).)*PAGEREF/.test(doc), 'dòng đã bỏ không ghi vào mục lục');
  await W.openDocx(page, baseURL, saved, /Mở đầu tài liệu/);
  await W.settle(page, 600);
  expect.equal((await rowsText()).join(' | '), 'Một mới | Một chấm một | Hai chấm một', 'mở lại vẫn giữ');
  await page.click(`${H} .toc .toc-row:has-text("Một chấm một")`, { button: 'right' });
  await page.click('.pop-menu button:has-text("Khôi phục mọi dòng đã bỏ")');
  await W.settle(page, 500);
  expect.equal((await rowsText()).length, 6, 'khôi phục đủ 6 dòng');
};
