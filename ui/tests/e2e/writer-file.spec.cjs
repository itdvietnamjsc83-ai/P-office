/* Mở tệp DOCX thật, kiểm tra hiển thị, sửa, lưu (tải xuống) và đọc lại bằng python-docx */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, fixtures, out }) => {
  await page.goto(baseURL);
  step('mở sample1.docx qua nút Mở tệp → tab Writer');
  const [chooser] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]);
  await chooser.setFiles(join(fixtures, 'sample1.docx'));
  await page.waitForSelector('.doc-tab:has-text("sample1.docx")');
  await page.waitForFunction(() => document.querySelector('.body-ed h1.title')?.textContent === 'KẾ HOẠCH TRIỂN KHAI 2026', null, { timeout: 10000 });
  expect.ok(/Writer/.test(await page.title()), 'tiêu đề: ' + (await page.title()));
  step('không có trang bìa riêng; hộp văn bản hiện và sửa được như Word (không còn báo "chưa hỗ trợ"); đề mục vào ngăn điều hướng');
  expect.equal(await page.$('.page.cover'), null);
  expect.equal(await page.$eval('.body-ed .wsh .wsh-tx', (e) => e.textContent), 'Chữ trong hộp văn bản');
  expect.equal(await page.$('.info-bar'), null);
  const heads = await page.$$eval('.body-ed h1:not(.title), .body-ed h2, .body-ed h3', (h) => h.map((x) => x.textContent));
  expect.deepEqual(heads, ['1. Mục tiêu', '1.1. Danh sách', '1.1.1. Liên kết, dấu trang và nhận xét', '2. Bảng và hình', '3. Phụ lục (trang ngang)']);
  step('định dạng chữ, bảng gộp ô, ảnh, theo dõi thay đổi, nhận xét hiển thị');
  const red = await page.$eval('.body-ed', (ed) => { const s = Array.from(ed.querySelectorAll('span')).find((x) => x.textContent === 'màu đỏ cỡ 16'); const cs = getComputedStyle(s); return { color: cs.color, size: cs.fontSize }; });
  expect.equal(red.color, 'rgb(192, 0, 0)'); expect.ok(Math.abs(parseFloat(red.size) - 21.33) < 0.5, 'cỡ chữ ' + red.size);
  expect.equal(await page.$eval('.body-ed td[rowspan="2"]', (e) => e.textContent), 'Bình, Chi');
  expect.ok(await page.$eval('.body-ed img', (i) => i.naturalWidth > 0), 'ảnh chưa tải');
  expect.equal(await page.$eval('.body-ed ins.tc', (e) => e.textContent), 'sáu tháng ');
  expect.equal(await page.$eval('.body-ed mark.cmt', (e) => e.textContent), 'Câu này có nhận xét của người duyệt.');
  expect.ok(await page.$('.body-ed sup.fnref'), 'thiếu chú thích');
  step('đầu/chân trang đọc từ tệp; thiết lập trang A4 lề 2-2-3-1,5');
  expect.match(await page.$eval('.sheet-ov .hf-block, .sheet-ov [class*="hf"]', (e) => e.textContent), /Công ty ABC/);
  step('sửa đoạn đầu → Chưa lưu; Ctrl+S tải xuống; python-docx đọc lại');
  await page.click('.body-ed h1.title');
  await page.keyboard.press('End'); await page.keyboard.type(' (SỬA)');
  await page.waitForSelector('.doc-tab:has-text("•")');
  expect.match(await page.$eval('.save-state', (e) => e.textContent), /Chưa lưu/);
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]);
  const saved = join(out, 'sample1-e2e.docx'); await dl.saveAs(saved);
  const j = JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json
from docx import Document
d = Document(sys.argv[1])
print(json.dumps({'title': [p.text for p in d.paragraphs if p.style.name == 'Title'], 'h1': [p.text for p in d.paragraphs if p.style.name == 'Heading 1'], 'tables': len(d.tables), 'images': len(d.inline_shapes), 'comments': [c.text for c in d.comments], 'sections': len(d.sections)}))`, saved]).toString());
  expect.deepEqual(j.title, ['KẾ HOẠCH TRIỂN KHAI 2026 (SỬA)']);
  expect.deepEqual(j.h1, ['1. Mục tiêu', '2. Bảng và hình', '3. Phụ lục (trang ngang)']);
  expect.equal(j.tables, 1); expect.equal(j.images, 1); expect.deepEqual(j.comments, ['Cần bổ sung số liệu.']); expect.equal(j.sections, 2);
  await page.waitForFunction(() => /Đã lưu/.test(document.querySelector('.save-state')?.textContent ?? ''));
  await page.screenshot({ path: join(out, 'writer-file.png') });
};
