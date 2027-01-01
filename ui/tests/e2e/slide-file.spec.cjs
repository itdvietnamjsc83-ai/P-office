/* Mở tệp PPTX thật, kiểm tra hiển thị, sửa, lưu (tải xuống) và đọc lại bằng python-pptx */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, fixtures, out }) => {
  await page.goto(baseURL);
  step('mở sample1.pptx qua nút Mở tệp → tab Slide');
  const [chooser] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]);
  await chooser.setFiles(join(fixtures, 'sample1.pptx'));
  await page.waitForSelector('.doc-tab:has-text("sample1.pptx")');
  await page.waitForFunction(() => document.querySelectorAll('.thumbs .thumb').length === 6, null, { timeout: 10000 });
  expect.ok(/Slide/.test(await page.title()), 'tiêu đề: ' + (await page.title()));
  step('6 trang chiếu, tiêu đề trang 1, không còn thanh thông tin (bảng/biểu đồ đã sửa được), trang 5 ẩn, có 3 phần');
  expect.equal(await page.$('.info-bar'), null);
  expect.equal(await page.$eval('.thumb.hidden .num', (e) => e.textContent), '5');
  const titles = await page.$$eval('.thumbs .thumb .sl-ph', (els) => els.map((e) => e.textContent.trim()).filter(Boolean));
  expect.ok(titles.includes('BÁO CÁO TỔNG KẾT 2026'), 'thiếu tiêu đề trang 1: ' + titles.slice(0, 4).join(' | '));
  expect.ok(titles.includes('Kết quả chính'), 'thiếu tiêu đề trang 2');
  const secs = await page.$$eval('.thumbs .sec-h', (els) => els.map((e) => e.textContent));
  expect.ok(secs.some((t) => /Mở đầu/.test(t)) && secs.some((t) => /Định hướng/.test(t)), 'phần: ' + secs.join(' | '));
  step('trang 2: hình khối, hộp văn bản, chuyển tiếp Đẩy; trang 3: ảnh + bảng sửa được');
  await page.click('.thumbs .thumb >> nth=1');
  await page.waitForFunction(() => /Trang chiếu 2\//.test(document.querySelector('.statusbar')?.textContent ?? ''));
  // hình đọc từ tệp vẽ đúng hình dạng có sẵn của PowerPoint (đường SVG): elip có cung A, hình khác là đa giác
  const paths = await page.$$eval('.slide-stage .sl-shape svg > path', (els) => els.map((e) => e.getAttribute('d') ?? ''));
  expect.ok(paths.length >= 3 && paths.some((d) => / A/.test(d) || /^M[^A]*A/.test(d)) && paths.some((d) => !/A/.test(d)), 'hình: ' + paths.length);
  expect.ok((await page.$$eval('.slide-stage .sl-shape .rt, .slide-stage .sl-shape-text', (els) => els.map((e) => e.textContent))).some((t) => /Hộp văn bản tự do/.test(t)), 'thiếu hộp văn bản');
  await page.click('.thumbs .thumb >> nth=2');
  await page.waitForFunction(() => /Trang chiếu 3\//.test(document.querySelector('.statusbar')?.textContent ?? ''));
  expect.ok(await page.$('.slide-stage .sl-shape image'), 'thiếu ảnh');
  expect.deepEqual(await page.$$eval('.slide-stage .sl-shape.tbl tr:first-child td', (els) => els.map((e) => e.textContent)), ['Hạng mục', 'Kế hoạch', 'Thực hiện']);
  step('sửa tiêu đề trang 1 → Chưa lưu; Ctrl+S tải xuống; python-pptx đọc lại');
  await page.click('.thumbs .thumb >> nth=0');
  await page.waitForFunction(() => /Trang chiếu 1\//.test(document.querySelector('.statusbar')?.textContent ?? ''));
  const title = await page.$('.slide-stage .sl-ph .rt[contenteditable="true"], .slide-stage .sl-ph[contenteditable="true"]');
  await title.click(); await page.keyboard.press('End'); await page.keyboard.type(' (SỬA)'); await page.keyboard.press('Escape'); // như PowerPoint: Esc thoát sửa chữ (Tab trong khung chữ chèn ký tự tab)
  await page.waitForSelector('.doc-tab:has-text("•")');
  expect.match(await page.$eval('.save-state', (e) => e.textContent), /Chưa lưu/);
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]);
  const saved = join(out, 'sample1-e2e.pptx'); await dl.saveAs(saved);
  const j = JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json
from pptx import Presentation
pr = Presentation(sys.argv[1])
print(json.dumps({'n': len(pr.slides._sldIdLst), 'titles': [s.shapes.title.text if s.shapes.title else None for s in pr.slides],
  'tables': sum(1 for s in pr.slides for sh in s.shapes if sh.has_table), 'charts': sum(1 for s in pr.slides for sh in s.shapes if sh.has_chart),
  'pics': sum(1 for s in pr.slides for sh in s.shapes if 'PICTURE' in str(sh.shape_type)), 'hidden': [i for i, s in enumerate(pr.slides) if s._element.get('show') == '0'],
  'notes': pr.slides[0].notes_slide.notes_text_frame.text}))`, saved]).toString());
  expect.equal(j.n, 6); expect.equal(j.titles[0], 'BÁO CÁO TỔNG KẾT 2026 (SỬA)'); expect.equal(j.titles[1], 'Kết quả chính');
  expect.equal(j.tables, 1); expect.equal(j.charts, 1); expect.equal(j.pics, 1); expect.deepEqual(j.hidden, [4]); expect.match(j.notes, /Chào hỏi/);
  await page.waitForFunction(() => /Đã lưu/.test(document.querySelector('.save-state')?.textContent ?? ''));
  await page.click('.thumbs .thumb >> nth=1');
  await page.screenshot({ path: join(out, 'slide-file.png') });
};
