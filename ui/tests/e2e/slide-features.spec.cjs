/* Đợt 4c: bảng, biểu đồ, kích thước 4:3, dấu đầu dòng, tìm/thay thế, ngăn Chọn, nhận xét, liên kết, sao chép/dán → Ctrl+S → python-pptx */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.goto(baseURL + '#slide');
  await page.waitForSelector('.slide-stage .slide');
  step('Chèn › Bảng 3×4, gõ ô đầu; tab Bố cục bảng chèn hàng dưới');
  await page.click('.tabs button:text-is("Chèn")');
  await page.click('.ribbon button:has-text("Bảng")');
  await page.waitForSelector('.dlg:has-text("Chèn bảng")');
  await page.click('.dlg button:has-text("OK")');
  await page.waitForSelector('.slide-stage .sl-shape.tbl');
  expect.equal(await page.$$eval('.slide-stage .sl-shape.tbl tr', (r) => r.length), 3);
  await page.click('.slide-stage .sl-shape.tbl tr:nth-child(2) td:first-child');
  await page.keyboard.type('Writer'); await page.keyboard.press('Tab');
  await page.waitForFunction(() => document.querySelector('.slide-stage .sl-shape.tbl tr:nth-child(2) td')?.textContent === 'Writer');
  await page.click('.tabs button:text-is("Bố cục bảng")');
  await page.click('.ribbon button:has-text("Chèn hàng dưới")');
  expect.equal(await page.$$eval('.slide-stage .sl-shape.tbl tr', (r) => r.length), 4);
  step('Chèn › Biểu đồ (hộp thoại dùng chung với Writer) → có svg; tab Thiết kế biểu đồ đổi sang Tròn');
  await page.keyboard.press('Escape');
  await page.click('.tabs button:text-is("Chèn")');
  await page.click('.ribbon button:has-text("Biểu đồ")');
  await page.waitForSelector('.dlg:has-text("Chèn biểu đồ")');
  await page.click('.dlg button:has-text("Chèn")');
  await page.waitForSelector('.slide-stage .sl-chart svg');
  await page.click('.tabs button:text-is("Thiết kế biểu đồ")');
  await page.click('.ribbon .gal-item:has-text("Tròn")');
  await page.waitForFunction(() => document.querySelectorAll('.slide-stage .sl-chart svg path').length > 2);
  step('Thiết kế › Kích thước trang chiếu › Chuẩn (4:3): khung cao hơn');
  const h169 = await page.$eval('.slide-stage .slide-box', (e) => e.getBoundingClientRect().height);
  await page.click('.tabs button:text-is("Thiết kế")');
  await page.click('.ribbon button:has-text("Kích thước trang chiếu")');
  await page.waitForSelector('.dlg:has-text("Kích thước trang chiếu")');
  await page.selectOption('.dlg select', { label: 'Chuẩn (4:3)' });
  await page.click('.dlg button:has-text("OK")');
  await page.waitForFunction((h) => document.querySelector('.slide-stage .slide-box').getBoundingClientRect().height > h * 1.25, h169);
  step('Trang đầu › Đánh số cho nội dung trang 2; Tìm/Thay thế "Writer" → "Soạn thảo" (thay tất cả)');
  await page.click('.thumbs .thumb >> nth=1');
  await page.waitForFunction(() => /Trang chiếu 2\//.test(document.querySelector('.statusbar')?.textContent ?? ''));
  // như PowerPoint: bấm vào khung rồi Esc = chọn cả khung → Đánh số áp cho mọi đoạn (con trỏ trong một đoạn thì chỉ đoạn đó)
  await page.click('.slide-stage .sl-ph >> nth=1');
  await page.keyboard.press('Escape');
  await page.click('.tabs button:text-is("Trang đầu")');
  await page.click('.ribbon button[title^="Đánh số"]');
  await page.waitForFunction(() => [...(document.querySelectorAll('.slide-stage .sl-ph')[1]?.querySelectorAll('.rt-p') ?? [])].map((e) => e.getAttribute('data-bu')).join(' ') === '1. 2. 3.');
  await page.keyboard.press('Escape');
  await page.click('.ribbon button:has-text("Thay thế")');
  await page.fill('.dlg input >> nth=0', 'Writer'); await page.fill('.dlg input >> nth=1', 'Soạn thảo');
  await page.click('.dlg button:has-text("Thay tất cả")');
  await page.waitForFunction(() => /Đã thay \d+ chỗ/.test(document.querySelector('.dlg .muted')?.textContent ?? ''));
  await page.keyboard.press('Escape');
  expect.ok((await page.$$eval('.thumbs .thumb .sl-ph', (els) => els.map((e) => e.textContent).join(' '))).includes('Soạn thảo'), 'chưa thay');
  step('Ngăn Chọn: ẩn hình chữ nhật trang 2; Nhận xét mới; liên kết hình tới trang 1');
  await page.click('.ribbon button:has-text("Ngăn Chọn")');
  await page.waitForSelector('.sel-pane');
  await page.click('.sel-pane .sel-item >> nth=0 >> button');
  expect.equal(await page.$$eval('.slide-stage .sl-shape:not(.ghost)', (e) => e.length), 0);
  await page.click('.sel-pane .sel-item >> nth=0 >> button');
  await page.click('.sel-pane .sel-item >> nth=0');
  await page.click('.tabs button:text-is("Chèn")');
  await page.click('.ribbon button:has-text("Liên kết")');
  await page.click('.dlg label:has-text("Trang chiếu trong bài")');
  await page.click('.dlg button:has-text("OK")');
  await page.waitForSelector('.slide-stage .sl-shape .sl-link');
  await page.click('.tabs button:text-is("Xem lại")');
  await page.click('.ribbon button:has-text("Nhận xét mới")');
  await page.waitForSelector('.cmt-pane textarea');
  await page.fill('.cmt-pane textarea', 'Kiểm tra số liệu');
  await page.click('.cmt-pane button:has-text("Gửi")');
  await page.waitForSelector('.cmt-item:has-text("Kiểm tra số liệu")');
  expect.ok(await page.$('.slide-stage .sl-cmt'), 'thiếu dấu nhận xét trên trang');
  step('Ctrl+C / Ctrl+V trang chiếu 2 → 6 trang; Ctrl+S → python-pptx: bảng, biểu đồ tròn, 4:3, liên kết, nhận xét');
  await page.click('.thumbs .thumb >> nth=1'); await page.keyboard.press('Escape');
  await page.keyboard.press('ControlOrMeta+c'); await page.keyboard.press('ControlOrMeta+v');
  await page.waitForFunction(() => document.querySelectorAll('.thumbs .thumb').length === 6);
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]);
  const saved = join(out, 'slide-features.pptx'); await dl.saveAs(saved);
  const j = JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json, zipfile
from pptx import Presentation
prs = Presentation(sys.argv[1]); z = zipfile.ZipFile(sys.argv[1])
s1 = prs.slides[0]
tables = [[[c.text for c in r.cells] for r in sh.table.rows] for sh in s1.shapes if sh.has_table]
charts = [str(sh.chart.chart_type) for sh in s1.shapes if sh.has_chart]
links = [sh.click_action.hyperlink.address or (sh._element.find('.//{http://schemas.openxmlformats.org/drawingml/2006/main}hlinkClick').get('action') if sh._element.find('.//{http://schemas.openxmlformats.org/drawingml/2006/main}hlinkClick') is not None else None) for sh in prs.slides[1].shapes]
print(json.dumps({'n': len(prs.slides), 'ratio': round(prs.slide_width / prs.slide_height, 2), 'tables': tables, 'charts': charts, 'links': [l for l in links if l], 'comments': [n for n in z.namelist() if n.startswith('ppt/comments/') and n.endswith('.xml')], 'body2': prs.slides[1].placeholders[1].text_frame.text, 'autonum': [q._p.pPr is not None and q._p.pPr.find('{http://schemas.openxmlformats.org/drawingml/2006/main}buAutoNum') is not None for q in prs.slides[1].placeholders[1].text_frame.paragraphs]}))`, saved]).toString());
  expect.equal(j.n, 6); expect.equal(j.ratio, 1.33);
  expect.equal(j.tables[0].length, 4); expect.equal(j.tables[0][1][0], 'Soạn thảo'); // Thay tất cả cũng thay trong ô bảng
  expect.ok(/PIE/.test(j.charts[0]), 'biểu đồ: ' + j.charts[0]);
  expect.ok(j.links.length === 1 && /slide1\.xml|hlinksldjump/.test(j.links[0]), 'liên kết: ' + JSON.stringify(j.links));
  expect.ok(j.comments.length >= 1, 'thiếu nhận xét');
  expect.deepEqual(j.autonum, [true, true, true], 'đánh số tự động (a:buAutoNum): ' + j.body2); // đánh số thật như PowerPoint, không phải chữ "1. "
  await page.screenshot({ path: join(out, 'slide-features.png') });
};
