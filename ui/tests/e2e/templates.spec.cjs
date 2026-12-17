/* Đợt 4d: mẫu văn bản NĐ 30/2020 – từ Center và từ Tệp › Mới; Ctrl+S → python-docx kiểm lề và nội dung */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.goto(baseURL);
  step('Center › Công văn (NĐ 30) → Writer mở tài liệu mới không trang bìa, có Quốc hiệu, tên tệp Cong_van_1.docx');
  await page.click('.tpl[data-tpl="cong-van"]');
  await page.waitForSelector('.doc-tab.on:has-text("Cong_van_1.docx")');
  await page.waitForFunction(() => document.querySelector('.body-ed')?.textContent?.includes('CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM'));
  expect.equal(await page.$('.writer-scroll .page.cover'), null);
  expect.equal(await page.$$eval('.cmt-pane .cmt, .comments-pane .cmt', (x) => x.length), 0);
  await page.screenshot({ path: join(out, 'template-cong-van.png') });
  step('Tệp › Mới liệt kê 8 mẫu; chọn Quyết định → tab mới Quyet_dinh_1.docx');
  await page.click('.tabs button:has-text("Tệp")');
  await page.click('.backstage aside button:has-text("Mới")');
  expect.equal(await page.$$eval('.backstage .tpl[data-tpl]:not([data-tpl=""])', (x) => x.length), 8);
  await page.click('.backstage .tpl[data-tpl="quyet-dinh"]');
  await page.waitForSelector('.doc-tab.on:has-text("Quyet_dinh_1.docx")');
  await page.waitForFunction(() => Array.from(document.querySelectorAll('.doc-host:not([hidden]) .body-ed')).some((e) => e.textContent?.includes('QUYẾT ĐỊNH:')));
  step('Ctrl+S → tệp DOCX: lề 20/20/30/15 mm, có “Điều 1.”');
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]);
  const p = join(out, 'Quyet_dinh_e2e.docx'); await dl.saveAs(p);
  const info = JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json
from docx import Document
d = Document(sys.argv[1]); s = d.sections[0]
txt = '\\n'.join(p.text for p in d.paragraphs) + '\\n' + '\\n'.join(c.text for t in d.tables for r in t.rows for c in r.cells)
print(json.dumps({'top': round(s.top_margin.mm), 'bottom': round(s.bottom_margin.mm), 'left': round(s.left_margin.mm), 'right': round(s.right_margin.mm), 'txt': txt}))`, p]).toString());
  expect.deepEqual([info.top, info.bottom, info.left, info.right], [20, 20, 30, 15]);
  expect.ok(/Điều 1\./.test(info.txt) && /CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM/.test(info.txt), 'nội dung quyết định');
};
