/* Mở tệp Word: thông số trong hộp Đoạn văn và Thiết lập trang phải giống hệt Word (góp ý 17/12/2026: P.Office hiện
   giãn dòng 1,25 trong khi Word là bội số 1,15 – đoạn không đặt giãn dòng riêng thì lấy theo kiểu Normal của tệp). */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const f = join(out, 'word-settings.docx');
  execFileSync('python3', ['-c', `
import sys
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
d = Document()
st = d.styles['Normal']; st.font.name = 'Times New Roman'; st.font.size = Pt(14)
pf = st.paragraph_format; pf.line_spacing = 1.15; pf.space_before = Pt(0); pf.space_after = Pt(0)
s = d.sections[0]
s.top_margin = Cm(2); s.bottom_margin = Cm(2); s.left_margin = Cm(3); s.right_margin = Cm(1.5)
s.header_distance = Cm(1); s.footer_distance = Cm(1.2)
p = d.add_paragraph('PHỤ LỤC ĐIỀU CHỈNH HỢP ĐỒNG'); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.first_line_indent = Cm(0.5)
q = d.add_paragraph('Đoạn có giãn dòng riêng 1,5.'); q.paragraph_format.line_spacing = 1.5
r = d.add_paragraph('Đoạn giãn dòng chính xác 18 pt.'); r.paragraph_format.line_spacing = Pt(18)
d.save(sys.argv[1])
`, f]);
  await page.goto(baseURL);
  const [chooser] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]);
  await chooser.setFiles(f);
  await page.waitForSelector('.doc-tab:has-text("word-settings.docx")');
  await page.waitForFunction(() => /PHỤ LỤC/.test(document.querySelector('.body-ed')?.textContent ?? ''));
  const tab = (t) => page.click(`nav.tabs button.tab:text-is("${t}")`);
  const field = (l) => page.locator(`.dlg label.field:has-text("${l}") input`).first();
  const caretIn = (i) => page.evaluate((i) => { const p = document.querySelectorAll('.body-ed > p')[i]; const r = document.createRange(); r.setStart(p.firstChild, 2); r.collapse(true); const s = getSelection(); s.removeAllRanges(); s.addRange(r); p.closest('[contenteditable="true"]').focus(); }, i);
  const paraDlg = async () => { await tab('Trang đầu'); await page.click('.ribbon .rb-launch[title="Mở hộp thoại Đoạn văn"]'); await page.waitForSelector('.dlg[aria-label="Đoạn văn"]'); };
  const lsText = () => page.$eval('.dlg', (d) => { const l = [...d.querySelectorAll('label.field')].find((x) => /^Giãn dòng/.test(x.textContent)); return l.textContent.replace(/^Giãn dòng/, '').trim(); });

  step('Đoạn theo kiểu Normal (Word: Căn giữa, Dòng đầu 0,5 cm, Trước/Sau 0 pt, Bội số 1,15) → hộp Đoạn văn hiện y như Word');
  await caretIn(0);
  await paraDlg();
  expect.equal(await field('Giá trị').inputValue(), '1.15', 'giãn dòng bội số 1,15 theo kiểu Normal');
  expect.match(await lsText(), /Bội số/);
  expect.equal(await field('Bằng').inputValue(), '0.5', 'dòng đầu 0,5 cm');
  expect.equal(await field('Trước').inputValue(), '0'); expect.equal(await field('Sau').inputValue(), '0');
  await page.click('.dlg .dlg-foot button:text-is("Hủy")');

  step('Đoạn có giãn dòng riêng 1,5 dòng và chính xác 18 pt → hiện đúng loại và giá trị');
  await caretIn(1); await paraDlg();
  expect.match(await lsText(), /1,5 dòng|1\.5 dòng/);
  await page.click('.dlg .dlg-foot button:text-is("Hủy")');
  await caretIn(2); await paraDlg();
  expect.match(await lsText(), /Chính xác/);
  expect.equal(await field('Giá trị').inputValue(), '18');
  await page.click('.dlg .dlg-foot button:text-is("Hủy")');

  step('Thiết lập trang: lề 2-2-3-1,5 cm, đầu trang cách mép 1 cm, chân trang 1,2 cm như Word');
  await tab('Bố cục'); await page.click('.ribbon .rb-launch[title="Mở hộp thoại Thiết lập trang"]');
  await page.waitForSelector('.dlg[aria-label="Thiết lập trang"]');
  await page.selectOption('.dlg label.field:has-text("Đơn vị") select', 'cm');
  expect.deepEqual(await Promise.all(['Trên', 'Dưới', 'Trái', 'Phải'].map((l) => field(l + ' (cm)').inputValue())), ['2', '2', '3', '1.5']);
  await page.click('.dlg .seg button:text-is("Bố cục")');
  expect.deepEqual([await field('Đầu trang cách mép (cm)').inputValue(), await field('Chân trang cách mép (cm)').inputValue()], ['1', '1.2']);
  await page.click('.dlg .dlg-foot button:text-is("Hủy")');
};
