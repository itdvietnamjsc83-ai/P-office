/* Đầu/chân trang và số trang theo section (như Word):
   chèn ngắt section → phần sau "Liên kết với trước"; sửa ô liên kết = sửa section trước;
   bỏ liên kết một ô / cả chân trang → nội dung riêng; số trang bắt đầu lại ở section sau;
   lưu DOCX → python-docx thấy đầu/chân trang riêng từng section + pgNumType; mở lại giữ nguyên. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.goto(baseURL + '#writer');
  await page.waitForSelector('.body-ed');
  // tài liệu mới không bìa: 3 đoạn, mỗi đoạn sẽ thành một section
  await page.evaluate(() => {
    const ed = document.querySelector('.body-ed');
    ed.innerHTML = '<p id="a">Phần A – mở đầu</p><p id="b">Phần B – nội dung</p><p id="c">Phần C – phụ lục</p>';
    ed.dispatchEvent(new Event('input', { bubbles: true }));
  });
  const caretEnd = async (sel) => { await page.click(sel); await page.evaluate((q) => { const el = document.querySelector(q); const r = document.createRange(); r.selectNodeContents(el); r.collapse(false); const s = getSelection(); s.removeAllRanges(); s.addRange(r); }, sel); await page.waitForTimeout(50); };
  const openTab = (t) => page.click(`.tabs button:has-text("${t}")`);
  const menuItem = (t) => page.click(`.pop-menu .pm-item:has-text("${t}")`);
  const secBreak = async (sel) => { await caretEnd(sel); await openTab('Bố cục'); await page.click('.ribbon button:has-text("Ngắt")'); await menuItem('Trang kế tiếp'); };

  step('chèn 2 ngắt section (Trang kế tiếp) → 3 section, mỗi section một trang');
  await secBreak('#a');
  await secBreak('#b');
  await page.waitForFunction(() => document.querySelectorAll('.body-ed > .brk[data-brk="sec-next"]').length === 2);
  await page.waitForFunction(() => document.querySelectorAll('.sheet-ov').length >= 3);
  const tags = await page.$$eval('.sheet-ov .sec-tag', (t) => t.map((x) => x.textContent));
  expect.ok(/Section 1|Section 2/.test(tags[0]), 'nhãn section trang 1: ' + tags[0]);
  const secNo = (s) => +(/Section (\d+)/.exec(s)?.[1] ?? 0);
  expect.ok(secNo(tags[1]) === secNo(tags[0]) + 1 && secNo(tags[2]) === secNo(tags[0]) + 2, 'mỗi trang một section: ' + tags.join(' | '));
  const brkHf = await page.$$eval('.body-ed > .brk', (b) => b.map((x) => JSON.parse(x.dataset.hf || 'null')));
  expect.ok(brkHf.every(Boolean), 'dấu ngắt mới phải có dữ liệu section');

  step('sửa đầu trang ở trang 1 (ô trái) → mọi section đang liên kết đều đổi');
  const hdrSlot = (k, i) => page.locator('.sheet-ov').nth(k).locator(`.hf.hdr .slot.s${i}`);
  await page.locator('.sheet-ov').nth(0).locator('.hf.hdr').dblclick();
  await page.waitForSelector('.tabs button:has-text("Đầu trang & Chân trang")');
  await hdrSlot(0, 0).click();
  await page.keyboard.press('ControlOrMeta+a'); await page.keyboard.type('CÔNG TY ABC');
  await page.locator('.sheet-ov').nth(0).locator('.hf.ftr .slot.s1').click(); // rời ô → lưu
  await page.waitForFunction(() => Array.from(document.querySelectorAll('.sheet-ov .hf.hdr .slot.s0')).every((s) => s.textContent.includes('CÔNG TY ABC')));
  expect.ok(await hdrSlot(2, 0).evaluate((e) => e.classList.contains('linked')), 'ô ở section 3 phải hiện là đang liên kết');
  expect.match(await page.locator('.sheet-ov').nth(2).locator('.hf.hdr .hf-tag.link').textContent(), /Giống phần trước/);

  step('section 3: bỏ liên kết chỉ ô phải đầu trang, gõ nội dung riêng → chỉ trang 3 đổi');
  await page.locator('.sheet-ov').nth(2).locator('.hf.hdr').dblclick();
  await hdrSlot(2, 2).click();
  await page.click('.ribbon .rb-split:has-text("Liên kết với trước") .rb-caret');
  await menuItem('Đầu trang – ô phải');
  await hdrSlot(2, 2).click();
  await page.keyboard.press('ControlOrMeta+a'); await page.keyboard.type('PHỤ LỤC');
  await hdrSlot(2, 0).click();
  await page.waitForFunction(() => document.querySelectorAll('.sheet-ov')[2].querySelector('.hf.hdr .slot.s2').textContent.includes('PHỤ LỤC'));
  const txt = async (loc) => (await loc.textContent()).replace(/\u200B/g, '').trim();
  expect.ok(!(await txt(hdrSlot(1, 2))).includes('PHỤ LỤC'), 'trang 2 không được đổi');
  expect.equal(await txt(hdrSlot(2, 0)), 'CÔNG TY ABC', 'ô trái section 3 vẫn liên kết');
  expect.ok(!(await hdrSlot(2, 2).evaluate((e) => e.classList.contains('linked'))), 'ô phải section 3 phải tách riêng');

  step('section 3: số trang bắt đầu lại từ 1, kiểu chữ La Mã hoa; chân trang giữa có số trang');
  await page.click('.ribbon button:has-text("Số trang")');
  await page.locator('.pop-menu .pm-item:has-text("Số đơn – giữa")').nth(1).click(); // mục thứ hai: cuối trang
  await page.waitForFunction(() => document.querySelectorAll('.sheet-ov')[0].querySelector('.hf.ftr .slot.s1 .fld'));
  await page.click('.ribbon button:has-text("Số trang")');
  await menuItem('Định dạng số trang');
  await page.waitForSelector('.dlg:has-text("Định dạng số trang")');
  await page.locator('.pn-fmt').nth(2).click(); // I, II, III
  await page.locator('.dlg label.check:has-text("Bắt đầu từ") input[type=radio]').check();
  await page.locator('.dlg label.check:has-text("Bắt đầu từ") input[type=number]').fill('1');
  await page.click('.dlg button:has-text("OK")');
  const pnums = await page.$$eval('.sheet-ov .hf.ftr .slot.s1', (s) => s.map((x) => x.textContent.replace(/\u200B/g, '').trim()));
  expect.deepEqual(pnums.slice(0, 3), ['1', '2', 'I'], 'số trang theo section: ' + pnums.join(','));
  await page.screenshot({ path: join(out, 'writer-sections.png') });

  step('lưu DOCX: 3 section, đầu trang riêng section 3, số trang bắt đầu lại kiểu La Mã');
  await page.keyboard.press('Escape');
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]);
  const saved = join(out, 'writer-sections.docx'); await dl.saveAs(saved);
  const j = JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json, re, zipfile
from docx import Document
d = Document(sys.argv[1])
secs = []
for s in d.sections:
    secs.append({'hdr': s.header.paragraphs[0].text if s.header.paragraphs else '', 'linked': s.header.is_linked_to_previous, 'ftr_linked': s.footer.is_linked_to_previous})
xml = zipfile.ZipFile(sys.argv[1]).read('word/document.xml').decode()
pn = re.findall(r'<w:pgNumType[^>]*/>', xml)
print(json.dumps({'secs': secs, 'pn': pn}))`, saved]).toString());
  // tài liệu mẫu có trang bìa = section riêng đứng đầu
  const o = j.secs.length - 3;
  expect.ok(o === 0 || o === 1, 'số section: ' + j.secs.length);
  expect.match(j.secs[o].hdr, /^CÔNG TY ABC/);
  expect.equal(j.secs[o + 1].linked, true, 'section giữa: đầu trang liên kết với trước');
  expect.equal(j.secs[o + 2].linked, false, 'section cuối có đầu trang riêng');
  expect.match(j.secs[o + 2].hdr, /PHỤ LỤC/);
  expect.ok(j.pn.some((x) => /upperRoman/.test(x) && /w:start="1"/.test(x)), 'pgNumType section 3: ' + j.pn.join(' '));

  step('mở lại tệp vừa lưu: liên kết, nội dung riêng, số trang giữ nguyên (trang bìa cũ thành section đầu)');
  // Đăng ký chờ hộp chọn tệp rồi mới bấm phím: keyboard.press chỉ một lượt gửi nên có thể tới trang
  // trước khi Playwright kịp bật chặn hộp chọn tệp (lỗi chập chờn của bài kiểm thử, không phải của ứng dụng)
  const fcP = page.waitForEvent('filechooser');
  await page.evaluate(() => 0);
  await page.keyboard.press('ControlOrMeta+o');
  const chooser = await fcP;
  await chooser.setFiles(saved);
  await page.waitForSelector('.doc-tab:has-text("writer-sections")');
  const host = '.doc-host:not([hidden])';
  await page.waitForFunction((h) => { const d = document.querySelector(h); return d && /writer-sections/.test(document.title) && d.querySelectorAll('.body-ed > .brk[data-brk^="sec"]').length >= 2 && d.querySelectorAll('.sheet-ov').length >= 3; }, host);
  const again = await page.$$eval(host + ' .sheet-ov', (pp) => pp.map((p) => { const t = (q) => p.querySelector(q).textContent.replace(/\u200B/g, '').trim(); return { l: t('.hf.hdr .slot.s0'), r: t('.hf.hdr .slot.s2'), n: t('.hf.ftr .slot.s1') }; }));
  const a3 = again.slice(-3);
  expect.deepEqual(a3.map((x) => x.l), ['CÔNG TY ABC', 'CÔNG TY ABC', 'CÔNG TY ABC'], JSON.stringify(again));
  expect.ok(a3[0].r === a3[1].r && !a3[1].r.includes('PHỤ LỤC') && a3[2].r === 'PHỤ LỤC', 'ô phải đầu trang: ' + a3.map((x) => x.r).join(' | '));
  expect.deepEqual(a3.map((x) => x.n), ['1', '2', 'I']);
  const links = await page.$$eval(host + ' .body-ed > .brk[data-brk^="sec"]', (b) => b.map((x) => JSON.parse(x.dataset.hf).link.hdr));
  expect.deepEqual(links[links.length - 1], [true, true, true], 'section giữa liên kết cả 3 ô đầu trang');
  if (again.length > 3) expect.equal(again[0].l, '', 'trang bìa cũ không có đầu trang');
};
