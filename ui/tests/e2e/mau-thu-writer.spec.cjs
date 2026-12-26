/* Vận hành thử từng chức năng Writer trên TỆP MẪU DÀI (góp ý 22/12/2026): dựng bộ tệp mẫu (fixtures/mau-thu/make_mau_word.py),
   mở từng tệp kiểm tra không lỗi, rồi trên tệp tổng hợp ~36 trang thao tác đúng ngữ cảnh như Word: gõ chữ, gạch đầu dòng
   (Tab/Shift+Tab đổi cấp, Enter hai lần thoát danh sách), đánh số (mục sau chạy tiếp), tăng/giảm thụt lề, thụt treo Ctrl+T,
   đặt đề mục Ctrl+Alt+1 rồi Cập nhật mục lục, Thay tất cả, chèn bảng (Tab ở ô cuối thêm hàng), ngắt trang Ctrl+Enter,
   Hoàn tác; lưu DOCX và đọc lại bằng python-docx. */
const { execFileSync } = require('node:child_process');
const { join } = require('node:path');
const { mkdirSync } = require('node:fs');
const W = require('./lib/wedit.cjs');

module.exports = async ({ page, baseURL, expect, step, fixtures, out }) => {
  const dir = join(out, 'mau-thu'); mkdirSync(dir, { recursive: true });
  execFileSync('python3', ['-I', join(fixtures, 'mau-thu', 'make_mau_word.py'), dir]);
  const errs = [];
  page.on('pageerror', (e) => errs.push(e.message));
  const H = '.doc-host:not([hidden])';
  const pages = () => page.$$eval(`${H} .body-sec .sheet`, (s) => s.length);

  step('Mở lần lượt 5 tệp mẫu: có trang, không lỗi; lưu lại và đọc lại được bằng python-docx, đủ đoạn và bảng');
  const MARK = { '01-phong-chu': /MẪU 01/, '02-bang-dai': /MẪU 02/, '03-hinh-ve': /MẪU 03/, '04-cau-truc': /MẪU 04/, '05-tong-hop': /Chương 1/ };
  for (const [name, mk] of Object.entries(MARK)) {
    await W.openDocx(page, baseURL, join(dir, name + '.docx'), mk);
    await W.settle(page, 1500);
    const n = await pages();
    expect.ok(n >= 3, `${name}: chỉ ${n} trang`);
    const saved = await W.saveDocx(page, join(dir, name + '-luu.docx'));
    const cmp = JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json, docx
a, b = docx.Document(sys.argv[1]), docx.Document(sys.argv[2])
# chữ giữ chỗ của trường mục lục được thay bằng mục lục thật khi mở (như Word bấm Cập nhật)
ta = [p.text for p in a.paragraphs if p.text.strip() and 'TOC \\\\o' not in p._p.xml]; tb = [p.text for p in b.paragraphs if p.text.strip()]
print(json.dumps({'pa': len(ta), 'pb': len(tb), 'ta': len(a.tables), 'tb': len(b.tables), 'miss': [t for t in ta if t not in tb][:3]}))
`, join(dir, name + '.docx'), saved]).toString());
    expect.equal(cmp.tb, cmp.ta, `${name}: số bảng sau khi lưu`);
    expect.deepEqual(cmp.miss, [], `${name}: đoạn bị mất/sai sau khi lưu`);
  }
  expect.deepEqual(errs, [], 'lỗi JavaScript khi mở/lưu tệp mẫu');

  step('Mở tệp tổng hợp: mục lục dựng đủ đề mục, ≥ 30 trang');
  await W.openDocx(page, baseURL, join(dir, '05-tong-hop.docx'), /Chương 1/);
  await W.settle(page, 1500);
  const p0 = await pages();
  expect.ok(p0 >= 30, 'số trang tệp tổng hợp: ' + p0);
  const toc0 = await page.$$eval(`${H} .toc .toc-row`, (r) => r.map((x) => x.textContent));
  expect.ok(toc0.some((t) => /Chương 6/.test(t)), 'mục lục thiếu Chương 6: ' + toc0.slice(-3).join(' | '));

  /** đặt con trỏ ở cuối đoạn đầu tiên khớp mẫu (hoặc đầu đoạn) */
  const caret = (re, atStart = false) => page.evaluate(([src, atStart]) => {
    const ed = document.querySelector('.doc-host:not([hidden]) .body-ed');
    const p = [...ed.querySelectorAll('p, li, h1, h2, h3, td')].find((e) => new RegExp(src).test(e.textContent));
    if (!p) return false;
    ed.focus(); const r = document.createRange(); r.selectNodeContents(p); r.collapse(atStart); getSelection().removeAllRanges(); getSelection().addRange(r);
    document.dispatchEvent(new Event('selectionchange')); return true;
  }, [re.source, atStart]);
  /** khối chứa con trỏ: thẻ, cấp danh sách (số ul/ol bao quanh), thụt trái/thụt dòng đầu (px) */
  const here = () => page.evaluate(() => {
    let n = getSelection().anchorNode; if (n.nodeType === 3) n = n.parentElement;
    const b = n.closest('li, p, h1, h2, h3, td'); const cs = getComputedStyle(b);
    let lv = 0; for (let x = b; x && !x.classList?.contains('body-ed'); x = x.parentElement) if (x.tagName === 'UL' || x.tagName === 'OL') lv++;
    return { tag: b.tagName, list: b.closest('ul, ol')?.tagName ?? '', lv, ml: parseFloat(cs.marginLeft) + (b.closest('ul, ol') ? 0 : 0), ti: parseFloat(cs.textIndent), text: b.textContent };
  });
  const click = (sel) => page.click(`${H} ${sel}`);
  const home = () => click('nav.tabs button.tab:text-is("Trang đầu")');

  step('Gõ chữ ở cuối một đoạn nội dung; Enter tạo đoạn mới cùng kiểu Normal');
  expect.ok(await caret(/^Dự án chuyển đổi số/), 'không tìm thấy đoạn nội dung');
  await page.keyboard.type(' Câu gõ thêm khi vận hành thử.');
  expect.ok((await here()).text.endsWith('Câu gõ thêm khi vận hành thử.'), 'chữ gõ không vào đúng đoạn');
  await page.keyboard.press('Enter');
  await page.keyboard.type('Đoạn mới thứ nhất');
  expect.equal((await here()).tag, 'P', 'Enter sau đoạn thường tạo đoạn thường');

  step('Gạch đầu dòng: bật, Enter mục mới, Tab xuống cấp 2, Shift+Tab về cấp 1, Enter hai lần thoát danh sách');
  await home();
  await click('.ribbon button[title^="Danh sách dấu đầu dòng"]');
  let h = await here();
  expect.equal(h.list, 'UL', 'bật gạch đầu dòng'); expect.equal(h.lv, 1);
  await page.keyboard.press('Enter'); await page.keyboard.type('Ý con cấp hai');
  await page.keyboard.press('Home'); await page.keyboard.press('Tab');
  h = await here(); expect.equal(h.lv, 2, 'Tab ở đầu mục → cấp 2'); expect.equal(h.text, 'Ý con cấp hai', 'Tab không được chèn ký tự tab');
  await page.keyboard.press('Shift+Tab');
  expect.equal((await here()).lv, 1, 'Shift+Tab → cấp 1');
  await page.keyboard.press('End'); await page.keyboard.press('Enter'); await page.keyboard.press('Enter');
  h = await here(); expect.equal(h.list, '', 'Enter ở mục trống thoát danh sách'); expect.equal(h.tag, 'P');

  step('Đánh số: hai mục liền nhau cùng một danh sách số, mục sau chạy tiếp số');
  await page.keyboard.type('Bước một');
  await click('.ribbon button[title^="Danh sách đánh số"]');
  expect.equal((await here()).list, 'OL', 'bật đánh số');
  // theo góp ý W50 của người dùng: Enter sau dòng đánh số ra đoạn thường; bấm Đánh số ở dòng sau thì số chạy tiếp
  await page.keyboard.press('Enter'); await page.keyboard.type('Bước hai');
  expect.equal((await here()).list, '', 'Enter sau dòng đánh số → đoạn thường (W50)');
  await click('.ribbon button[title^="Danh sách đánh số"]');
  expect.equal((await here()).list, 'OL', 'bật đánh số dòng sau');
  const nums = await page.evaluate(() => { let n = getSelection().anchorNode; if (n.nodeType === 3) n = n.parentElement; const ol = n.closest('ol'); const prev = ol.previousElementSibling; return [ol.textContent.includes('Bước một') || (prev?.tagName === 'OL' && prev.textContent.includes('Bước một')), ol.textContent]; });
  expect.ok(nums[0], 'Bước hai nối tiếp danh sách số của Bước một: ' + nums[1]);
  await page.keyboard.press('Enter'); await page.keyboard.press('Enter');

  step('Tăng thụt lề 1,27 cm rồi Giảm thụt lề; Ctrl+T thụt treo, Ctrl+Shift+T bỏ');
  await page.keyboard.type('Đoạn thử thụt lề, đủ dài để thấy dòng thứ hai khi thụt treo: ' + 'chữ '.repeat(30));
  const ml0 = (await here()).ml;
  await click('.ribbon button[title^="Tăng thụt lề"]');
  const ml1 = (await here()).ml;
  expect.ok(Math.abs(ml1 - ml0 - 48) < 1.5, `Tăng thụt lề: ${ml0} → ${ml1} (cần +48 px = 1,27 cm)`);
  await click('.ribbon button[title^="Giảm thụt lề"]');
  expect.ok(Math.abs((await here()).ml - ml0) < 1, 'Giảm thụt lề về chỗ cũ');
  await page.keyboard.press('ControlOrMeta+KeyT');
  h = await here(); expect.ok(h.ti < -40 && h.ml - ml0 > 40, `Ctrl+T thụt treo: ml ${h.ml}, ti ${h.ti}`);
  await page.keyboard.press('ControlOrMeta+Shift+KeyT');
  h = await here(); expect.ok(Math.abs(h.ti) < 1 && Math.abs(h.ml - ml0) < 1, `Ctrl+Shift+T bỏ thụt treo: ml ${h.ml}, ti ${h.ti}`);

  step('Đề mục mới Ctrl+Alt+1 ở cuối tài liệu → Cập nhật mục lục (chuột phải) có dòng mới');
  await page.keyboard.press('ControlOrMeta+End');
  await page.keyboard.press('Enter');
  await page.keyboard.type('Chương 7. Đề mục thêm khi vận hành thử');
  await page.keyboard.press('ControlOrMeta+Alt+Digit1');
  expect.equal((await here()).tag, 'H1', 'Ctrl+Alt+1 đặt Đề mục 1');
  await page.locator(`${H} .toc`).first().scrollIntoViewIfNeeded();
  await page.locator(`${H} .toc .toc-row`).first().click({ button: 'right' });
  await page.click('.pop-menu button:has-text("Cập nhật mục lục")');
  await W.settle(page, 800);
  const toc1 = await page.$$eval(`${H} .toc .toc-row`, (r) => r.map((x) => x.textContent));
  expect.ok(toc1.some((t) => /Chương 7\. Đề mục thêm/.test(t)), 'mục lục chưa có đề mục mới');
  expect.equal(toc1.length, toc0.length + 1, 'mục lục thêm đúng một dòng');

  step('Ctrl+H Thay tất cả "Ý 1:" → "Ý thứ nhất:"; Ctrl+Z hoàn tác một bước, Ctrl+Y làm lại');
  const count = (s) => page.evaluate((s) => document.querySelector('.doc-host:not([hidden]) .body-ed').textContent.split(s).length - 1, s);
  const n1 = await count('Ý 1:');
  expect.ok(n1 >= 6, 'số chỗ "Ý 1:" ' + n1);
  await page.keyboard.press('ControlOrMeta+KeyH');
  await page.fill('.dlg label:has-text("Tìm") input', 'Ý 1:');
  await page.fill('.dlg label:has-text("Thay bằng") input', 'Ý thứ nhất:');
  await page.click('.dlg button:has-text("Thay tất cả")');
  await page.waitForTimeout(300);
  if (await page.$('.dlg button.primary:text-is("OK")')) await page.click('.dlg button.primary:text-is("OK")');
  await page.keyboard.press('Escape');
  expect.equal(await count('Ý 1:'), 0); expect.equal(await count('Ý thứ nhất:'), n1);
  await page.locator(`${H} .body-ed`).focus();
  await page.keyboard.press('ControlOrMeta+KeyZ');
  expect.equal(await count('Ý 1:'), n1, 'Hoàn tác Thay tất cả trong một bước');
  await page.keyboard.press('ControlOrMeta+KeyY');
  expect.equal(await count('Ý thứ nhất:'), n1, 'Làm lại');

  step('Chèn bảng 3×3 dưới đề mục mới, gõ bằng Tab, Tab ở ô cuối thêm hàng');
  expect.ok(await caret(/^Chương 7\. Đề mục thêm/), 'không tìm thấy đề mục mới');
  await page.keyboard.press('End'); await page.keyboard.press('Enter');
  const tb0 = await page.$$eval(`${H} .body-ed table`, (t) => t.length);
  await click('nav.tabs button.tab:text-is("Chèn")');
  await click('.ribbon .rb-split:has(.rb-label:text-is("Bảng")) .rb-caret');
  await page.click('.pop-menu button:has-text("Bảng 3 cột × 3 hàng")');
  expect.equal(await page.$$eval(`${H} .body-ed table`, (t) => t.length), tb0 + 1, 'đã chèn bảng');
  for (let i = 1; i <= 9; i++) { await page.keyboard.type('Ô ' + i); await page.keyboard.press('Tab'); }
  await page.keyboard.type('Hàng mới');
  const lastRows = await page.evaluate(() => { const t = [...document.querySelectorAll('.doc-host:not([hidden]) .body-ed table')].find((x) => x.textContent.includes('Ô 9')); return [...t.rows].map((r) => [...r.cells].map((c) => c.textContent)); });
  expect.equal(lastRows.length, 4, 'Tab ở ô cuối thêm hàng thứ tư');
  expect.deepEqual(lastRows[0], ['Ô 1', 'Ô 2', 'Ô 3']); expect.equal(lastRows[3][0], 'Hàng mới');

  step('Định dạng chữ Ctrl+B/I/U trên một từ của đoạn nội dung');
  await page.evaluate(() => {
    const ed = document.querySelector('.doc-host:not([hidden]) .body-ed'); const p = [...ed.querySelectorAll('p, li')].find((e) => e.textContent.startsWith('Đoạn mới thứ nhất'));
    const t = document.createTreeWalker(p, NodeFilter.SHOW_TEXT).nextNode(); const r = document.createRange(); r.setStart(t, 0); r.setEnd(t, 4); ed.focus(); getSelection().removeAllRanges(); getSelection().addRange(r);
  });
  for (const k of ['KeyB', 'KeyI', 'KeyU']) await page.keyboard.press('ControlOrMeta+' + k);
  const fmt = await page.evaluate(() => { const r = getSelection().getRangeAt(0); let n = r.startContainer; if (n.nodeType === 3) n = n.parentElement; const cs = getComputedStyle(n); let u = false; for (let x = n; x && !/^(P|LI)$/.test(x.tagName); x = x.parentElement) if (getComputedStyle(x).textDecorationLine.includes('underline')) u = true; return { b: +cs.fontWeight >= 600, i: cs.fontStyle === 'italic', u, sel: getSelection().toString() }; });
  expect.deepEqual(fmt, { b: true, i: true, u: true, sel: 'Đoạn' }, 'đậm/nghiêng/gạch chân giữ vùng chọn');

  step('Ctrl+Enter ngắt trang → đề mục sang đầu trang mới');
  const pb0 = await pages();
  expect.ok(await caret(/^Chương 7\. Đề mục thêm/, true));
  await page.keyboard.press('ControlOrMeta+Enter');
  await W.settle(page, 1200);
  const pb1 = await pages();
  expect.ok(pb1 >= pb0, `ngắt trang: ${pb0} → ${pb1}`);
  const onNew = await page.evaluate(() => { const h = [...document.querySelectorAll('.doc-host:not([hidden]) .body-ed h1')].find((e) => /Chương 7/.test(e.textContent)); const sheets = [...document.querySelectorAll('.doc-host:not([hidden]) .body-sec .sheet')]; const y = h.getBoundingClientRect().top; const i = sheets.findIndex((s) => { const b = s.getBoundingClientRect(); return y >= b.top && y < b.bottom; }); const b = sheets[i].getBoundingClientRect(); return y - b.top; });
  expect.ok(onNew < 140, 'đề mục sau ngắt trang nằm đầu trang mới, cách mép trên ' + onNew);

  step('Lưu DOCX → python-docx: đề mục mới là Heading 1, chữ đã thay, bảng mới, danh sách gạch đầu dòng/đánh số có numPr, ngắt trang');
  const saved = await W.saveDocx(page, join(dir, '05-tong-hop-van-hanh.docx'));
  const r = JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json, docx
from docx.oxml.ns import qn
d = docx.Document(sys.argv[1])
P = d.paragraphs
def find(s): return next((p for p in P if p.text.startswith(s) and not p.style.name.lower().startswith('toc')), None)
h = find('Chương 7.')
li = [find(s) for s in ('Đoạn mới thứ nhất', 'Ý con cấp hai', 'Bước một', 'Bước hai')]
def num(p):
    n = p._p.pPr.numPr if p is not None and p._p.pPr is not None else None
    return None if n is None else [n.numId.val, n.ilvl.val if n.ilvl is not None else 0]
txt = '\\n'.join(p.text for p in P)
br = sum(1 for p in P for b in p._p.iter(qn('w:br')) if b.get(qn('w:type')) == 'page') + sum(1 for p in P if p._p.pPr is not None and p._p.pPr.find(qn('w:pageBreakBefore')) is not None)
t = next((t for t in d.tables if t.cell(0, 0).text == 'Ô 1'), None)
print(json.dumps({'h': h.style.name if h else None, 'old': txt.count('Ý 1:'), 'new': txt.count('Ý thứ nhất:'), 'nums': [num(p) for p in li], 'rows': len(t.rows) if t else 0, 'br': br, 'typed': 'Câu gõ thêm khi vận hành thử.' in txt}))
`, saved]).toString());
  expect.equal(r.h, 'Heading 1', 'đề mục mới ghi kiểu Heading 1');
  expect.equal(r.old, 0); expect.equal(r.new, n1);
  expect.equal(r.rows, 4, 'bảng mới 4 hàng');
  expect.ok(r.typed, 'câu đã gõ có trong tệp lưu');
  expect.ok(r.nums[0] && r.nums[1] && r.nums[0][0] === r.nums[1][0] && r.nums[1][1] === 0, 'gạch đầu dòng: ' + JSON.stringify(r.nums));
  expect.ok(r.nums[2] && r.nums[3] && r.nums[2][0] === r.nums[3][0] && r.nums[2][0] !== r.nums[0][0], 'đánh số cùng một danh sách, khác danh sách gạch đầu dòng: ' + JSON.stringify(r.nums));
  expect.ok(r.br >= 1, 'có ngắt trang');
  expect.deepEqual(errs, [], 'lỗi JavaScript khi vận hành');
};
