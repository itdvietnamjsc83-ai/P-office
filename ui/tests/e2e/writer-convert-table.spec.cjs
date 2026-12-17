/* L1 (P2): Chuyển văn bản thành bảng / Chuyển bảng thành văn bản như Word cho Windows:
   hộp thoại dò dấu phân cách (Tab/Dấu phẩy/Đoạn văn/Khác), số cột tự dò, số hàng tự tính, Tự khớp,
   giữ định dạng ký tự, chọn cả bảng sau khi chuyển (tab Bố cục bảng hiện), Hoàn tác/Làm lại,
   tách danh sách khi chuyển mục giữa danh sách, lưu DOCX đọc lại bằng python-docx. */
const { execFileSync } = require('node:child_process');
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.goto(baseURL + '#writer');
  await page.waitForSelector('.body-ed');
  const TAB = '<span class="tabst none" contenteditable="false" style="width:36px">&nbsp;</span>';
  await page.evaluate((TAB) => {
    const ed = document.querySelector('.body-ed');
    ed.innerHTML = `<p id="a">Tên${TAB}Tuổi${TAB}Quê</p><p id="b"><b>An</b>${TAB}30${TAB}Hà Nội</p><p id="c">Bình${TAB}25${TAB}<span style="color: rgb(192, 0, 0);">Huế</span></p>`
      + '<p id="e">Táo, 10, đỏ</p><p id="f">Lê, 5, vàng</p>'
      + '<ul id="u"><li>Một</li><li id="m">Hai\tba</li><li>Bốn</li></ul><p id="z">Đoạn cuối</p>';
    ed.dispatchEvent(new Event('input', { bubbles: true }));
  }, TAB);
  await page.waitForTimeout(400);
  /** bôi đen từ đầu đoạn s0 tới cuối đoạn s1 */
  const selParas = (s0, s1) => page.evaluate(([s0, s1]) => {
    const a = document.querySelector(s0), b = document.querySelector(s1); a.closest('[contenteditable]').focus();
    const r = document.createRange(); r.setStart(a, 0); r.setEnd(b, b.childNodes.length);
    const s = getSelection(); s.removeAllRanges(); s.addRange(r);
  }, [s0, s1]);
  const openT2T = async () => {
    await page.click('nav.tabs button.tab:text-is("Chèn")');
    await page.click('.ribbon button[title="Bảng – tùy chọn"]');
    await page.click('.pop-menu button:has-text("Chuyển văn bản thành bảng…")');
    await page.waitForSelector('.dlg[aria-label="Chuyển văn bản thành bảng"]');
  };
  const dlg = '.dlg[aria-label="Chuyển văn bản thành bảng"]';
  const val = (sel) => page.$eval(sel, (e) => e.value);
  const tableInfo = () => page.evaluate(() => {
    const t = document.querySelector('.body-ed table');
    if (!t) return null;
    return { rows: t.rows.length, cols: Math.max(...[...t.rows].map((r) => r.cells.length)), cells: [...t.rows].map((r) => [...r.cells].map((c) => c.textContent)), cls: t.className,
      bold: !!t.rows[1]?.cells[0]?.querySelector('b'), red: t.rows[2]?.cells[2]?.querySelector('span')?.style.color, sel: t.querySelectorAll('.tsel').length, width: t.style.width, layout: t.style.tableLayout };
  });

  step('Bôi đen 3 đoạn cách nhau bằng tab → hộp thoại dò Tab, 3 cột × 3 hàng, Độ rộng cột cố định Tự động');
  await selParas('#a', '#c');
  await openT2T();
  expect.equal(await val(`${dlg} input[aria-label="Số cột"]`), '3');
  expect.equal(await val(`${dlg} input[aria-label="Số hàng"]`), '3');
  expect.ok(await page.$eval(`${dlg} input[aria-label="Số hàng"]`, (e) => e.disabled), 'Số hàng chỉ để xem như Word');
  const sepChecked = () => page.$eval(dlg, (d) => [...d.querySelectorAll('input[name="t2t-sep"]')].map((x) => (x.checked ? x.parentElement.textContent.trim() : '')).join(''));
  expect.equal(await sepChecked(), 'Tab');
  expect.equal(await val(`${dlg} input[aria-label="Độ rộng cột"]`), 'Tự động');
  step('Đổi dấu phân cách sang Đoạn văn → 1 cột, 3 hàng; về Tab → 3 cột lại');
  await page.click(`${dlg} label:has-text("Đoạn văn") input`);
  expect.equal(await val(`${dlg} input[aria-label="Số cột"]`), '1');
  expect.equal(await val(`${dlg} input[aria-label="Số hàng"]`), '3');
  await page.click(`${dlg} label:has-text("Tab") input`);
  expect.equal(await val(`${dlg} input[aria-label="Số cột"]`), '3');
  await page.click(`${dlg} button:text-is("Đồng ý")`);
  await page.waitForSelector('.body-ed table');
  let ti = await tableInfo();
  expect.deepEqual(ti.cells, [['Tên', 'Tuổi', 'Quê'], ['An', '30', 'Hà Nội'], ['Bình', '25', 'Huế']]);
  expect.ok(ti.bold, 'giữ chữ đậm "An" trong ô');
  expect.equal(ti.red, 'rgb(192, 0, 0)', 'giữ màu chữ "Huế"');
  expect.ok(ti.cls.includes('t-grid'), 'bảng kiểu Lưới thường như Table Grid: ' + ti.cls);
  expect.equal(ti.sel, 9, 'Word chọn cả bảng vừa tạo');
  expect.equal(ti.layout, 'fixed', 'Độ rộng cột cố định');
  expect.equal(await page.$('#a'), null, 'đoạn gốc đã thay bằng bảng');
  // tab ngữ cảnh hiện theo selectionchange (không đồng bộ) – chờ tối đa 3 giây
  expect.ok(await page.waitForSelector('nav.tabs button.tab:text-is("Bố cục bảng")', { timeout: 3000 }).catch(() => null), 'tab ngữ cảnh Bố cục bảng phải hiện');

  step('Ctrl+Z trả lại đoạn văn, Ctrl+Y làm lại bảng');
  await page.evaluate(() => document.querySelector('.body-ed').focus());
  await page.keyboard.press('ControlOrMeta+z');
  await page.waitForTimeout(250);
  expect.equal(await page.$('.body-ed table'), null, 'Hoàn tác phải bỏ bảng');
  expect.equal(await page.$eval('#b', (e) => e.textContent.replace(/ /g, ' ')), 'An 30 Hà Nội');
  await page.keyboard.press('ControlOrMeta+y');
  await page.waitForTimeout(250);
  expect.equal((await tableInfo())?.rows, 3, 'Làm lại phải có bảng');

  step('Bố cục bảng › Chuyển bảng thành văn bản (Tab) → 3 đoạn có 2 tab mỗi đoạn, bôi đen kết quả; Ctrl+Z trả lại bảng');
  await page.evaluate(() => { const c = document.querySelector('.body-ed table td'); const r = document.createRange(); r.selectNodeContents(c); r.collapse(true); const s = getSelection(); s.removeAllRanges(); s.addRange(r); });
  await page.waitForTimeout(100);
  await page.click('nav.tabs button.tab:text-is("Bố cục bảng")');
  await page.click('.ribbon button[title^="Chuyển bảng thành văn bản"]');
  const dlg2 = '.dlg[aria-label="Chuyển bảng thành văn bản"]';
  await page.waitForSelector(dlg2);
  expect.ok(await page.$eval(`${dlg2} label:has-text("Tab") input`, (e) => e.checked), 'mặc định Tab như Word');
  expect.ok(await page.$eval(`${dlg2} input[type=checkbox]`, (e) => e.disabled), 'Chuyển cả bảng lồng chỉ bật với Dấu đoạn');
  await page.click(`${dlg2} button:text-is("Đồng ý")`);
  await page.waitForTimeout(250);
  expect.equal(await page.$('.body-ed table'), null, 'bảng đã thành chữ');
  const paras = await page.evaluate(() => [...document.querySelectorAll('.body-ed > p')].slice(0, 3).map((p) => ({ t: p.textContent.replace(/ /g, '·'), tabs: p.querySelectorAll('.tabst').length, b: !!p.querySelector('b') })));
  expect.deepEqual(paras.map((p) => p.tabs), [2, 2, 2]);
  expect.equal(paras[1].t, 'An·30·Hà Nội');
  expect.ok(paras[1].b, 'giữ chữ đậm khi chuyển về văn bản');
  expect.ok((await page.evaluate(() => getSelection().toString())).includes('Bình'), 'Word bôi đen phần chữ vừa chuyển');
  await page.keyboard.press('ControlOrMeta+z');
  await page.waitForTimeout(250);
  expect.equal((await tableInfo())?.rows, 3, 'Hoàn tác trả lại bảng');

  step('Chuyển bảng thành văn bản bằng Dấu phẩy và Dấu đoạn');
  await page.evaluate(() => { const c = document.querySelector('.body-ed table td'); const r = document.createRange(); r.selectNodeContents(c); r.collapse(true); const s = getSelection(); s.removeAllRanges(); s.addRange(r); });
  await page.click('nav.tabs button.tab:text-is("Bố cục bảng")');
  await page.click('.ribbon button[title^="Chuyển bảng thành văn bản"]');
  await page.click(`${dlg2} label:has-text("Dấu phẩy") input`);
  await page.click(`${dlg2} button:text-is("Đồng ý")`);
  await page.waitForTimeout(200);
  expect.equal(await page.$eval('.body-ed > p', (p) => p.textContent), 'Tên,Tuổi,Quê');
  await page.keyboard.press('ControlOrMeta+z');
  await page.waitForTimeout(250);
  await page.evaluate(() => { const c = document.querySelector('.body-ed table td'); const r = document.createRange(); r.selectNodeContents(c); r.collapse(true); const s = getSelection(); s.removeAllRanges(); s.addRange(r); });
  await page.click('nav.tabs button.tab:text-is("Bố cục bảng")');
  await page.click('.ribbon button[title^="Chuyển bảng thành văn bản"]');
  await page.click(`${dlg2} label:has-text("Dấu đoạn") input`);
  await page.click(`${dlg2} button:text-is("Đồng ý")`);
  await page.waitForTimeout(200);
  const nine = await page.evaluate(() => [...document.querySelectorAll('.body-ed > p')].slice(0, 9).map((p) => p.textContent));
  expect.deepEqual(nine, ['Tên', 'Tuổi', 'Quê', 'An', '30', 'Hà Nội', 'Bình', '25', 'Huế'], 'Dấu đoạn: mỗi ô một đoạn');
  await page.keyboard.press('ControlOrMeta+z');
  await page.waitForTimeout(250);

  step('Đoạn có dấu phẩy → dò Dấu phẩy, 3 cột; đặt 2 cột thì trường thừa tràn sang hàng sau (4 hàng); Tự khớp theo nội dung');
  await selParas('#e', '#f');
  await openT2T();
  expect.equal(await sepChecked(), 'Dấu phẩy');
  expect.equal(await val(`${dlg} input[aria-label="Số cột"]`), '3');
  expect.equal(await val(`${dlg} input[aria-label="Số hàng"]`), '2');
  await page.fill(`${dlg} input[aria-label="Số cột"]`, '2');
  expect.equal(await val(`${dlg} input[aria-label="Số hàng"]`), '4');
  await page.fill(`${dlg} input[aria-label="Số cột"]`, '3');
  await page.click(`${dlg} label:has-text("Tự khớp theo nội dung") input`);
  expect.ok(await page.$eval(`${dlg} input[aria-label="Độ rộng cột"]`, (e) => e.disabled), 'ô độ rộng cột mờ khi không chọn Độ rộng cố định');
  await page.click(`${dlg} button:text-is("Đồng ý")`);
  await page.waitForTimeout(200);
  const t2 = await page.evaluate(() => { const ts = document.querySelectorAll('.body-ed table'); const t = ts[ts.length - 1]; return { cells: [...t.rows].map((r) => [...r.cells].map((c) => c.textContent)), w: t.style.width }; });
  expect.deepEqual(t2.cells, [['Táo', ' 10', ' đỏ'], ['Lê', ' 5', ' vàng']], 'Word không cắt dấu cách sau dấu phẩy');
  expect.equal(t2.w, 'auto', 'Tự khớp theo nội dung');

  step('Bôi đen đến đầu đoạn sau (như bấm ba lần) không kéo đoạn sau vào bảng; mục giữa danh sách → tách danh sách');
  await page.evaluate(() => {
    const m = document.querySelector('#m'), nx = m.nextElementSibling; m.closest('[contenteditable]').focus();
    const r = document.createRange(); r.setStart(m, 0); r.setStart(m.firstChild, 0); r.setEnd(nx.firstChild, 0);
    const s = getSelection(); s.removeAllRanges(); s.addRange(r);
  });
  await openT2T();
  expect.equal(await val(`${dlg} input[aria-label="Số hàng"]`), '1', 'chỉ một đoạn');
  await page.click(`${dlg} button:text-is("Đồng ý")`);
  await page.waitForTimeout(200);
  const lst = await page.evaluate(() => {
    const t = [...document.querySelectorAll('.body-ed table')].find((x) => x.textContent.includes('Hai'));
    return { prev: t.previousElementSibling?.tagName + ':' + t.previousElementSibling?.textContent, next: t.nextElementSibling?.tagName + ':' + t.nextElementSibling?.textContent, cells: [...t.rows[0].cells].map((c) => c.textContent) };
  });
  expect.equal(lst.prev, 'UL:Một');
  expect.equal(lst.next, 'UL:Bốn');
  expect.deepEqual(lst.cells, ['Hai', 'ba'], 'ký tự tab thật cũng là dấu phân cách');

  step('Lưu DOCX: bảng 3×3 có lưới cột, chữ đậm trong ô; python-docx đọc lại');
  await page.evaluate(() => { const p = document.querySelector('#z'); const r = document.createRange(); r.setStart(p.firstChild, 0); r.collapse(true); const s = getSelection(); s.removeAllRanges(); s.addRange(r); p.closest('[contenteditable]').focus(); });
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]);
  const saved = join(out, 'writer-convert-table.docx'); await dl.saveAs(saved);
  const py = `
import sys, docx, json
d = docx.Document(sys.argv[1])
res = []
for t in d.tables:
    res.append({'rows': [[c.text for c in r.cells] for r in t.rows], 'grid': len(t._tbl.tblGrid.findall('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}gridCol')),
                'bold': [r.bold for r in t.rows[1].cells[0].paragraphs[0].runs] if len(t.rows) > 1 else []})
print(json.dumps(res, ensure_ascii=False))`;
  const tabs = JSON.parse(execFileSync('python3', ['-I', '-c', py, saved]).toString());
  expect.equal(tabs.length, 3, 'ba bảng');
  expect.deepEqual(tabs[0].rows, [['Tên', 'Tuổi', 'Quê'], ['An', '30', 'Hà Nội'], ['Bình', '25', 'Huế']]);
  expect.equal(tabs[0].grid, 3);
  expect.ok(tabs[0].bold.includes(true), 'chữ đậm trong ô khi lưu');
  expect.deepEqual(tabs[2].rows, [['Hai', 'ba']]);
};
