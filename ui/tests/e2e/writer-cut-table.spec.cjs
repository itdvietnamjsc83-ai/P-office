/* W142 (28/12/2026 15:00): Cắt phải cắt được cả bảng, trọn hàng, trọn cột như Word (trước chỉ mất chữ trong ô); một phần bảng thì chỉ cắt nội dung.
   Dán lại ra đúng bảng/hàng/cột; Hoàn tác một bước; bôi đen chữ lẫn bảng rồi cắt thì mất hết. */
const { clipContext } = require('./lib/mac-clip.cjs');
module.exports = async ({ page, browser, baseURL, expect, step }) => {
  const ctx = await clipContext(browser, baseURL), p = await ctx.newPage(); void page;
  await p.goto(baseURL + '#writer'); await p.waitForSelector('.body-ed p'); await p.waitForTimeout(500);
  const H = '.doc-host:not([hidden])';
  await p.evaluate((H) => { const ed = document.querySelector(H + ' .body-ed'); ed.focus(); ed.innerHTML = '<p>Trước bảng</p><p>x</p><p>Sau bảng</p>'; const r = document.createRange(); r.selectNodeContents(ed.children[1]); const s = getSelection(); s.removeAllRanges(); s.addRange(r);
    document.execCommand('insertHTML', false, '<table style="width:100%;border-collapse:collapse"><tbody>' + [1, 2, 3, 4].map((r) => '<tr>' + 'ABC'.split('').map((c) => `<td style="border:1px solid #000"><p>${c}${r}</p></td>`).join('') + '</tr>').join('') + '</tbody></table>'); }, H); await p.waitForTimeout(400);
  const tab = () => p.evaluate((H) => { const t = document.querySelector(H + ' .body-ed table'); return t ? [...t.rows].map((r) => [...r.cells].map((c) => c.textContent.replace(/\u200b/g, '').trim()).join(' ')).join('|') : 'không bảng'; }, H);
  const text = () => p.evaluate((H) => document.querySelector(H + ' .body-ed').innerText.replace(/\u200b/g, '').replace(/\s+/g, ' ').trim(), H);
  const cell = (r, i) => p.locator(`${H} .body-ed table tr`).nth(r).locator('td').nth(i);
  const pick = async (a, b) => { await cell(...a).click(); await p.keyboard.down('Shift'); await cell(...b).click(); await p.keyboard.up('Shift'); await p.waitForTimeout(80); };
  const cut = async (how) => { if (how === 'phím') await p.keyboard.press('ControlOrMeta+x'); else if (how === 'menu') { await p.locator(`${H} td.tsel`).first().click({ button: 'right' }); await p.locator('[role=menu] >> text="Cắt"').first().click(); } else { await p.click(`${H} nav.tabs button.tab:text-is("Trang đầu")`); await p.locator(`${H} .ribbon button[title^="Cắt"]`).first().click(); } await p.waitForTimeout(250); };
  const undo = async () => { await p.keyboard.press('ControlOrMeta+z'); await p.waitForTimeout(250); };
  const all = 'A1 B1 C1|A2 B2 C2|A3 B3 C3|A4 B4 C4'; expect.equal(await tab(), all);

  for (const how of ['phím', 'menu', 'thanh lệnh']) {
    step(`Chọn cả bảng, Cắt bằng ${how}: bảng mất hẳn; dán ra đúng bảng; Hoàn tác trả lại`);
    await pick([0, 0], [3, 2]); await cut(how); expect.equal(await tab(), 'không bảng'); expect.equal(await text(), 'Trước bảng Sau bảng');
    await p.keyboard.press('ControlOrMeta+v'); await p.waitForTimeout(300); expect.equal(await tab(), all, 'dán lại đúng chỗ'); expect.equal((await text()).startsWith('Trước bảng A1'), true);
    await undo(); expect.equal(await tab(), 'không bảng', 'hoàn tác dán'); await undo(); expect.equal(await tab(), all, 'hoàn tác cắt');
  }
  step('Chọn trọn hai hàng: Cắt mất cả hàng, dán thành hàng mới');
  await pick([1, 0], [2, 2]); await cut('phím'); expect.equal(await tab(), 'A1 B1 C1|A4 B4 C4');
  await cell(0, 0).click(); await p.keyboard.press('ControlOrMeta+v'); await p.waitForTimeout(250); expect.equal(await tab(), 'A2 B2 C2|A3 B3 C3|A1 B1 C1|A4 B4 C4'); await undo(); await undo(); expect.equal(await tab(), all);
  step('Chọn trọn một cột: Cắt mất cả cột, dán thành cột mới bên trái ô có con trỏ');
  await pick([0, 2], [3, 2]); await cut('phím'); expect.equal(await tab(), 'A1 B1|A2 B2|A3 B3|A4 B4');
  await cell(1, 0).click(); await p.keyboard.press('ControlOrMeta+v'); await p.waitForTimeout(250); expect.equal(await tab(), 'C1 A1 B1|C2 A2 B2|C3 A3 B3|C4 A4 B4'); await undo(); await undo(); expect.equal(await tab(), all);
  step('Chọn một phần bảng: chỉ cắt nội dung, ô còn nguyên');
  await pick([1, 0], [2, 1]); await cut('phím'); expect.equal(await tab(), 'A1 B1 C1|  C2|  C3|A4 B4 C4'); await undo(); expect.equal(await tab(), all);
  step('Bôi đen từ chữ trước bảng tới chữ sau bảng rồi Cắt: mất cả chữ lẫn bảng; dán lại đủ');
  await p.evaluate((H) => { const ed = document.querySelector(H + ' .body-ed'), ps = [...ed.children].filter((x) => x.tagName === 'P'); const a = ps.find((x) => /Trước/.test(x.textContent)), b = ps.find((x) => /Sau/.test(x.textContent)), T = (x) => document.createTreeWalker(x, 4).nextNode(); getSelection().setBaseAndExtent(T(a), 0, T(b), 3); }, H); await p.waitForTimeout(150);
  await cut('phím'); expect.equal(await tab(), 'không bảng'); expect.equal(await text(), 'bảng'); await p.keyboard.press('ControlOrMeta+v'); await p.waitForTimeout(300); expect.equal(await tab(), all);
  await ctx.close();
};
