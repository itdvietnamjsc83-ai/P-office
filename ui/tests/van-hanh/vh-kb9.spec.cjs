/* Sổ kịch bản vận hành thử (31/12/2026), ca P0 chép dán giữa các phần mềm: KB-039 vùng Sheet sang Writer rồi Slide (bản dán tĩnh, chép lại sau khi sửa nguồn),
   KB-208 vùng chép từ Excel (HTML kiểu Excel) dán vào Sheet rồi sang Writer. */
const kb = require('./lib/kb.cjs'), ks = require('./lib/kbs.cjs'), kw = require('./lib/kbw.cjs'), kp = require('./lib/kbp.cjs');
const READY = { Writer: '.body-ed', Sheet: 'td[data-a]', Slide: '.slide-stage .slide' };
const add = async (t, app) => { const { page, H } = t; await page.click('.doc-tabs .doc-add'); await page.waitForTimeout(150); await page.locator('.dt-menu button, .pop-menu button, .menu button').filter({ hasText: new RegExp(app, 'i') }).first().click(); await page.waitForSelector(H + ' ' + READY[app]); await page.waitForTimeout(300); };
const go = async (t, i) => { await t.page.locator('.doc-tabs .doc-tab:not(.home)').nth(i).click(); await t.page.waitForTimeout(250); };
const cells = (page, sel) => page.$$eval(sel, (ts) => ts.map((tb) => [...tb.querySelectorAll('tr')].map((r) => [...r.children].map((c) => c.innerText.trim()))));
module.exports = kb({
  KB039: async (t) => {
    const { page } = t, s = ks(t), w = kw(t), p = kp(t); await t.go('sheet');
    await s.rows('B', 1, [['Hạng mục', 'SL', 'Đơn giá', 'Thành tiền'], ['Cát', '2', '5', '=C2*D2'], ['Đá', '3', '4', '=C3*D3'], ['Xi măng', '1', '7', '=C4*D4'], ['Thép', '4', '2', '=C5*D5']]);
    await s.go('B1:E5'); await page.keyboard.press('Control+c'); await t.wait(300);
    await add(t, 'Writer'); await page.locator(w.E).click(); await page.keyboard.press('Control+v'); await w.settle(400);
    await add(t, 'Slide'); await p.empty(); await page.keyboard.press('Control+v'); await t.wait(500);
    await go(t, 0); await s.put('D2', '8'); t.ok((await s.txt('E2')) === '16', 'Sheet: E2 thành 16', await s.txt('E2'));
    await s.go('B1:E5'); await page.keyboard.press('Control+c'); await t.wait(300);
    await go(t, 1); await page.locator(w.E).click(); await w.key('Control+End', 'Enter', 'Control+Enter'); await page.keyboard.press('Control+v'); await w.settle(500);
    const wt = await cells(page, w.E + ' table'); t.note(JSON.stringify(wt).slice(0, 300));
    t.ok(wt.length === 2 && wt.every((x) => x.length === 5 && x.every((r) => r.length === 4)), 'Writer: hai bảng, mỗi bảng 5 hàng × 4 cột', wt.map((x) => x.length + 'x' + x[0]?.length));
    t.ok(wt[0]?.[1]?.[3] === '10' && wt[1]?.[1]?.[3] === '16', 'Writer: bản dán cũ giữ 10, bản mới 16', [wt[0]?.[1]?.[3], wt[1]?.[1]?.[3]]);
    t.ok(wt[0]?.[0]?.join('|') === 'Hạng mục|SL|Đơn giá|Thành tiền' && wt[1]?.[4]?.join('|') === 'Thép|4|2|8', 'đủ chữ có dấu, đúng thứ tự', [wt[0]?.[0], wt[1]?.[4]]);
    await go(t, 2); await page.keyboard.press('Control+m'); await t.wait(250); await p.empty(); await page.keyboard.press('Control+v'); await t.wait(500);
    const st = []; for (const i of [1, 2]) { await p.pick(i); await t.wait(250); st.push(...(await cells(page, p.ST + ' table'))); } t.note(JSON.stringify(st).slice(0, 300));
    t.ok(st.length === 2 && st.every((x) => x.length === 5 && x.every((r) => r.length === 4)), 'Slide: mỗi trang một bảng 5 × 4', st.map((x) => x.length + 'x' + x[0]?.length));
    t.ok(st[0]?.[1]?.[3] === '10' && st[1]?.[1]?.[3] === '16', 'Slide: trang 1 giữ 10, trang 2 có 16', [st[0]?.[1]?.[3], st[1]?.[1]?.[3]]); await t.shot('-s');
  },
  KB208: async (t) => {
    const { page, H } = t, s = ks(t), w = kw(t); await t.go('sheet');
    const v = [['Mã', 'Tên', 'Tiền'], ['A01', 'Cống tròn', '1.250.000'], ['A02', 'Rãnh dọc', '980.000'], ['A03', 'Tường chắn', '2.400.500']];
    const html = `<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><head><meta name=ProgId content=Excel.Sheet><meta name=Generator content="Microsoft Excel 15"><style>.xl65{mso-number-format:"\\#\\,\\#\\#0";}</style></head><body><table border=0 cellpadding=0 cellspacing=0 width=300><col width=64 span=3>${v.map((r, i) => `<tr height=20><td height=20${i ? '' : ' style="font-weight:700"'}>${r[0]}</td><td>${r[1]}</td><td${i ? ' class=xl65 align=right x:num="' + r[2].replace(/\./g, '') + '"' : ''}>${r[2]}</td></tr>`).join('')}</table></body></html>`;
    const plain = v.map((r) => r.join('\t')).join('\r\n') + '\r\n';
    await page.evaluate(async ([h, p]) => navigator.clipboard.write([new ClipboardItem({ 'text/html': new Blob([h], { type: 'text/html' }), 'text/plain': new Blob([p], { type: 'text/plain' }) })]), [html, plain]);
    await s.go('A1'); await page.keyboard.press('Control+v'); await t.wait(400);
    const got = []; for (let r = 1; r <= 4; r++) for (const c of 'ABC') got.push(await s.see(c + r));
    t.ok(got.join('|') === v.flat().join('|'), 'Sheet: đủ 12 ô đúng thứ tự', got); t.ok((await s.raw('C2')) === '1250000', 'C2 là số', await s.raw('C2'));
    t.ok((await s.see('D1')) === '' && (await s.see('A5')) === '', 'không lấn sang D, hàng 5');
    await s.go('A1:C4'); await page.keyboard.press('Control+c'); await t.wait(300); await add(t, 'Writer'); await page.locator(w.E).click(); await page.keyboard.press('Control+v'); await w.settle(400);
    const wt = (await cells(page, w.E + ' table'))[0] ?? []; t.ok(wt.flat().join('|') === v.flat().join('|') && wt.length === 4 && wt.every((r) => r.length === 3), 'Writer: bảng 4 × 3 đúng 12 ô theo thứ tự', wt);
  },
});
