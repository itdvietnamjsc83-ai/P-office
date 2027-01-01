/* 31/12/2026 (sổ vận hành thử KB-458 và phần rà thêm) – không được mất chữ đang gõ dở:
   - Slide, Sheet: con trỏ còn trong khung chữ hoặc trong ô mà bấm Lưu, Ctrl+S, F12 thì chữ vừa gõ phải vào tệp, và gõ tiếp được;
   - đang gõ dở mà đóng thẻ thì phải hỏi lưu, chọn Lưu thì đủ chữ;
   - xóa hoặc cắt hết chữ trong hình đọc từ tệp rồi lưu thì chữ cũ không còn trong tệp, hình vẫn còn. */
const { join } = require('node:path'); const { suite, H } = require('../kich-ban/lib/ka.cjs');
const F = (n) => join(__dirname, '../fixtures/compat', n), SL = /ppt\/slides\/slide\d+\.xml$/, SH = /xl\/(sharedStrings|worksheets\/sheet\d+)\.xml$/;
const X = 'a/x01.xlsx', P = 'a/p02.pptx', WORD = 'Hình 2';
const cell = async (m) => { await m.unlock(); const c = await m.cell('H12'); if (m.man === 'dex') await m.p.mouse.click(c.x, c.y); else await m.tapXY(c.x, c.y); await m.p.keyboard.type('DANGGO'); };
const shape = async (m) => { await m.unlock(); const a = await m.at(WORD, { sel: '.slide-stage' }); if (m.man === 'dex') await m.p.mouse.dblclick(a.x, a.y); else await m.tapXY(a.x, a.y, 2); await m.p.keyboard.press('End'); };
const all = async (t, m, k, re) => Object.values(await t.xml(await m.disk(k), re)).join('');
module.exports = suite({
  luu: async (t) => { for (const [man, how] of [['ngoai', 'nut'], ['trong', 'nut'], ['dex', 'ctrl-s'], ['trong', 'f12']]) {
    const go = async (m, k) => { if (how === 'nut') return void (await m.save()); if (how === 'f12') return void (await m.saveAs(k)); await m.p.keyboard.press('Control+s'); await m.wait(1200); };
    let m = await t.may(man, { [X]: F('x01_kieu_du_lieu.xlsx') }); await m.open(X); await cell(m); await go(m, X); t.ok((await all(t, m, X, SH)).includes('DANGGO'), `Sheet ${man} ${how}`);
    m = await t.may(man, { [P]: F('p02_hinh_khoi.pptx') }); await m.open(P); await shape(m); await m.p.keyboard.type('DANGGO'); await go(m, P); t.ok((await all(t, m, P, SL)).includes('DANGGO'), `Slide ${man} ${how}`);
    await m.p.keyboard.type('NUA'); t.ok(await m.p.evaluate((H) => document.querySelector(H + '.slide-stage').innerText.includes('DANGGONUA'), H), `Slide ${man} ${how}: gõ tiếp được`);
  } },
  dong: async (t) => { for (const man of ['trong', 'dex']) for (const [k, f, go, re] of [[X, 'x01_kieu_du_lieu.xlsx', cell, SH], [P, 'p02_hinh_khoi.pptx', async (m) => { await shape(m); await m.p.keyboard.type('DANGGO'); }, SL]]) {
    const m = await t.may(man, { [k]: F(f) }); await m.open(k); await go(m); await m.p.locator('.doc-tab.on').locator('button, .x, .dt-x').first().tap(); await m.wait(700);
    const b = m.p.locator('[role=dialog] button:visible, .dlg button:visible', { hasText: /^Lưu$/ }).first(); if (!t.ok(await b.count() > 0, `${man} ${k}: hỏi lưu`)) continue; await b.tap(); await m.wait(1800); t.ok((await all(t, m, k, re)).includes('DANGGO'), `${man} ${k}: đủ chữ`);
  } },
  xoa: async (t) => { for (const how of ['Delete', 'Cắt']) { const m = await t.may('trong', { [P]: F('p02_hinh_khoi.pptx') }), n = (s) => s.split('<p:sp>').length; const x0 = Object.values(await t.xml(t.file(F('p02_hinh_khoi.pptx')), SL)).join(''); await m.open(P); await shape(m); await m.p.keyboard.press('Control+a'); if (how === 'Cắt') { await m.cmd('Trang đầu', 'Cắt'); await m.closeSheet(); } else await m.p.keyboard.press('Delete'); await m.save(); const x = await all(t, m, P, SL); t.ok(!x.includes(WORD) && n(x) === n(x0), how + ': chữ cũ hết, đủ hình', [n(x), n(x0)]); } },
});
