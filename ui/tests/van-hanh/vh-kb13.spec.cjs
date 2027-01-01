/* Sổ kịch bản vận hành thử (31/12/2026), KB-016, KB-397 (C24, duyệt 1/1/2027): bản Mac một hàng – dải tab chừa chỗ ba nút cửa sổ của macOS ở đầu,
   toàn màn hình thì bỏ chỗ chừa; bốn tab tên dài vẫn một hàng, tên không lặp, tab không đè vùng ba nút. Ba nút thật do vỏ Tauri vẽ, chỉ thử được trên máy Mac. */
const kb = require('./lib/kb.cjs');
module.exports = kb({
  KB397: async (t) => {
    const { page } = t; await page.addInitScript(() => addEventListener('DOMContentLoaded', () => { document.documentElement.classList.add('mac-tl'); document.documentElement.style.setProperty('--mac-tl', '80px'); }));
    await t.go('writer'); for (let i = 0; i < 3; i++) { await page.click('.doc-tabs .doc-add'); await page.waitForTimeout(150); await page.locator('.dt-menu button, .pop-menu button, .menu button').filter({ hasText: /Writer/i }).first().click(); await page.waitForTimeout(400); }
    const st = () => page.evaluate(() => { const bar = document.querySelector('.doc-tabs').getBoundingClientRect(), tabs = [...document.querySelectorAll('.doc-tab')].map((e) => e.getBoundingClientRect()); return { h: bar.height, first: tabs[0].left - bar.left, rows: Math.max(...tabs.map((r) => r.top)) - Math.min(...tabs.map((r) => r.top)) < 8 ? 1 : 2, n: tabs.length, names: [...document.querySelectorAll('.doc-tab .dt-name')].map((e) => e.textContent) }; });
    const a = await st(); t.note(JSON.stringify(a));
    t.ok(a.first >= 80, 'tab đầu nằm sau vùng ba nút (≥ 80 điểm ảnh)', a.first); t.ok(a.rows === 1 && a.h <= 40, 'một hàng tab', [a.rows, a.h]); t.ok(new Set(a.names).size === a.names.length, 'tên tab không lặp', a.names);
    await page.evaluate(() => document.documentElement.classList.add('mac-fs')); const b = await st(); t.ok(b.first < 20, 'toàn màn hình: dải tab sát lề trái', b.first);
    await page.setViewportSize({ width: 900, height: 700 }); await page.evaluate(() => document.documentElement.classList.remove('mac-fs')); await t.wait(200); const c = await st(); t.ok(c.first >= 80 && c.rows === 1, 'cửa sổ hẹp vẫn chừa chỗ và một hàng', c); await t.shot('-m');
  },
});
