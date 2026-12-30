const { kit } = require('./lib/focus.cjs');
// Góp ý 31/12/2026 05:00: chạm đúp chọn chữ rồi giữ, kéo dời sang chỗ khác; nhả tay thì chỉ dời, không được hiện bảng lệnh hay dòng lệnh nhỏ
module.exports = async ({ page, baseURL, expect, step }) => {
  const { p, errs, H, T } = await kit({ page, baseURL });
  await p.goto(baseURL + '?ff=phone#writer'); await p.waitForSelector('.body-ed'); await p.waitForTimeout(800);
  const at = (t) => p.evaluate((t) => { for (const e of document.querySelectorAll('.body-ed p, .body-ed li')) { const w = document.createTreeWalker(e, 4); let n; while ((n = w.nextNode())) { const i = n.data.indexOf(t); if (i < 0) continue; e.scrollIntoView({ block: 'center' }); const g = document.createRange(); g.setStart(n, i); g.setEnd(n, i + t.length); const r = g.getBoundingClientRect(); return [r.left + r.width / 2, r.top + r.height / 2]; } } }, t);
  const menu = () => p.evaluate(() => [document.body.innerText.includes('Sao chép'), getComputedStyle(document.querySelector('.sel-bar')).display !== 'none']);
  const a = await at('thương hiệu'); for (let i = 0; i < 2; i++) { await T('touchStart', [a]); await p.waitForTimeout(40); await T('touchEnd', []); await p.waitForTimeout(80); } await p.waitForTimeout(500); step('chạm đúp: chỉ có dòng lệnh nhỏ'); expect.deepEqual(await menu(), [false, true]);
  // kéo dời: Chrome Android phát dragstart … drop … dragend rồi contextmenu; ở đây phát lại đúng chuỗi đó
  await T('touchStart', [a]); await p.waitForTimeout(700);
  await p.evaluate(([x, y]) => { const el = document.elementFromPoint(x, y), dt = new DataTransfer(); window.__dt = dt; el.dispatchEvent(new DragEvent('dragstart', { bubbles: true, cancelable: true, dataTransfer: dt, clientX: x, clientY: y })); }, a);
  await T('touchCancel', []); await p.waitForTimeout(1500); step('đang kéo dời: không có gì che'); expect.deepEqual(await menu(), [false, false]);
  const b = await p.evaluate(() => { const e = [...document.querySelectorAll('.body-ed p')].find(e => /Tập trung các/.test(e.textContent)), r = e.getBoundingClientRect(); return [r.left + 5, r.top + 8]; });
  await p.evaluate(([x, y]) => { const el = document.elementFromPoint(x, y); for (const t of ['dragover', 'drop']) el.dispatchEvent(new DragEvent(t, { bubbles: true, cancelable: true, dataTransfer: window.__dt, clientX: x, clientY: y })); document.querySelector('.body-ed').dispatchEvent(new DragEvent('dragend', { bubbles: true })); }, b);
  const cd = await p.context().newCDPSession(p), ctx = async () => { for (const type of ['mousePressed', 'mouseReleased']) await cd.send('Input.dispatchMouseEvent', { type, x: b[0] + 30, y: b[1], button: 'right', clickCount: 1 }); await p.waitForTimeout(350); };
  step('nhả tay: Android tự phát lệnh mở menu, phải bỏ qua'); await ctx(); expect.deepEqual(await menu(), [false, false]);
  await p.waitForTimeout(1500); expect.deepEqual(await menu(), [false, false], 'về sau cũng không tự hiện');
  step('hết cú kéo thì chuột phải vẫn mở bảng lệnh'); await ctx(); expect.equal((await menu())[0], true);
  expect.deepEqual(errs, []);
};
