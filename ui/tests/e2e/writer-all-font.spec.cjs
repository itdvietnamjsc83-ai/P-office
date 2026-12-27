/* Góp ý 27/12/2026 21:36: "bản MAC khi chọn cả văn bản (bôi đen cả văn bản) để thay đổi font thì phần mềm bị treo" (W126).
   Tài liệu khoảng 170 trang: Ctrl+A rồi đổi phông, cỡ chữ, màu, hoàn tác. In thời gian từng lệnh và quãng đứng máy dài nhất để so giữa các máy;
   trên máy Mac in thêm số mảnh ảnh đang giữ; PO_SAMPLE=1 thì lấy mẫu chỗ trình duyệt đang bận (làm số đo chậm đi nhiều lần).
   Trước mỗi lượt dàn lại cả tài liệu dài phải có thông báo "Đang dàn lại trang…", xong thì tự mất. */
const { join } = require('node:path');
const { execFileSync, execSync, spawn } = require('node:child_process');
const W = require('./lib/wedit.cjs');
const mac = process.platform === 'darwin', probe = mac && !!process.env.PO_SAMPLE;
const sh = (c) => { try { return execSync(c, { maxBuffer: 1 << 28 }).toString(); } catch { return ''; } };
const surfaces = () => (mac ? +(/IOSurface = (\d+)/.exec(sh('ioclasscount IOSurface'))?.[1] ?? 0) : 0);
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  await page.setViewportSize({ width: 1440, height: 860 });
  const f = join(out, 'all-font.docx');
  execFileSync('python3', ['-I', join(fixtures, 'make_long_text.py'), f, '42'], { timeout: 200000 });
  await W.openDocx(page, baseURL, f, /./); await W.settle(page, 1500);
  const H = '.doc-host:not([hidden])', pages = () => page.$$eval(`${H} .body-sec > .sheet`, (a) => a.length);
  await page.evaluate(() => { window.__busy = 0; new MutationObserver((r) => r.forEach((q) => q.addedNodes.forEach((n) => { if (n.className === 'work-busy') window.__busy++; }))).observe(document.body, { childList: true, subtree: true }); });
  await page.evaluate(() => { window.__gap = 0; let t = performance.now(); setInterval(() => { const n = performance.now(); window.__gap = Math.max(window.__gap, n - t); t = n; }, 20); });
  /** chạy một lệnh rồi chờ tới khi trình duyệt vẽ xong và rảnh trở lại */
  const run = async (name, fn) => {
    const file = join(out, 'sample.txt'); let sp = null;
    if (probe) { const pid = sh('pgrep -f WebKit.WebContent').trim().split('\n').pop(); sp = pid ? spawn('sample', [pid, '6', '-file', file], { stdio: 'ignore' }) : null; await page.waitForTimeout(300); }
    await page.evaluate(() => { window.__gap = 0; window.__busy = 0; });
    const t = Date.now(); await fn(); const call = Date.now() - t; await W.settle(page, 400);
    for (let i = 0, ok = 0; i < 400 && ok < 3; i++) { const q = Date.now(); await page.evaluate(() => new Promise((r) => requestAnimationFrame(() => setTimeout(r, 0)))); ok = Date.now() - q < 200 ? ok + 1 : 0; await page.waitForTimeout(60); }
    const all = Date.now() - t, gap = Math.round(await page.evaluate(() => window.__gap));
    console.log(`      ${name}: ${all} ms (lệnh ${call}), đứng lâu nhất ${gap} ms, ${await pages()} trang${mac ? ', mảnh ảnh ' + surfaces() : ''}`);
    if (sp && all > 4000) { if (sp.exitCode === null) await new Promise((r) => sp.once('exit', r)); console.log((sh(`cat '${file}'`).split('Sort by top of stack')[1] ?? '').split('\n').slice(0, 22).join('\n')); }
    const [busy, left] = await page.evaluate(() => [window.__busy, document.querySelectorAll('.work-busy').length]);
    expect.equal(left, 0, name + ': thông báo còn đứng'); return { all, gap, busy };
  };
  const fonts = () => page.evaluate((H) => { const c = {}; for (const p of document.querySelectorAll(H + ' .body-ed p')) { const w = document.createTreeWalker(p, 4); let t; while ((t = w.nextNode()) && !t.data.trim()); if (t && !t.parentElement.closest('.wsh, .toc')) { const k = getComputedStyle(t.parentElement).fontFamily.split(',')[0].replace(/"/g, ''); c[k] = (c[k] || 0) + 1; } } return Object.keys(c); }, H);
  const font = page.locator(`${H} select[aria-label="Phông chữ"]`).first();
  const n = await pages(); console.log(`      tài liệu ${n} trang${mac ? ', mảnh ảnh ' + surfaces() : ''}`);
  await page.evaluate((H) => document.querySelector(H + ' .body-ed').focus({ preventScroll: true }), H);
  const res = [];
  step('Chọn cả văn bản'); res.push(await run('Ctrl+A', () => page.keyboard.press('ControlOrMeta+a')));
  step('Đổi phông hai lần liên tiếp: mọi đoạn nhận phông mới');
  res.push(await run('Arial', () => font.selectOption('Arial'))); expect.deepEqual(await fonts(), ['Arial']);
  const list = await font.locator('option').evaluateAll((o) => o.map((x) => x.value)), f2 = ['Tahoma', 'Calibri', 'Cambria', 'Verdana', 'DejaVu Sans'].find((x) => list.includes(x)); // máy không cài Tahoma thì lấy phông khác
  res.push(await run(f2, () => font.selectOption(f2))); expect.deepEqual(await fonts(), [f2]);
  step('Hoàn tác hai bước: số trang như lúc mở');
  const undo = page.locator(`${H} .qat button[title^="Hoàn tác"]`);
  res.push(await run('Hoàn tác', () => undo.click())); expect.deepEqual(await fonts(), ['Arial']);
  res.push(await run('Hoàn tác', () => undo.click())); expect.equal(await pages(), n);
  expect.equal(res[0].busy, 0, 'chỉ chọn cả văn bản thì không báo'); expect.ok(res.slice(1).every((x) => x.busy === 1), 'mỗi lệnh dàn lại cả tài liệu báo một lần: ' + JSON.stringify(res));
  step('Gõ chữ ở tài liệu dài: không hiện thông báo');
  await page.locator(`${H} .body-ed > p`).nth(3).click(); expect.equal((await run('Gõ chữ', () => page.keyboard.type(' thêm'))).busy, 0);
  expect.ok(Math.max(...res.map((x) => x.gap)) < 30000, 'có lệnh đứng quá lâu: ' + JSON.stringify(res));
};
