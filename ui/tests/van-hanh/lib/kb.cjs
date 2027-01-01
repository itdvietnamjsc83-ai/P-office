// Kịch bản vận hành thử theo danh mục 216 ngữ cảnh (25/12/2026) và các góp ý sau đó.
// Chạy: SPEC_DIR=tests/van-hanh node tests/e2e/run.cjs [vh-w1 …]; D=001+002 chỉ chạy vài tình huống. Chạy hết trước mỗi lần dựng bản.
// Bộ chạy tình huống: mỗi tình huống một ngữ cảnh trình duyệt riêng, kiểm mềm, ghi kết quả ra /tmp/kb/res/<TC>.json
const fs = require('node:fs'), cp = require('node:child_process');
const W = require('../../e2e/lib/wedit.cjs');
const H = '.doc-host:not([hidden])';
for (const d of ['res', 'shot', 'out', 'h', 'p4', 'lo']) fs.mkdirSync('/tmp/kb/' + d, { recursive: true });
// tệp mẫu (790 MB khi bung) không để trong kho mã
const DATA = process.env.VH_DATA || '/mnt/project-files/poffice/kiem-thu/du-lieu-van-hanh.tgz';
if (!fs.existsSync('/tmp/kb/d')) {
  if (!fs.existsSync(DATA)) throw new Error('Thiếu tệp mẫu vận hành thử: ' + DATA);
  cp.execFileSync('tar', ['-xzf', DATA, '-C', '/tmp/kb']);
}
// năm tệp lớn không có trong gói nén (27–31/12: thiếu chúng nên năm kịch bản dừng ngay lúc mở tệp, tưởng phần mềm hỏng): chép từ thư mục chung, không có thì tự dựng bản tương đương
const MORE = { d: ['perf350.docx', 'perf120.pptx'], h: ['w02.docx', 'w06.xlsx', 'w06b.xlsx'] };
for (const [k, l] of Object.entries(MORE)) for (const f of l) { const to = `/tmp/kb/${k}/${f}`, from = '/mnt/project-files/poffice/kiem-thu/bo-sung-van-hanh/' + f; if (fs.existsSync(to) || !fs.existsSync(from)) continue; fs.copyFileSync(from, `${to}.${process.pid}`); fs.renameSync(`${to}.${process.pid}`, to); }
if (Object.entries(MORE).some(([k, l]) => l.some((f) => !fs.existsSync(`/tmp/kb/${k}/${f}`)))) cp.execFileSync('python3', ['-I', require('node:path').join(__dirname, '../../fixtures/van-hanh/make_thieu.py'), '/tmp/kb']);
module.exports = (defs) => async ({ browser, baseURL, fixtures }) => {
  const hong = [];
  const want = (process.env.D || '').split('+').filter(Boolean);
  for (const id of Object.keys(defs)) {
    if (want.length && !want.includes(id)) continue;
    const ctx = await browser.newContext({ viewport: { width: 1600, height: 900 }, acceptDownloads: true, ...(process.env.PW_BROWSER === 'webkit' ? {} : { permissions: ['clipboard-read', 'clipboard-write'] }) }); // WebKit không có quyền clipboard-write
    const page = await ctx.newPage(); page.setDefaultTimeout(6000);
    const res = { id: 'TC-' + id, ok: [], bad: [], note: [], err: [], t0: Date.now() };
    const hook = (p) => { p.on('pageerror', (e) => res.err.push('pageerror ' + e.message)); p.on('console', (m) => { if (m.type() === 'error' && !/interactive-widget/.test(m.text())) res.err.push('console ' + m.text().slice(0, 200)); }); };
    hook(page); page.on('dialog', (d) => { if (d.type() === 'beforeunload') void d.accept().catch(() => {}); else void d.dismiss().catch(() => {}); });
    const t = {
      page, ctx, browser, baseURL, fixtures, H, W, hook, res,
      ok: (c, m, x) => { fs.appendFileSync(`/tmp/kb/res/live-${id}.log`, `${((Date.now() - res.t0) / 1000).toFixed(1)}s ${c ? 'ĐẠT' : 'HỎNG'} ${m} ${x === undefined ? '' : JSON.stringify(x).slice(0, 500)}\n`); (c ? res.ok : res.bad).push(m + (c || x === undefined ? '' : ' → ' + JSON.stringify(x).slice(0, 300))); return !!c; },
      note: (m) => { fs.appendFileSync(`/tmp/kb/res/live-${id}.log`, `${((Date.now() - res.t0) / 1000).toFixed(1)}s ${JSON.stringify(m)?.slice(0, 1500)}\n`); res.note.push(typeof m === 'string' ? m : JSON.stringify(m).slice(0, 1500)); },
      wait: (ms) => page.waitForTimeout(ms),
      go: async (app) => { await page.goto(baseURL); await page.click('.launch-' + app);  await page.waitForSelector(app.startsWith('writer') ? H + ' .body-ed' : app.startsWith('sheet') ? H + ' td[data-a]' : H + ' .slide-stage .slide'); await page.waitForTimeout(500); if (app === 'writer') { await page.click(H + ' .body-ed'); } },
      open: async (f, sel, ms = 600) => { await page.goto(baseURL); const [c] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]); await c.setFiles(f); await page.waitForSelector(H + ' ' + (sel || '.body-ed'), { timeout: 60000 }); await page.waitForTimeout(ms); },
      tab: (x) => page.click(`${H} nav.tabs button.tab:text-is("${x}")`),
      btn: async (x) => { const l = page.locator(`${H} .ribbon button:has(.rb-label:text-is("${x}")), ${H} .ribbon button[aria-label="${x}"], ${H} .ribbon button[title="${x}"], ${H} .ribbon button[title^="${x} ("], ${H} .ribbon button[title^="${x}\\a "]`).first(); await l.click(); },
      caret: async (x, item) => { const c = page.locator(`${H} .ribbon .rb-split:has(.rb-label:text-is("${x}")) .rb-caret, ${H} .ribbon .rb-caret[title="${x} – tùy chọn"], ${H} .ribbon .rb-btn.has-menu[title^="${x}"], ${H} .ribbon .rb-btn.has-menu:has(.rb-label:text-is("${x}"))`); if (await c.count()) await c.first().click(); else await t.btn(x); if (item) await t.item(item); },
      item: (x) => page.locator('.pop-menu button').filter({ hasText: x }).first().click(),
      items: () => page.$$eval('.pop-menu button', (b) => b.map((e) => e.textContent.trim())),
      toast: () => page.$$eval('.toast', (b) => b.map((e) => e.textContent)),
      dl: async (fn, f) => { const [d] = await Promise.all([page.waitForEvent('download', { timeout: 60000 }), fn()]); await d.saveAs(f); return f; },
      save: (f) => t.dl(() => page.keyboard.press('Control+s'), f),
      shot: async (n = '', p = page) => { const f = `/tmp/kb/shot/TC-${id}${n}.png`; await p.screenshot({ path: f }); return f; },
      py: (code, ...a) => cp.execFileSync('python3', ['-I', '-c', code, ...a], { encoding: 'utf8', timeout: 100000 }).trim(),
      sh: (c, a) => cp.execFileSync(c, a, { encoding: 'utf8', timeout: 100000 }),
    };
    try { await defs[id](t); } catch (e) { const at = String(e.stack).split('\n').find((l) => /vh-/.test(l)); res.bad.push('DỪNG: ' + e.message.split('\n').slice(0, 3).join(' ¦ ').slice(0, 500) + (at ? ' @' + at.trim().replace(/.*vh-/, 'vh-') : '')); await t.shot('-dung').catch(() => {}); }
    if (res.err.length) res.bad.push('LỖI TRANG: ' + [...new Set(res.err)].slice(0, 4).join(' | '));
    if (!fs.existsSync(`/tmp/kb/shot/TC-${id}.png`) || 1) await t.shot().catch(() => {});
    res.ms = Date.now() - res.t0; fs.writeFileSync(`/tmp/kb/res/TC-${id}.json`, JSON.stringify(res, null, 1));
    console.log(`ZZ ${res.bad.length ? '✗' : '✓'} TC-${id} đạt ${res.ok.length}, hỏng ${res.bad.length} (${res.ms} ms)`);
    res.bad.forEach((x) => console.log('ZZ    ✗ ' + x)); res.note.forEach((x) => console.log('ZZ    · ' + x));
    if (res.bad.length) hong.push(`TC-${id} (${res.bad.length})`);
    await ctx.close();
  }
  if (hong.length) throw new Error('chưa đạt: ' + hong.join(', '));
};
