/* TẠM: lấy mẫu ngăn xếp WebKit trên máy Mac khi thu nhỏ tới lưới nhiều trang (sẽ gỡ) */
const { join } = require('node:path'); const { execFileSync, spawn, execSync } = require('node:child_process'); const fs = require('node:fs');
const W = require('./lib/wedit.cjs');
module.exports = async ({ browser, baseURL, out, fixtures }) => {
  const f = join(out, 'mp-diag.docx'); execFileSync('python3', ['-I', join(fixtures, 'make_orient_sections.py'), f], { timeout: 300000 });
  const mem = () => { try { return execSync("ioclasscount IOSurface 2>/dev/null | tr '\\n' ' '; ps -axo pid,rss,comm | grep -i 'WebKit' | grep -v grep | awk '{n=split($3,a,\"/\"); printf \"%s:%d \", a[n], $2/1024}'; sysctl -n vm.swapusage 2>/dev/null").toString().trim(); } catch { return ''; } };
  const V = { goc: '', anTrong: '.mp-cell > *{visibility:hidden!important}', chuTrong: '.mp-cell *{color:transparent!important}', boAnh: '.mp-cell :is(img,svg,canvas){display:none!important}', boBang: '.mp-cell table{display:none!important}', boMang: '.mp-cell .bounds,.mp-cell .toc-fr,.mp-cell .pg-ovl{display:none!important}', clip: '.mp-cell{overflow:clip!important;contain:paint}', boOverflow: '.mp-cell, .mp-cell *{overflow:visible!important}', phang: '.mp-cell *{position:static!important;translate:none!important;transform:none!important}', boVien: '.mp-cell *{border-color:transparent!important;background:none!important}' };
  for (const [name, css] of Object.entries(V)) {
    const ctx = await browser.newContext({ viewport: { width: 1800, height: 1000 } }), page = await ctx.newPage();
    try {
      await W.openDocx(page, baseURL, f, /KẾT LUẬN VÀ KIẾN NGHỊ/); await W.settle(page, 800); if (css) await page.addStyleTag({ content: css });
      const frames = () => page.evaluate(() => new Promise((ok) => { const t = []; let p = performance.now(); const go = () => requestAnimationFrame(() => { const q = performance.now(); t.push(Math.round(q - p)); p = q; if (t.length < 4) go(); else ok(t); }); go(); }));
      const b = await (await page.$('.doc-host:not([hidden]) .writer-scroll')).boundingBox(); await page.mouse.move(b.x + b.width / 2, b.y + b.height / 2);
      await page.keyboard.down('Control'); let smp = [];
      for (let i = 0; i < 9; i++) {
        if (false && process.platform === 'darwin') for (const p of execSync("ps -axo pid,comm | grep -iE 'WebContent|WebKit.GPU' | grep -v grep | awk '{print $1}'").toString().trim().split('\n')) smp.push([p, spawn('sample', [p, '12', '5', '-file', join(out, `s${p}.txt`)], { stdio: 'ignore' })]);
        const t0 = Date.now(); await page.mouse.wheel(0, 120); const fr = await frames(); console.log(`  [${name}] nấc ${i + 1}: ${Date.now() - t0} ms khung ${fr.join('/')} ${await page.$eval('.doc-host:not([hidden]) .doc', (d) => getComputedStyle(d).transform)} | ${mem()}`);
      }
      await page.keyboard.up('Control');
      for (const [p, c] of smp) { await new Promise((r) => (c.exitCode !== null ? r() : c.on('exit', r))); try { const s = fs.readFileSync(join(out, `s${p}.txt`), 'utf8'); const L = s.split('\n'); console.log(`=== MẪU ${p} ${L.find((l) => /^Process:/.test(l))}`); const g = L.slice(L.findIndex((l) => /Call graph/.test(l))); const m = g.findIndex((l) => /Total number in stack|Sort by top of stack/.test(l)); console.log(g.slice(0, m).filter((l) => { const k = /(\d+) /.exec(l.replace(/^[\s+!:|]*/, '')); return k && +k[1] > 40; }).slice(0, 260).map((l) => l.replace(/\(in [^)]*\)|\[0x[^\]]*\]|load address.*$/g, '').slice(0, 210)).join('\n')); console.log(g.slice(m, m + 45).join('\n')); } catch (e) { console.log('không có mẫu', e.message); } }
    } catch (e) { console.log(`  [${name}] lỗi ${e.message.slice(0, 200)}`); }
    await ctx.close();
  }
};
