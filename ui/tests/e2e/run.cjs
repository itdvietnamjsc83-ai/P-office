/* Bộ chạy kiểm thử giao diện (Playwright, Chromium cài sẵn). Dùng: node tests/e2e/run.cjs [tên-spec]
   Mỗi spec xuất async (ctx) => void, ctx = { page, browser, baseURL, expect, step, fixtures, out }.
   step('tên') in tên bước; step('tên', async () => {…}) in rồi chạy bước đó. */
const { spawn } = require('node:child_process');
const { readdirSync, mkdirSync } = require('node:fs');
const { join, resolve } = require('node:path');
const pwPath = (() => { try { require.resolve('playwright'); return 'playwright'; } catch { return '/opt/node-tools/node_modules/playwright'; } })();
const pw = require(pwPath);
// PW_BROWSER=webkit: chạy trên nhân WebKit (giống WKWebView của bản cài đặt macOS) – mặc định Chromium (WebView2 trên Windows)
const engine = process.env.PW_BROWSER === 'webkit' ? pw.webkit : pw.chromium;
const assert = require('node:assert/strict');

const PORT = process.env.E2E_PORT || 4199;
const baseURL = `http://localhost:${PORT}/`;
const root = join(__dirname, '..', '..');
const out = join(__dirname, '..', 'out', 'e2e'); mkdirSync(out, { recursive: true });

async function startServer() {
  const srv = spawn('npx', ['vite', 'preview', '--port', String(PORT), '--strictPort', ...(process.env.E2E_DIST ? ['--outDir', process.env.E2E_DIST] : [])], { cwd: root, stdio: 'ignore', detached: true });
  // npx mở vite ở tiến trình con: dừng cả nhóm, không để máy chủ cũ chiếm cổng và phục vụ bản dựng cũ cho lượt sau
  srv.kill = () => { try { process.kill(-srv.pid, 'SIGTERM'); } catch { /* đã dừng */ } };
  for (let i = 0; i < 60; i++) { try { const r = await fetch(baseURL); if (r.ok) return srv; } catch { /* chờ */ } await new Promise((r) => setTimeout(r, 300)); }
  srv.kill(); throw new Error('Không khởi động được máy chủ xem trước');
}
(async () => {
  const only = process.argv.slice(2);
  const dir = process.env.SPEC_DIR ? resolve(process.env.SPEC_DIR) : __dirname; // SPEC_DIR=tests/van-hanh: bộ kịch bản vận hành thử
  const specs = readdirSync(dir).filter((f) => f.endsWith('.spec.cjs') && (!only.length || only.some((o) => f.includes(o)))).sort();
  const srv = await startServer();
  // PW_CHROMIUM: đường dẫn Chromium có sẵn khi phiên bản playwright trong node_modules chưa tải trình duyệt riêng
  const browser = await engine.launch(process.env.PW_CHROMIUM && engine === pw.chromium ? { executablePath: process.env.PW_CHROMIUM, ...(process.env.PW_ARGS ? { args: process.env.PW_ARGS.split(' ') } : {}) } : {}); // PW_ARGS=--blink-settings=minimumFontSize=9: luật cỡ chữ tối thiểu của Safari
  if (engine !== pw.chromium) console.log(`Trình duyệt: ${process.env.PW_BROWSER} ${browser.version()}`);
  let failed = 0, passed = 0;
  for (const spec of specs) {
    const ctx = await browser.newContext({ viewport: { width: 1366, height: 820 }, acceptDownloads: true });
    const page = await ctx.newPage();
    const errors = [];
    // WebKit hiện hộp "rời trang?" (beforeunload) khi nạp lại trang có tài liệu chưa lưu → đồng ý để page.reload chạy như Chromium
    page.on('dialog', (d) => { if (d.type() === 'beforeunload') void d.accept().catch(() => {}); });
    page.on('pageerror', (e) => errors.push('pageerror: ' + e.message));
    // Chromium báo ra console khi chặn hộp rời trang thứ hai của cùng một lần chuyển trang – không phải lỗi của ứng dụng WebKit báo khóa viewport chỉ Android dùng
    page.on('console', (m) => { if (m.type() === 'error' && !/multiple 'beforeunload'|"interactive-widget" not recognized/.test(m.text())) errors.push('console: ' + m.text()); });
    const t0 = Date.now();
    try {
      await require(join(dir, spec))({ page, ctx, browser, baseURL, expect: assert, step: async (n, fn) => { process.stdout.write(`    · ${n}\n`); if (fn) await fn(); }, fixtures: join(__dirname, '..', 'fixtures'), out });
      if (errors.length) throw new Error('Lỗi trên trang: ' + errors.join(' | '));
      passed++; console.log(`✓ ${spec} (${Date.now() - t0} ms)`);
    } catch (e) {
      failed++; const at = String(e.stack ?? '').split('\n').find((l) => l.includes(spec)); console.log(`✗ ${spec}: ${e.message}${at ? '\n    ' + at.trim() : ''}`);
      await page.screenshot({ path: join(out, spec.replace('.spec.cjs', '-fail.png')) }).catch(() => {});
    }
    await ctx.close();
  }
  await browser.close(); srv.kill();
  console.log(`\n${passed} đạt, ${failed} lỗi`);
  process.exit(failed ? 1 : 0);
})();
