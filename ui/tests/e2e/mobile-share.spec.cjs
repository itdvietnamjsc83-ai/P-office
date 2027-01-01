/* 31/12/2026 – Tệp › Chia sẻ: chọn tệp gốc hoặc PDF rồi mở bảng ứng dụng của Android. Tệp gửi đi phải là nội dung đang có (kể cả phần chưa lưu), không đụng tới tệp trên máy. */
const { execFileSync } = require('node:child_process'), { writeFileSync } = require('node:fs'), { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const b = page.context().browser(), errs = [];
  const setup = async (w, h, ff, app, native = true) => {
    const cx = await b.newContext({ hasTouch: true, isMobile: ff !== 'desktop', viewport: { width: w, height: h }, acceptDownloads: true }), p = await cx.newPage(); p.setDefaultTimeout(15000); p.on('pageerror', (e) => errs.push(e.message));
    await p.addInitScript((native) => { window.__poMobile = true; window.__s = { log: [], b64: [], html: '' };
      window.PoAndroid = { keyboard() {}, takeIntentUri: () => null, immersive() {}, print() {} };
      if (native) Object.assign(window.PoAndroid, { shareBegin: () => window.__s.log.push('begin'), shareChunk: (x) => window.__s.b64.push(x), shareEnd: (n, m) => window.__s.log.push(['end', n, m]), printBegin: () => { window.__s.html = ''; }, printChunk: (x) => { window.__s.html += x; }, printEnd: () => window.__s.log.push('hop-in'), sharePdf: (...a) => window.__s.log.push(['pdf', ...a]) }); }, native);
    await p.goto(baseURL + '?ff=' + ff + '#' + app); await p.waitForTimeout(1200); return p;
  };
  const go = async (p, row) => { await p.locator('button:visible', { hasText: /^\s*Tệp\s*$/ }).first().click(); await p.locator('.backstage button:visible', { hasText: 'Chia sẻ' }).first().click(); await p.locator('.share-row', { hasText: row }).click(); };
  const bytes = (p) => p.evaluate(() => window.__s.b64.join(''));
  const xml = (b64, part) => { const f = join(out, 'share-' + Math.random().toString(36).slice(2) + '.zip'); writeFileSync(f, Buffer.from(b64, 'base64')); return execFileSync('python3', ['-I', '-c', 'import zipfile,sys\nz=zipfile.ZipFile(sys.argv[1]); assert z.testzip() is None\nprint("".join(z.read(n).decode("utf8","ignore") for n in z.namelist() if n.startswith(sys.argv[2])))', f, part]).toString(); };

  step('Writer, màn ngoài: gõ thêm, chưa lưu, gửi tệp Word');
  let p = await setup(384, 832, 'phone', 'writer');
  await p.locator('.body-ed p').first().click(); await p.keyboard.type('CHUALUU'); await p.waitForTimeout(500);
  await go(p, 'Tệp Word'); await p.waitForFunction(() => window.__s.log.length === 2);
  const l = await p.evaluate(() => window.__s.log); expect.equal(l[0], 'begin'); expect.equal(l[1][1], 'Ke_hoach_2026.docx'); expect.ok(/wordprocessingml\.document$/.test(l[1][2]));
  expect.ok(xml(await bytes(p), 'word/document.xml').includes('CHUALUU'), 'tệp gửi đi có phần vừa gõ');
  step('gửi xong vẫn còn dấu chưa lưu'); await p.waitForTimeout(300); expect.ok(await p.evaluate(() => /•/.test(document.querySelector('.doc-tab.on, .doc-tabs')?.textContent ?? '')), 'thẻ vẫn báo chưa lưu');

  step('bản PDF: dựng từ trang in, không mở hộp in');
  await p.locator('.share-row', { hasText: 'Bản PDF' }).click(); await p.waitForFunction(() => window.__s.log.length === 3);
  const d = await p.evaluate(() => [window.__s.log[2], window.__s.html.length, window.__s.html.includes('CHUALUU')]); expect.equal(d[0][0], 'pdf'); expect.ok(Math.abs(d[0][2] - 210) < 1 && Math.abs(d[0][3] - 297) < 1, 'khổ A4'); expect.ok(d[1] > 5000 && d[2]);
  step('sau khi chia sẻ PDF, lệnh In vẫn mở hộp in'); await p.locator('.backstage button:visible', { hasText: /^\s*In\s*$/ }).first().click().catch(async () => { await p.locator('button:visible', { hasText: /^\s*Tệp\s*$/ }).first().click(); await p.locator('.backstage button:visible', { hasText: /^\s*In\s*$/ }).first().click(); });
  await p.locator('.big-print').click(); await p.waitForFunction(() => window.__s.log.includes('hop-in')); await p.context().close();

  step('Sheet (màn trong) và Slide (DeX)');
  for (const [w, h, ff, app, row, ext, part] of [[816, 906, 'tablet', 'sheet', 'Tệp Excel', '.xlsx', 'xl/worksheets/'], [1366, 768, 'desktop', 'slide', 'Tệp PowerPoint', '.pptx', 'ppt/slides/']]) {
    p = await setup(w, h, ff, app); await go(p, row); await p.waitForFunction(() => window.__s.log.length === 2);
    expect.ok((await p.evaluate(() => window.__s.log[1][1])).endsWith(ext)); expect.ok(xml(await bytes(p), part).length > 500); await p.context().close();
  }
  expect.deepEqual(errs, []);
};
