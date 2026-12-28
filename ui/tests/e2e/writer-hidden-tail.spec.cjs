/* 28/12/2026 (góp ý trên APK 1.0.31, tệp Luật Đấu thầu) – tệp kết thúc bằng đoạn chữ ẩn: số trang từng tính theo đoạn cuối (đo ra 0) nên thành 1 trang,
   chỉ trang đầu có khuôn giấy, chữ các trang sau nằm trên nền xám. Kiểm trên máy tính, điện thoại, màn trong; gõ ở cuối tệp phải vào trong một đoạn. */
const { execFileSync } = require('node:child_process'); const { join } = require('node:path'); const { mkdtempSync } = require('node:fs'); const { tmpdir } = require('node:os');
module.exports = async ({ page, baseURL, expect, step }) => {
  const f = join(mkdtempSync(join(tmpdir(), 'hid-')), 'chu-an.docx'); execFileSync('python3', ['-I', join(__dirname, '..', 'fixtures', 'make_hidden_tail.py'), f]);
  const H = '.doc-host:not([hidden]) ', b = page.context().browser();
  for (const [ff, w, h] of [['desktop', 1300, 850], ['phone', 384, 832], ['tablet', 816, 906]]) {
    step(`${ff}: mọi trang có khuôn giấy, chữ không nằm ngoài trang`);
    const cx = await b.newContext({ viewport: { width: w, height: h }, ...(ff === 'desktop' ? {} : { hasTouch: true, isMobile: true }) }), p = await cx.newPage();
    await p.goto(baseURL + '?ff=' + ff); const [ch] = await Promise.all([p.waitForEvent('filechooser'), p.click('button.launch.open')]); await ch.setFiles(f);
    await p.waitForFunction((H) => document.querySelector(H + '.body-ed')?.textContent.includes('Khoản 120'), H); await p.waitForTimeout(1500);
    const st = () => p.evaluate((H) => { const s = [...document.querySelectorAll(H + '.sheet')].map((e) => e.getBoundingClientRect()), l = [...document.querySelectorAll(H + '.body-ed > *')].map((e) => e.getBoundingClientRect()).filter((r) => r.height); return { n: s.length, out: l.filter((r) => !s.some((q) => r.bottom > q.top && r.bottom <= q.bottom + 1)).length }; }, H);
    const a = await st(); expect.ok(a.n >= 5, `${ff}: số khuôn trang ${a.n}`); expect.equal(a.out, 0, `${ff}: khối nằm ngoài khuôn trang`);
    if (ff === 'desktop') {
      step('Ctrl+End rồi gõ: chữ vào trong đoạn cuối, số trang giữ nguyên');
      await p.locator(H + '.body-ed p').nth(1).click(); await p.keyboard.press('ControlOrMeta+End'); await p.keyboard.type('Thử cuối'); await p.waitForTimeout(500);
      expect.equal(await p.evaluate((H) => { const e = document.querySelector(H + '.body-ed'); return [e.lastElementChild.tagName, e.lastElementChild.textContent, [...e.childNodes].filter((x) => x.nodeType === 3 && x.data.trim()).length].join('|'); }, H), 'P|Thử cuối|0'); expect.ok((await st()).n >= a.n);
    }
    await cx.close();
  }
};
