/* Góp ý 27/12/2026 23:26: "lấy file vài trăm trang chọn toàn bộ rồi đổi phông, đổi cỡ chữ các kiểu xem hiệu năng" (W129).
   Tài liệu khoảng 130 trang, Ctrl+A rồi chạy lần lượt các lệnh định dạng: kết quả phải đúng trên MỌI đoạn, mỗi lệnh xong trong giới hạn.
   Trước khi sửa: Xóa định dạng hơn 5 phút, Danh sách không xong, Gạch chân 50 giây, Giảm thụt lề trên Safari 95 giây (đo ở tệp 263 trang). */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
const W = require('./lib/wedit.cjs');
const LIMIT = 15000;
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  await page.setViewportSize({ width: 1440, height: 860 });
  const f = join(out, 'all-cmd.docx');
  execFileSync('python3', ['-I', join(fixtures, 'make_long_text.py'), f, '42'], { timeout: 200000 });
  await W.openDocx(page, baseURL, f, /./); await W.settle(page, 1200);
  const H = '.doc-host:not([hidden])', M = 'ControlOrMeta';
  const idle = async () => { for (let i = 0, ok = 0; i < 600 && ok < 3; i++) { const q = Date.now(); const busy = await page.evaluate(() => new Promise((r) => requestAnimationFrame(() => setTimeout(() => r(!!document.querySelector('.work-busy')), 0)))); ok = !busy && Date.now() - q < 200 ? ok + 1 : 0; await page.waitForTimeout(50); } };
  const run = async (name, fn) => { const t = Date.now(); await fn(); await page.waitForTimeout(150); await idle(); const ms = Date.now() - t; console.log(`      ${name}: ${ms} ms`); expect.ok(ms < LIMIT, `${name} mất ${ms} ms`); };
  const key = (k) => () => page.keyboard.press(k);
  /** đếm trên mọi chữ của thân bài và mọi khối */
  const info = () => page.evaluate((H) => {
    const ed = document.querySelector(H + ' .body-ed'), c = { n: 0, u: 0, s: 0, sup: 0, b: 0, i: 0, own: 0, li: 0, p: 0, top: 0, h: 0, len: 0, sel: String(getSelection()).length > 1000 };
    const deco = new Map(), D = (e, k) => { const q = deco.get(e) ?? {}; if (q[k] === undefined) { q[k] = getComputedStyle(e).textDecorationLine.includes(k) || (!/^(P|LI|H\d|TD)$/.test(e.tagName) && D(e.parentElement, k)); deco.set(e, q); } return q[k]; };
    const w = document.createTreeWalker(ed, 4); let t;
    while ((t = w.nextNode())) {
      if (t.parentElement.closest('.pg-gap, .pg-ovl')) continue; c.len += t.data.replace(/\s/g, '').length; if (!t.data.trim()) continue;
      const e = t.parentElement, cs = getComputedStyle(e); c.n++;
      if (D(e, 'underline')) c.u++; if (D(e, 'line-through')) c.s++; if (e.closest('sup')) c.sup++; if (+cs.fontWeight >= 600) c.b++; if (cs.fontStyle === 'italic') c.i++;
      const fx = e.closest('b, strong, i, em, u, s, sup, sub, [style*="font"], [style*="decoration"]'); if (fx && fx !== ed && ed.contains(fx)) c.own++;
    }
    c.li = ed.querySelectorAll('li').length; c.p = ed.querySelectorAll('p').length; c.top = ed.querySelectorAll(':scope > p').length; c.h = ed.querySelectorAll('h1, h2').length;
    c.pages = document.querySelectorAll(H + ' .body-sec > .sheet').length; return c;
  }, H);
  const undo = () => page.locator(`${H} .qat button[title^="Hoàn tác"]`).click();
  const same = (a, b, m) => expect.deepEqual(a, b, m);
  await page.evaluate((H) => document.querySelector(H + ' .body-ed').focus({ preventScroll: true }), H);
  const o = await info(); console.log('      ' + JSON.stringify(o));
  step('Ctrl+A, Gạch chân: mọi chữ có gạch chân; bấm lại thì bỏ hết');
  await run('Ctrl+A', key(M + '+a'));
  await run('Gạch chân', key(M + '+u')); let q = await info(); expect.equal(q.u, q.n); expect.equal(q.len, o.len); expect.ok(q.sel, 'vùng chọn còn nguyên');
  await run('Bỏ gạch chân', key(M + '+u')); q = await info(); expect.equal(q.u, 0); expect.equal(q.b, o.b, 'chữ đậm sẵn có giữ nguyên');
  step('Chỉ số trên: mọi chữ; bấm lại thì bỏ; Hoàn tác bốn bước về như lúc mở');
  await run('Chỉ số trên', key(M + '+Shift+=')); q = await info(); expect.equal(q.sup, q.n);
  await run('Bỏ chỉ số trên', key(M + '+Shift+=')); q = await info(); expect.equal(q.sup, 0);
  for (let k = 0; k < 4; k++) await run('Hoàn tác', undo);
  same({ ...(await info()), sel: 0, n: 0 }, { ...o, sel: 0, n: 0 }, 'như lúc mở');
  step('Xóa định dạng: hết chữ đậm, nghiêng, cỡ, phông đặt riêng; đề mục giữ kiểu; chữ còn đủ');
  await run('Ctrl+A', key(M + '+a'));
  await run('Xóa định dạng', key(M + '+Space')); q = await info(); expect.equal(q.own, 0); expect.equal(q.i, 0); expect.equal(q.len, o.len); expect.equal(q.h, o.h); expect.ok(q.b > 0 && q.b < o.b, 'chỉ còn đề mục đậm theo kiểu');
  await run('Hoàn tác', undo); expect.equal((await info()).pages, o.pages);
  step('Dấu đầu dòng, Đánh số: mọi đoạn vào danh sách, đề mục và chữ không mất');
  await run('Ctrl+A', key(M + '+a'));
  const btn = (n) => () => page.locator(`${H} button[aria-label="${n}"], ${H} button[title^="${n}"]`).first().click();
  await run('Dấu đầu dòng', btn('Danh sách dấu đầu dòng')); q = await info(); expect.equal(q.top, 0); expect.equal(q.p, 0, 'cả đoạn trong ô bảng'); expect.equal(q.li, o.li + o.p); expect.equal(q.len, o.len); expect.equal(q.h, o.h);
  await run('Hoàn tác', undo); expect.equal((await info()).li, o.li);
  await run('Ctrl+A', key(M + '+a'));
  await run('Đánh số', btn('Danh sách đánh số')); q = await info(); expect.equal(q.p, 0); expect.equal(await page.locator(`${H} .body-ed ul`).count(), 0, 'danh sách dấu đầu dòng cũ đổi thành đánh số'); expect.equal(q.len, o.len);
  await run('Hoàn tác', undo);
  step('Tăng rồi giảm thụt lề, Chữ hoa, Căn giữa');
  const geo = () => page.evaluate((H) => [...document.querySelectorAll(H + ' .body-ed > p, ' + H + ' .body-ed li')].map((e) => Math.round(parseFloat(getComputedStyle(e).marginLeft)) + '|' + e.closest('ul, ol')?.parentElement.closest('ul, ol')?.tagName).join(), H);
  const g0 = await geo(); await run('Ctrl+A', key(M + '+a'));
  await run('Tăng thụt lề', key(M + '+m')); const g1 = await geo(); expect.notEqual(g1, g0);
  await run('Giảm thụt lề', key(M + '+Shift+m')); expect.equal(await geo(), g0);
  await run('Chữ hoa', key(M + '+Shift+a')); expect.equal(await page.evaluate((H) => { const w = document.createTreeWalker(document.querySelector(H + ' .body-ed'), 4); let t, k = 0; while ((t = w.nextNode())) if (t.data.trim() && !t.parentElement.closest('.pg-gap, .pg-ovl') && getComputedStyle(t.parentElement).textTransform !== 'uppercase') k++; return k; }, H), 0);
  await run('Căn giữa', key(M + '+e')); expect.equal(await page.evaluate((H) => [...document.querySelectorAll(H + ' .body-ed p')].filter((p) => p.textContent && getComputedStyle(p).textAlign !== 'center').length, H), 0);
  await run('Kiểu Đề mục 2', key(M + '+Alt+2')); expect.equal(await page.evaluate((H) => [...document.querySelectorAll(H + ' .body-ed p')].filter((p) => p.textContent).length, H), 0);
  step('Ctrl+Shift+N đặt kiểu Thường tại tài liệu đang mở, không mở tài liệu mới');
  const docs = await page.locator('.doc-host').count(); await run('Kiểu Thường', key(M + '+Shift+n')); expect.equal(await page.locator('.doc-host').count(), docs); expect.equal((await info()).h, 0);
  step('Một phần đoạn: gạch chân, chỉ số, xóa định dạng chỉ đổi đúng phần chọn');
  const part = async (html, a, z, k) => page.evaluate(([H, html, a, z]) => {
    const p = document.querySelector(H + ' .body-ed > p'); p.removeAttribute('style'); p.innerHTML = html; const at = (n) => { const w = document.createTreeWalker(p, 4); let t; while ((t = w.nextNode())) { if (n <= t.length) return [t, n]; n -= t.length; } };
    document.querySelector(H + ' .body-ed').focus({ preventScroll: true }); getSelection().setBaseAndExtent(...at(a), ...at(z));
  }, [H, html, a, z]).then(async () => { await page.waitForTimeout(80); for (const x of [].concat(k)) await page.keyboard.press(x); await idle();
    return page.evaluate((H) => { const p = document.querySelector(H + ' .body-ed > p'), w = document.createTreeWalker(p, 4), o = []; let t; const has = (e, f) => { for (; e && e !== p.parentElement; e = e.parentElement) if (f(getComputedStyle(e), e)) return true; return false; };
      while ((t = w.nextNode())) { const e = t.parentElement, k = (+getComputedStyle(e).fontWeight >= 600 ? 'b' : '') + (has(e, (c) => c.textDecorationLine.includes('underline')) ? 'u' : '') + (has(e, (c) => c.textDecorationLine.includes('line-through')) ? 's' : '') + (e.closest('sup') ? '^' : ''); for (const ch of t.data) o.push(ch + k); } return o.join(' '); }, H); });
  same(await part('<b>abcd</b>ef', 1, 5, M + '+u'), 'ab bbu cbu dbu eu f');
  same(await part('<u><b>abcd</b>ef</u>', 1, 5, M + '+u'), 'abu bb cb db e fu');
  same(await part('<span style="text-decoration:underline line-through">abc</span>', 1, 2, M + '+u'), 'aus bs cus');
  same(await part('<b>abcd</b><i style="font-weight:bold">ef</i>', 1, 5, M + '+b'), 'ab b c d e fb');
  same(await part('<b><u>abcd</u></b>ef', 1, 3, M + '+Space'), 'abu b c dbu e f');
  same(await part('<b>abc</b>', 1, 2, [M + '+Shift+=']), 'ab bb^ cb');
  same(await part('<b>ab<sup>cd</sup></b>', 2, 3, [M + '+Shift+=']), 'ab bb cb db^');
};
