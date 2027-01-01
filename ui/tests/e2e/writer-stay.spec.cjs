/* 28/12/2026 (W140) – Bấm lệnh ở đâu thì trang đứng yên ở đó, không nhảy về trang đầu hay trang cuối: con trỏ trong bảng; đã cuộn đi xa con trỏ;
   chọn cả tài liệu. Lệnh chèn thì được cuộn vừa đủ để thấy con trỏ. (Lượt bấm mọi lệnh đã chạy riêng ngày 28/12: 1.500 lượt.) */
const W = require('./lib/wedit.cjs');
const RUNS = [
  ['tbl', /^Đậm|^Danh sách đánh số$|^Căn giữa|Viền đoạn|^Tăng thụt|^Bảng$|^Ngắt trang/, 'con trỏ trong bảng ở giữa tài liệu'],
  ['top', /^Đậm|^Gạch chân \(|^Danh sách đánh số$|^Căn giữa|^Heading 2|^Tăng thụt|^Chọn –/, 'con trỏ ở trang đầu, đang xem trang giữa'],
  ['all', /^Đậm|cỡ chữ|hoa\/thường|đầu dòng \(|^Danh sách đánh số$|^Căn giữa|^Tăng thụt/, 'chọn cả tài liệu, đang xem trang giữa'],
];
module.exports = async ({ page, ctx, baseURL, expect, step }) => {
  let CTX = 'mid', WANT = /./;
  const H = '.doc-host:not([hidden]) ', MI = '[role="menu"] [role="menuitem"]:not([disabled])';
  await ctx.addInitScript(() => { window.open = () => ({ closed: false, focus() {}, close() {}, document: { write() {}, close() {} } }); window.print = () => {}; });
  page.on('dialog', (d) => d.dismiss().catch(() => {})); page.on('filechooser', () => {});
  const html = () => { const t = (i) => i % 12 === 0 ? `<h1>Mục ${i}#</h1>` : i === 61 ? `<table id="t1" style="width:100%"><tbody>${[1,2,3].map((r) => `<tr>${[1,2,3].map((c) => `<td style="border:1px solid #000"><p>b${r}${c}</p></td>`).join('')}</tr>`).join('')}</tbody></table>` : `<p>Đoạn ${i}# ${'Nội dung dài để tài liệu có nhiều trang. '.repeat(6)}</p>`; return Array.from({ length: 130 }, (_, i) => t(i)).join(''); };
  const load = async () => {
    await page.goto('about:blank'); await page.goto(baseURL + '#writer'); await page.waitForSelector(H + '.body-ed');
    await page.evaluate(([H, h]) => { const ed = document.querySelector(H + '.body-ed'); ed.innerHTML = h; ed.dispatchEvent(new Event('input', { bubbles: true })); }, [H, html()]); await W.settle(page, 1200);
  };
  const sc = (f, a) => page.evaluate(([H, f, a]) => new Function('sc', 'ed', 'a', f)(document.querySelector(H + '.writer-scroll'), document.querySelector(H + '.body-ed'), a), [H, f, a]);
  const FIND = "const all=[...ed.querySelectorAll('p,h1,h2,h3,li')], m=(n)=>all.find(x=>x.textContent.includes(n+'#')&&!x.closest('.toc'));";
  const place = async () => {
    await sc(FIND + "window.getSelection().removeAllRanges(); m(CTX==='top'?2:65)?.scrollIntoView({block:'center'});".replace('CTX', "'" + CTX + "'"));
    await page.waitForTimeout(60);
    const p = await sc(FIND + "const r=m(a).getBoundingClientRect(); return [r.left+190,r.top+8]", CTX === 'top' ? 2 : 65);
    if (CTX === 'sel') await page.mouse.click(p[0], p[1], { clickCount: 3 }); else if (CTX === 'tbl') { const q = await sc("ed.querySelector('#t1').scrollIntoView({block:'center'}); const r=ed.querySelector('#t1 td:nth-child(2)').getBoundingClientRect(); return [r.left+20,r.top+8]"); await page.mouse.click(...q); } else await page.mouse.click(p[0], p[1]);
    if (CTX === 'top') await sc(FIND + "m(65).scrollIntoView({block:'center'})");
    if (CTX === 'all') await page.keyboard.press('ControlOrMeta+a');
    await page.waitForTimeout(120);
    return sc(FIND + "const v=sc.getBoundingClientRect(), y=v.top+v.height/2; let b=null,d=1e9; for(const x of all){const t=(x.textContent.match(/(\\d+)#/)||[])[1]; if(!t||x.closest('.toc'))continue; const r=x.getBoundingClientRect(),k=Math.abs((r.top+r.bottom)/2-y); if(k<d){d=k;b=+t}} return [b,Math.round(sc.scrollTop)]");
  };
  const state = (n) => sc(FIND + "if(!sc) return {gone:1}; const v=sc.getBoundingClientRect(), x=m(a); if(!x) return {lost:1,top:Math.round(sc.scrollTop),h:sc.scrollHeight}; const r=x.getBoundingClientRect(); return {ok:r.bottom>v.top&&r.top<v.bottom, dy:Math.round((r.top+r.bottom)/2-v.top-v.height/2), top:Math.round(sc.scrollTop), h:sc.scrollHeight, n:ed.children.length}", n);
  const esc = async () => { for (let k = 0; k < 6; k++) { if (!await page.evaluate(() => !!document.querySelector('.dlg-backdrop,[role="menu"],.backstage'))) return; await page.keyboard.press('Escape'); await page.waitForTimeout(40); } };
  const sig = () => page.evaluate((H) => { const e = document.querySelector(H + '.body-ed'); return !e || !document.querySelector('nav.tabs') ? '' : e.children.length + '|' + e.textContent.length + '|' + document.querySelector(H + '.writer-scroll')?.scrollHeight + '|' + document.querySelector(H + '.writer-scroll')?.className; }, H);
  const SKIP = /Đi tới|Trang trước|Trang sau|trước đó|kế tiếp|Tiếp theo|Kết quả|Trước$|Sau$|Lưu|Tệp|In |Toàn màn|Xoá|Chế độ đọc|Dàn ý|Web|Bản nháp|Nhiều trang|Một trang|Độ rộng|Thu phóng|100%|Đọc to|Đầu trang|Chân trang|Cửa sổ mới|Trộn thư|Trang bìa|Hướng dẫn/;
  const bad = [];
  for (const [c, want, what] of RUNS) {
  CTX = c; WANT = want; step(what); await load(); let base = await sig(), n = 0;
  const tabs = (await page.$$eval('nav.tabs button.tab:not(.file)', (b) => b.map((x) => x.textContent.trim()))).filter((t) => /Trang đầu|Chèn|Bố cục/.test(t));
  const lab = (el) => el.evaluate((b) => (b.getAttribute('title') || b.getAttribute('aria-label') || b.textContent || '').trim().slice(0, 60)).catch(() => '');
  const goTab = async (t) => { if (await page.$eval('nav.tabs button.tab.on', (b) => b.textContent.trim()).catch(() => '') !== t) { await page.click(`nav.tabs button.tab:text-is("${t}")`).catch(() => {}); await page.waitForTimeout(80); } };
  for (const tab of tabs) {
    await goTab(tab); if (CTX === 'tbl') { await place(); await goTab(tab); }
    const labels = await page.$$eval(H + '.ribbon button:not([disabled]), .ribbon button:not([disabled])', (bs) => [...new Set(bs.filter((b) => b.offsetWidth).map((b) => (b.getAttribute('title') || b.getAttribute('aria-label') || b.textContent || '').trim().slice(0, 60)))]);
    for (const L of labels) {
      if (SKIP.test(L) || !WANT.test(L)) continue;
      for (let j = 0; j < 40; j++) {
        const t0 = await place(); await goTab(tab);
        let btn = null; for (const b of await page.$$('.ribbon button:not([disabled])')) if (await lab(b) === L) { btn = b; break; } if (!btn) break;
        await btn.click({ timeout: 1500, force: true }).catch(() => {}); await page.waitForTimeout(50);
        let name = L, items = await page.$$(MI);
        if (items.length) { if (j >= items.length) { await esc(); break; } name += ' › ' + await lab(items[j]); if (SKIP.test(name.split(' › ')[1])) { await esc(); continue; } await items[j].click({ timeout: 1000, force: true }).catch(() => {}); await page.waitForTimeout(50); const sub = await page.$$(MI); if (sub.length > items.length) { const it = sub[items.length]; name += ' › ' + await lab(it); await it.click({ timeout: 1000, force: true }).catch(() => {}); } }
        else if (j > 0) { await esc(); break; }
        const ok = await page.$('.dlg-backdrop .btn.primary:not([disabled])'); if (ok) { name += ' [OK]'; await ok.click({ timeout: 1000 }).catch(() => {}); }
        await W.settle(page, 220).catch(() => {}); n++;
        const s = await state(t0[0]); const cv = await sc("const q=getSelection(); if(!q.rangeCount||!ed.contains(q.anchorNode)) return null; const r=(q.anchorNode.nodeType===1?q.anchorNode:q.anchorNode.parentElement).getBoundingClientRect(), v=sc.getBoundingClientRect(); return q.isCollapsed&&r.bottom>v.top&&r.top<v.bottom"); if (!s.gone && !s.ok && !(cv && /^Chèn|Ngắt|Cắt|Dán|section|từ đây/.test(tab + ' ' + name))) bad.push(`${tab} › ${name}: đoạn ${t0[0]}, cuộn ${t0[1]} → ${JSON.stringify(s)}`);
        await esc(); if (await sig() !== base) { await page.keyboard.press('ControlOrMeta+z'); await page.waitForTimeout(150); if (await sig() !== base) { await load(); base = await sig(); } } await goTab(tab);
        if (!items.length) break;
      }
    }
  }
  expect.ok(n > 5, `${what}: chỉ bấm được ${n} lệnh`);
  }
  expect.deepEqual(bad, []);
};
