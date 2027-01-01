// tiện ích Writer cho các tình huống
module.exports = (t) => {
  const { page, H } = t; const E = H + ' .body-ed';
  const w = {
    E,
    /** chọn đúng chuỗi s (lần xuất hiện thứ n) trong thân; opt.cur: 'end'|'start' chỉ đặt con trỏ */
    sel: async (s, cur = '', n = 0) => {
      const ok = await page.evaluate(([E, s, cur, n]) => {
        const ed = document.querySelector(E);
        const bl = [...ed.querySelectorAll('p,h1,h2,h3,h4,h5,h6,li,td,th')].filter((b) => !b.closest('.pg-gap,.pg-ovl') && !b.querySelector('p,li,td') && b.getClientRects().length);
        let k = 0;
        for (const b of bl) {
          const ts = []; const tw = document.createTreeWalker(b, NodeFilter.SHOW_TEXT, { acceptNode: (x) => (x.parentElement.closest('.ws-only-skip') ? 2 : 1) }); for (let x; (x = tw.nextNode());) ts.push(x);
          const full = ts.map((x) => x.data).join(''); let i = full.replace(/\u00a0/g, ' ').indexOf(s); if (i < 0) continue; if (k++ < n) continue;
          const at = (o, end) => { let p = 0; for (const x of ts) { if (end ? o <= p + x.length : o < p + x.length) return [x, o - p]; p += x.length; } const l = ts[ts.length - 1]; return [l, l.length]; };
          b.scrollIntoView({ block: 'center' }); (b.closest('[contenteditable="true"]') || ed).focus({ preventScroll: true });
          const a = at(i, false), z = at(i + s.length, true); const S = getSelection();
          if (cur === 'end') S.collapse(z[0], z[1]); else if (cur === 'start') S.collapse(a[0], a[1]); else S.setBaseAndExtent(a[0], a[1], z[0], z[1]);
          return true;
        }
        return false;
      }, [E, s, cur, n]);
      if (!ok) throw new Error('không thấy chữ: ' + s);
      await page.waitForTimeout(90);
    },
    type: (s) => page.keyboard.type(s),
    key: async (...k) => { for (const x of k) await page.keyboard.press(x); await page.waitForTimeout(80); },
    text: () => page.$eval(E, (e) => { const c = e.cloneNode(true); c.querySelectorAll('.pg-gap,.pg-ovl').forEach((x) => x.remove()); return c.textContent.replace(/[\u200b]/g, '').replace(/\u00a0/g, ' '); }),
    /** kiểu tính được của đoạn chữ s */
    css: (s, ...ps) => page.evaluate(([E, s, ps]) => { const tw = document.createTreeWalker(document.querySelector(E), NodeFilter.SHOW_TEXT); for (let n; (n = tw.nextNode());) if (n.data.replace(/\u00a0/g, ' ').includes(s) && n.parentElement.getClientRects().length) { const c = getComputedStyle(n.parentElement), b = getComputedStyle(n.parentElement.closest('p,li,h1,h2,h3,h4,td') || n.parentElement); return Object.fromEntries(ps.map((p) => [p, p.startsWith('^') ? b[p.slice(1)] : c[p]])); } return null; }, [E, s, ps]),
    pages: () => page.$$eval(H + ' .body-sec .sheet', (x) => x.length),
    pageOf: (s) => page.evaluate(([H, E, s]) => { const S = [...document.querySelectorAll(H + ' .body-sec .sheet')].map((x) => x.getBoundingClientRect()); const b = [...document.querySelectorAll(`${E} :is(p,h1,h2,h3,h4,li,td)`)].find((x) => x.textContent.replace(/\u00a0/g, ' ').includes(s) && x.getClientRects().length); if (!b) return -1; const y = b.getBoundingClientRect().top; return S.findIndex((r) => y >= r.top - 1 && y < r.bottom) + 1; }, [H, E, s]),
    hf: () => page.$$eval(H + ' .sheet-ov', (P) => P.map((p) => ['hdr', 'ftr'].map((k) => (p.querySelector('.hf.' + k)?.textContent || '').replace(/[\u200b]/g, '').replace(/\u00a0/g, ' ').trim()))),
    settle: (ms = 400) => t.W.settle(page, ms),
    set: async (html) => { await page.evaluate(([E, h]) => { const ed = document.querySelector(E); ed.innerHTML = h; ed.dispatchEvent(new Event('input', { bubbles: true })); }, [E, html]); await page.waitForTimeout(400); },
    inv: async (what) => { await t.W.settle(page, 400); const r = await t.W.inv(page); for (const k of ['overflow', 'topGap', 'badPush']) { r[k] = r[k].filter((x) => !/lấn lề trên [012]px/.test(x)); t.ok(!r[k].length, `${what}: bố cục trang (${k})`, r[k].slice(0, 4)); } return r; },
    pdf: (f) => { const d = f.replace(/\/[^/]+$/, ''); t.sh('soffice', ['--headless', '--convert-to', 'pdf', '--outdir', d, f]); const p = f.replace(/\.\w+$/, '.pdf'); return t.sh('pdftotext', ['-layout', p, '-']).split('\f').slice(0, -1); },
    dlg: (n) => `.dlg[aria-label="${n}"]`,
    dump: async (sel) => t.note(await page.$eval(sel, (d) => d.innerText.replace(/\s*\n\s*/g, ' ¦ ').slice(0, 900))),
    fields: async (sel) => t.note(await page.$$eval(`${sel} input, ${sel} select, ${sel} textarea, ${sel} button`, (l) => l.map((e) => `${e.tagName[0]}${e.type ? ':' + e.type : ''}[${e.getAttribute('aria-label') || e.title || e.textContent.trim().slice(0, 25) || e.closest('label')?.textContent.trim().slice(0, 30) || ''}]=${e.type === 'checkbox' || e.type === 'radio' ? e.checked : String(e.value).slice(0, 25)}`).join(' '))),
  };
  return w;
};
