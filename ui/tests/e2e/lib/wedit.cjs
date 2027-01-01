/* Công cụ dùng chung cho bộ kịch bản soạn thảo Writer (W23, góp ý 17/12/2026 "thêm nhiều tình huống vận hành thử,
   nhất là soạn thảo"). Sau MỖI thao tác bàn phím/chuột, inv() kiểm các bất biến của trang như Word:
   - overflow: dòng chữ, đoạn trống, ảnh nằm ngoài vùng chữ của trang (lấn lề trên/dưới, rơi vào khe giữa hai trang)
   - topGap: đầu trang (từ trang 2) có khoảng trắng lạ phía trên dòng đầu (đoạn bị đẩy hai lần – lỗi W22)
   - bottomGap: cuối trang còn trống quá nửa trang dù đoạn sau là đoạn thường, không có ngắt trang/giữ cùng trang
   - badPush: phần tử bị đẩy sang trang (data-push) không nằm sát lề trên trang mới
   - caret: con trỏ còn trong khung nhìn (màn hình không nhảy mất chỗ đang gõ)
   docSig() chụp cấu trúc + định dạng hiển thị của tài liệu để so trước/sau lưu → mở lại, hoàn tác → làm lại. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');

const FIX = join(__dirname, '..', '..', 'fixtures');

function makeAdminDoc(out, name = 'admin-doc.docx', n = 24) {
  const f = join(out, name);
  execFileSync('python3', [join(FIX, 'make_admin_doc.py'), f, String(n)]);
  return f;
}

async function openDocx(page, baseURL, file, marker = /Nhiệm vụ 1:/) {
  await page.goto(baseURL);
  const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]);
  await ch.setFiles(file);
  await page.waitForFunction((s) => new RegExp(s).test(document.querySelector('.doc-host:not([hidden]) .body-ed, .body-ed')?.textContent ?? ''), marker.source);
  await settle(page, 700);
}

/** chờ chia trang xong (relayout chạy sau 120 ms kể từ lần gõ cuối) */
async function settle(page, ms = 320) {
  await page.waitForTimeout(ms);
  await page.evaluate(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))));
}

const INV = () => {
  const rg = document.createRange(); // một Range dùng chung: mỗi nút chữ một Range làm trình duyệt chậm hẳn ở tài liệu dài (mỗi lần sửa nút phải dò mọi Range)
  const flow = document.querySelector('.body-flow');
  const ed = document.querySelector('.body-ed');
  const sheetEls = [...document.querySelectorAll('.body-sec .sheet')];
  const S = sheetEls.map((s) => s.getBoundingClientRect());
  const z = S[0].height / (parseFloat(sheetEls[0].style.height) || S[0].height);
  const M = JSON.parse(flow.dataset.margins || '{"t":[],"b":[]}');
  const area = S.map((r, k) => ({ top: r.top + (M.t[k] ?? 0) * z, bottom: r.bottom - (M.b[k] ?? 0) * z, r }));
  const pageOf = (y) => S.findIndex((r) => y >= r.top - 0.5 && y <= r.bottom + 0.5);
  const vis = new Map();
  const isVis = (el) => {
    if (!el || el === ed) return true;
    if (vis.has(el)) return vis.get(el);
    const cs = getComputedStyle(el);
    const v = cs.display !== 'none' && cs.visibility !== 'hidden' && !el.classList.contains('pg-gap') && isVis(el.parentElement);
    vis.set(el, v); return v;
  };
  const topBlock = (el) => { const e0 = el; while (el && el.parentElement !== ed) el = el.parentElement; return el || e0; };
  const label = (el) => { const b = topBlock(el) || el; return (b.tagName || '') + ':' + (b.textContent || '').replace(/\s+/g, ' ').trim().slice(0, 24); };
  const items = [];
  const tw = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT);
  for (let n; (n = tw.nextNode());) {
    if (!n.data.trim() || !isVis(n.parentElement)) continue;
    rg.selectNodeContents(n);
    for (const rc of rg.getClientRects()) if (rc.width > 0.5 && rc.height > 0.5) items.push({ top: rc.top, bottom: rc.bottom, el: n.parentElement });
  }
  ed.querySelectorAll('p, h1, h2, h3, h4, h5, h6, li').forEach((p) => {
    if (p.textContent.trim() || p.querySelector('img, .eq, .kobj') || !isVis(p)) return;
    const rc = p.getBoundingClientRect(); if (rc.height > 0.5) items.push({ top: rc.top, bottom: rc.bottom, el: p, empty: true });
  });
  ed.querySelectorAll('img, .kobj, .eq, .chart').forEach((o) => { if (!isVis(o)) return; const rc = o.getBoundingClientRect(); if (rc.height > 0.5) items.push({ top: rc.top, bottom: rc.bottom, el: o }); });
  // hàng tiêu đề bảng lặp lại ở đầu trang (lớp phủ .pg-ovl ngoài vùng soạn thảo) cũng là chữ của trang đó
  document.querySelectorAll('.body-flow .pg-ovl table.pg-hdr').forEach((t) => {
    const tw2 = document.createTreeWalker(t, NodeFilter.SHOW_TEXT);
    for (let n; (n = tw2.nextNode());) {
      if (!n.data.trim()) continue;
      rg.selectNodeContents(n);
      for (const rc of rg.getClientRects()) if (rc.width > 0.5 && rc.height > 0.5) items.push({ top: rc.top, bottom: rc.bottom, el: t, hdr: true });
    }
  });
  const tol = 1.5;
  const overflow = [];
  const perPage = S.map(() => ({ first: null, last: null }));
  for (const it of items) {
    const k = pageOf((it.top + it.bottom) / 2);
    if (k < 0) { overflow.push(`khe giữa trang: ${label(it.el)}`); continue; }
    const a = area[k];
    if (it.top < a.top - tol || it.bottom > a.bottom + tol) overflow.push(`trang ${k + 1} lấn lề ${it.top < a.top - tol ? 'trên' : 'dưới'} ${Math.round(Math.max(a.top - it.top, it.bottom - a.bottom) / z)}px: ${label(it.el)}`);
    const pp = perPage[k];
    if (!pp.first || it.top < pp.first.top) pp.first = it;
    if (!pp.last || it.bottom > pp.last.bottom) pp.last = it;
  }
  const topGap = [];
  const bottomGap = [];
  const blocks = [...ed.children];
  for (let k = 0; k < S.length; k++) {
    const pp = perPage[k]; if (!pp.first) continue;
    const g = (pp.first.top - area[k].top) / z;
    if (k > 0 && g > 30) topGap.push(`trang ${k + 1}: ${Math.round(g)}px trước ${label(pp.first.el)}`);
    if (k < S.length - 1 && perPage[k + 1].first) {
      const gb = (area[k].bottom - pp.last.bottom) / z;
      const usable = (area[k].bottom - area[k].top) / z;
      const b1 = topBlock(pp.last.el), b2 = topBlock(perPage[k + 1].first.el);
      if (gb > usable * 0.5 && b1 && b2) {
        const i1 = blocks.indexOf(b1), i2 = blocks.indexOf(b2);
        const between = blocks.slice(i1, i2 + 1);
        const forced = between.some((b) => b.classList.contains('brk') || b.dataset.pbb === '1') || b1.dataset.keep === '1' || b2.tagName === 'TABLE' || b2.querySelector('table, img, .kobj');
        if (!forced) bottomGap.push(`trang ${k + 1}: trống ${Math.round(gb)}px cuối trang, đoạn sau ${label(b2)}`);
      }
    }
  }
  const badPush = [...ed.querySelectorAll(':scope > [data-push]')].map((b) => {
    const r = b.getBoundingClientRect(); const k = pageOf(r.top);
    // đoạn "Ngắt trang trước" giữ khoảng cách trước đoạn ở đầu trang (như Word)
    const off = (r.top - area[k].top) / z, sb = b.dataset.pbb === '1' ? parseFloat(getComputedStyle(b).getPropertyValue('--sb0') || '48') || 48 : 0;
    return k < 0 ? `${label(b)} ở khe giữa trang` : off < -3 || off > sb + 3 ? `${label(b)} lệch lề trên ${Math.round(off)}px` : null;
  }).filter(Boolean);
  let caret = null;
  const sel = getSelection();
  if (sel.rangeCount && ed.contains(sel.focusNode)) {
    const r = document.createRange(); r.setStart(sel.focusNode, sel.focusOffset); r.collapse(true);
    let rc = [...r.getClientRects()].find((x) => x.height > 0);
    if (!rc) { const n = sel.focusNode; const el = n.nodeType === 1 ? (n.childNodes[sel.focusOffset] && n.childNodes[sel.focusOffset].nodeType === 1 ? n.childNodes[sel.focusOffset] : n) : n.parentElement; rc = el.getBoundingClientRect(); }
    const sc = document.querySelector('.writer-scroll').getBoundingClientRect();
    caret = { y: Math.round(rc.top), visible: rc.bottom > sc.top - 1 && rc.top < sc.bottom + 1, page: pageOf(rc.top) + 1 };
  }
  return { pages: S.length, overflow, topGap, bottomGap, badPush, caret };
};

async function inv(page) { return page.evaluate(INV); }

/** kiểm bất biến; ghi rõ bước nào hỏng */
async function check(page, expect, what, opt = {}) {
  await settle(page, opt.wait ?? 320);
  const r = await inv(page);
  expect.deepEqual(r.overflow, [], `${what}: chữ tràn khỏi vùng chữ của trang`);
  expect.deepEqual(r.topGap, [], `${what}: khoảng trắng lạ đầu trang`);
  expect.deepEqual(r.badPush, [], `${what}: đoạn sang trang không sát lề trên`);
  if (!opt.allowBottomGap) expect.deepEqual(r.bottomGap, [], `${what}: cuối trang trống bất thường`);
  if (opt.caret !== false) expect.ok(r.caret && r.caret.visible, `${what}: con trỏ ra ngoài khung nhìn (${JSON.stringify(r.caret)})`);
  return r;
}

/** đặt con trỏ trong khối có chữ khớp mẫu: 'start' | 'end' | số ký tự tính từ đầu | {after:'chuỗi'} */
async function caretAt(page, re, where = 'end', nth = 0) {
  const ok = await page.evaluate(({ src, where, nth }) => {
    const ed = document.querySelector('.body-ed');
    const rx = new RegExp(src);
    const cands = [...ed.querySelectorAll('p, h1, h2, h3, h4, h5, h6, li, td, th')].filter((e) => rx.test(e.textContent) && !e.querySelector('p, li, td'));
    const el = cands[nth]; if (!el) return false;
    el.scrollIntoView({ block: 'center' });
    const tw = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    const nodes = []; for (let n; (n = tw.nextNode());) nodes.push(n);
    const r = document.createRange();
    if (!nodes.length) { r.setStart(el, 0); }
    else if (where === 'start') r.setStart(nodes[0], 0);
    else if (where === 'end') { const L = nodes[nodes.length - 1]; r.setStart(L, L.data.length); }
    else {
      let off = typeof where === 'number' ? where : el.textContent.indexOf(where.after) + where.after.length;
      let n = nodes[0];
      for (const x of nodes) { n = x; if (off <= x.data.length) break; off -= x.data.length; }
      r.setStart(n, Math.min(off, n.data.length));
    }
    r.collapse(true);
    const s = getSelection(); s.removeAllRanges(); s.addRange(r);
    ed.focus({ preventScroll: true });
    return true;
  }, { src: re.source, where, nth });
  if (!ok) throw new Error(`không tìm thấy đoạn ${re}`);
  await page.waitForTimeout(80);
}

/** cấu trúc + định dạng hiển thị của tài liệu (so trước/sau lưu, hoàn tác) */
const SIG = () => {
  const ed = document.querySelector('.body-ed');
  const r1 = (v) => Math.round(parseFloat(v) * 10) / 10;
  const para = (b) => {
    const cs = getComputedStyle(b);
    const runs = [];
    const tw = document.createTreeWalker(b, NodeFilter.SHOW_TEXT);
    for (let n; (n = tw.nextNode());) {
      if (!n.data || n.parentElement.closest('.pg-gap')) continue;
      const s = getComputedStyle(n.parentElement);
      const k = [+s.fontWeight >= 600 ? 'b' : '', s.fontStyle === 'italic' ? 'i' : '', /underline/.test(s.textDecorationLine) || n.parentElement.closest('u') ? 'u' : '', r1(s.fontSize)].join('');
      if (runs.length && runs[runs.length - 1][1] === k) runs[runs.length - 1][0] += n.data; else runs.push([n.data, k]);
    }
    return { t: b.tagName, text: b.textContent.replace(/\s+/g, ' ').trim(), align: cs.textAlign.replace('start', 'left'), indent: r1(cs.textIndent), ml: r1(cs.marginLeft), lh: cs.lineHeight === 'normal' ? 'normal' : r1(cs.lineHeight), runs: runs.map(([t, k]) => [t.replace(/\s+/g, ' '), k]).filter(([t]) => t.trim()) };
  };
  return [...ed.children].filter((b) => !b.matches('.pg-gap') && getComputedStyle(b).display !== 'none').map((b) => {
    if (b.classList.contains('brk')) return { t: 'BRK', k: b.dataset.brk };
    const tb = b.tagName === 'TABLE' ? b : b.querySelector(':scope > table');
    if (tb) return { t: 'TABLE', rows: [...tb.rows].map((r) => [...r.cells].map((c) => [...c.querySelectorAll('p, h1, h2, h3, li')].filter((x) => !x.querySelector('p')).map(para).map((x) => `${x.text}|${x.align}|${x.runs.map((r) => r[1]).join(',')}`).join(' / ') || c.textContent.trim())) };
    return para(b);
  });
};
async function docSig(page) { return page.evaluate(SIG); }

/** Ctrl+S → tệp tải xuống */
async function saveDocx(page, file) {
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]);
  await dl.saveAs(file);
  return file;
}

function pySig(file) { return JSON.parse(execFileSync('python3', ['-I', join(FIX, 'docx_sig.py'), file], { maxBuffer: 512 * 1024 * 1024 }).toString()); }

/** so định dạng thật từng đoạn của tệp gốc và tệp đã lưu; skip(text) = đoạn đã sửa có chủ đích */
function cmpPySig(a, b, skip = () => false) {
  const diffs = [];
  const used = new Set();
  for (const p of a.paras) {
    if (skip(p.text)) continue;
    const j = b.paras.findIndex((q, i) => !used.has(i) && q.text === p.text && q.where.startsWith('t') === p.where.startsWith('t'));
    if (j < 0) { diffs.push(`mất đoạn: “${p.text.slice(0, 40)}”`); continue; }
    used.add(j);
    const q = b.paras[j];
    for (const k of ['align', 'fli', 'li', 'ri', 'sb', 'sa', 'keep']) if (JSON.stringify(p[k]) !== JSON.stringify(q[k])) diffs.push(`“${p.text.slice(0, 30)}” ${k}: ${p[k]} → ${q[k]}`);
    const ls = (x) => (x.lsr === 'MULTIPLE' || x.lsr === 'SINGLE' || x.lsr === 'ONE_POINT_FIVE' || x.lsr === 'DOUBLE' || x.lsr === null ? `x${x.ls}` : `${x.lsr}:${x.ls}`);
    if (ls(p) !== ls(q)) diffs.push(`“${p.text.slice(0, 30)}” giãn dòng: ${ls(p)} → ${ls(q)}`);
    const rs = (x) => JSON.stringify(x.runs.map(([t, bo, it, un, sz, f]) => [t, bo, it, un, sz, f]));
    if (rs(p) !== rs(q)) diffs.push(`“${p.text.slice(0, 30)}” định dạng chữ: ${rs(p)} → ${rs(q)}`);
  }
  for (const k of ['w', 'h', 'mt', 'mb', 'ml', 'mr', 'hd', 'fd', 'first']) if (a.sections[0][k] !== b.sections[0][k]) diffs.push(`thiết lập trang ${k}: ${a.sections[0][k]} → ${b.sections[0][k]}`);
  return diffs;
}

/** số trang LibreOffice dựng từ tệp (đối chiếu như mở trên Word) */
function loPages(file, outDir) {
  execFileSync('soffice', ['--headless', '--convert-to', 'pdf', '--outdir', outDir, file], { timeout: 120000, stdio: 'ignore' });
  const pdf = join(outDir, file.split('/').pop().replace(/\.docx$/, '.pdf'));
  const info = execFileSync('pdfinfo', [pdf]).toString();
  return +(/Pages:\s+(\d+)/.exec(info) || [])[1];
}

module.exports = { makeAdminDoc, openDocx, settle, inv, check, caretAt, docSig, saveDocx, pySig, cmpPySig, loPages };

/** "Nhiệm vụ N:" của đoạn nội dung cuối cùng nằm trọn trong trang k (từ 1) */
async function lastTaskOnPage(page, k) {
  return page.evaluate((k) => {
    const sh = document.querySelectorAll('.body-sec .sheet')[k - 1].getBoundingClientRect();
    const ps = [...document.querySelectorAll('.body-ed > p')].filter((p) => /^Nhiệm vụ \d+:/.test(p.textContent));
    let best = null;
    for (const p of ps) { const r = p.getBoundingClientRect(); if (r.top >= sh.top && r.bottom <= sh.bottom) best = p; }
    return best ? /^Nhiệm vụ \d+:/.exec(best.textContent)[0] : null;
  }, k);
}
/** khối đầu tiên của tài liệu chứa mẫu: số trang (từ 1), khoảng cách tới lề trên trang đó (px, chưa thu phóng) */
async function blockPos(page, re) {
  return page.evaluate((src) => {
    const rx = new RegExp(src);
    const b = [...document.querySelectorAll('.body-ed > *')].find((x) => rx.test(x.textContent));
    if (!b) return null;
    const S = [...document.querySelectorAll('.body-sec .sheet')].map((s) => s.getBoundingClientRect());
    const sheet0 = document.querySelector('.body-sec .sheet');
    const z = S[0].height / (parseFloat(sheet0.style.height) || S[0].height);
    const M = JSON.parse(document.querySelector('.body-flow').dataset.margins || '{"t":[]}');
    const r = b.getBoundingClientRect();
    const k = S.findIndex((s) => r.top >= s.top - 1 && r.top <= s.bottom);
    return { page: k + 1, fromTop: Math.round((r.top - S[k].top) / z - (M.t[k] ?? 0)) };
  }, re.source);
}
module.exports.lastTaskOnPage = lastTaskOnPage;
module.exports.blockPos = blockPos;
