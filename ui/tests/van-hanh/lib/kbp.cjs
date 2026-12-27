// Trợ giúp Slide
const PY = `
import sys, json, zipfile, re
from pptx import Presentation
from pptx.util import Emu
p = sys.argv[1]; pr = Presentation(p); z = zipfile.ZipFile(p); names = z.namelist()
def walk(shapes):
    out = []
    for s in shapes:
        d = dict(n=s.name, t=str(s.shape_type), b=[round((v or 0)/12700, 1) for v in (s.left, s.top, s.width, s.height)], tx=s.text_frame.text if s.has_text_frame else '', r=round(getattr(s,'rotation',0) or 0), ph=str(s.placeholder_format.type) if s.is_placeholder else None)
        if s.shape_type == 6: d['kids'] = walk(s.shapes)
        if getattr(s,'has_table',False) and s.has_table: d['tbl'] = [[c.text for c in r.cells] for r in s.table.rows]
        if getattr(s,'has_chart',False) and s.has_chart: d['ch'] = [str(s.chart.chart_type), [[str(x.name), list(x.values)] for x in s.chart.series]]
        try:
            a = s.click_action
            d['lk'] = str(a.action) if a.target_slide is None else [q.slide_id for q in pr.slides].index(a.target_slide.slide_id) + 1
            if not isinstance(d.get('lk'), int) and a.hyperlink and a.hyperlink.address: d['lk'] = a.hyperlink.address
        except Exception as e: d['lk'] = 'ERR ' + repr(e)
        out.append(d)
    return out
prel = dict(re.findall(r'Id="([^"]+)"[^>]*?Target="([^"]+)"', z.read('ppt/_rels/presentation.xml.rels').decode()))
prel.update({b: a for a, b in re.findall(r'Target="([^"]+)"[^>]*?Id="([^"]+)"', z.read('ppt/_rels/presentation.xml.rels').decode())})
parts = ['ppt/' + prel[r] for r in re.findall(r'<p:sldId [^>]*r:id="([^"]+)"', z.read('ppt/presentation.xml').decode())]
sl = [dict(lay=s.slide_layout.name, sh=walk(s.shapes), nt=s.notes_slide.notes_text_frame.text if s.has_notes_slide else '', hid=s._element.get('show') == '0', tr=re.findall(r'<p:transition[^>]*>(?:<p:(\\w+))?', z.read(parts[i]).decode())[:1], tm='<p:timing' in z.read(parts[i]).decode(), bg='<p:bg>' in z.read(parts[i]).decode()) for i, s in enumerate(pr.slides)]
pres = z.read('ppt/presentation.xml').decode()
bad = []
for n in names:
    if n.endswith('.rels'):
        base = '' if n == '_rels/.rels' else re.sub(r'_rels/([^/]+)\\.rels$', r'\\1', n)
        own = z.read(base).decode('utf8', 'ignore') if base in names else ''
        ids = re.findall(r'Id="([^"]+)"', z.read(n).decode())
        for u in set(re.findall(r'\\sr:(?:id|embed|link|pict|dm|lo|qs|cs)="([^"]+)"', own)):
            if u not in ids: bad.append(base + ':' + u)
        for tg, mode in re.findall(r'Target="([^"]+)"( TargetMode="External")?', z.read(n).decode()):
            if mode or tg.startswith('/') : continue
            import posixpath
            q = posixpath.normpath(posixpath.join(posixpath.dirname(base), tg))
            if q not in names and 'External' not in z.read(n).decode(): bad.append(n + '->' + q)
print(json.dumps(dict(w=pr.slide_width/360000, h=pr.slide_height/360000, sl=sl, lay=[l.name for l in pr.slide_layouts], sec=re.findall(r'<p14:section name="([^"]*)"[^>]*>(.*?)</p14:section>', pres), secn=[(a, len(re.findall('sldId ', b))) for a, b in re.findall(r'<p14:section name="([^"]*)"[^>]*>(.*?)</p14:section>', pres)], bad=bad, size=sum(i.compress_size for i in z.infolist()), names=names), default=str))`;
module.exports = (t) => {
  const { page, H } = t; const ST = H + ' .slide-stage .slide';
  const p = {
    ST,
    open: (f, ms = 700) => t.open(f, '.slide-stage .slide', ms),
    read: (f) => { const j = JSON.parse(t.py(PY, f)); t.ok(!j.bad.length, 'tệp PPTX: mọi quan hệ còn đủ đích', j.bad); return j; },
    n: () => page.locator(H + ' .thumbs .thumb').count(),
    cur: async () => +(await page.$eval(H + ' .thumb.on .num', (e) => e.textContent.replace(/\D/g, ''))),
    th: (i) => page.locator(H + ' .thumbs .thumb').nth(i - 1),
    pick: async (i, mod) => { await p.th(i).scrollIntoViewIfNeeded(); await p.th(i).click({ position: { x: 60, y: 30 }, ...(mod ? { modifiers: [mod] } : {}) }); await page.waitForTimeout(70); },
    titles: () => page.$$eval(H + ' .thumbs .thumb', (l) => l.map((e) => e.querySelector('[data-ph="title"]')?.innerText.trim() ?? '')),
    sh: () => page.$$eval(ST + ' > .sl-shape', (l) => l.map((e) => ({ id: e.dataset.sh, x: parseFloat(e.style.left), y: parseFloat(e.style.top), w: parseFloat(e.style.width), h: parseFloat(e.style.height), r: e.style.rotate, sel: e.classList.contains('sel'), t: e.innerText.trim().slice(0, 60) }))),
    at: async (id) => page.locator(`${ST} [data-sh="${id}"]`),
    c: async (id) => { const b = await page.locator(`${ST} [data-sh="${id}"]`).boundingBox(); return [b.x + b.width / 2, b.y + b.height / 2]; },
    click: async (id, mod) => { const [x, y] = await p.c(id); if (mod) await page.keyboard.down(mod); await page.mouse.click(x, y); if (mod) await page.keyboard.up(mod); await page.waitForTimeout(60); },
    drag: async (x, y, dx, dy, mod) => { await page.mouse.move(x, y); await page.mouse.down(); if (mod) await page.keyboard.down(mod); await page.mouse.move(x + dx / 2, y + dy / 2); await page.mouse.move(x + dx, y + dy); await page.mouse.up(); if (mod) await page.keyboard.up(mod); await page.waitForTimeout(80); },
    empty: async () => { const b = await page.locator(ST).boundingBox(); await page.mouse.click(b.x + b.width - 3, b.y + b.height - 3); await page.waitForTimeout(50); },
    ph: (k) => page.locator(`${ST} [data-ph="${k}"]`),
    type: async (k, txt) => { const l = p.ph(k); await l.click(); await page.waitForTimeout(50); const ls = txt.split('\n'); for (let i = 0; i < ls.length; i++) { if (i) await page.keyboard.press('Enter'); await page.keyboard.insertText(ls[i]); } await page.waitForTimeout(40); },
    esc: async () => { await page.keyboard.press('Escape'); await page.keyboard.press('Escape'); await page.waitForTimeout(40); },
    k: async (...ks) => { for (const x of ks) { await page.keyboard.press(x); await page.waitForTimeout(70); } },
    menu: async (id, ...items) => { const [x, y] = await p.c(id); await page.mouse.click(x, y, { button: 'right' }); await page.waitForTimeout(100); for (const i of items) { const b = page.locator('.pop-menu button').filter({ hasText: new RegExp('^\\s*' + i.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')) }).last(); await b.hover(); await b.click(); await page.waitForTimeout(100); } },
    pdf: (f) => { t.sh('soffice', ['-env:UserInstallation=file:///tmp/lo' + (process.env.E2E_PORT || 1), '--headless', '--convert-to', 'pdf', '--outdir', '/tmp/kb/lo', f]); return '/tmp/kb/lo/' + f.split('/').pop().replace('.pptx', '.pdf'); },
  };
  return p;
};
