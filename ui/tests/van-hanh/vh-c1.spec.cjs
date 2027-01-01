const kb = require('./lib/kb.cjs');
const D = '/tmp/kb/d/', O = '/tmp/kb/out/';
const SCAN = `
import sys,zipfile,posixpath,re,json
z=zipfile.ZipFile(sys.argv[1]); n=z.namelist(); o={'leak':[],'rel':[],'ct':[]}
for x in n:
    b=z.read(x)
    if b'BIMAT' in b: i=b.index(b'BIMAT'); o['leak'].append(x+': '+b[max(0,i-60):i+40].decode('utf8','ignore'))
    if x.endswith('.rels'):
        base=x.replace('_rels/','').replace('.rels','')
        for m in re.findall(r'<Relationship [^>]*>',b.decode()):
            if 'External' in m: continue
            t=re.search(r'Target="([^"]+)"',m)[1]; q=t.lstrip('/') if t[0]=='/' else posixpath.normpath(posixpath.join(posixpath.dirname(base),t))
            if q not in n: o['rel'].append(x+'->'+q)
for m in re.findall(r'PartName="/([^"]+)"',z.read('[Content_Types].xml').decode()):
    if m not in n: o['ct'].append(m)
c=z.read('docProps/core.xml').decode(); o['core']=re.findall(r'<(dc:creator|cp:lastModifiedBy)[^>]*>([^<]*)',c)
print(json.dumps(o))`;
const insp = async (t) => {
  const { page, H } = t; await t.tab('Tệp'); await page.locator(`${H} button`).filter({ hasText: /^\s*Thông tin\s*$/ }).first().click(); await page.locator(`${H} button:text-is("Kiểm tra tài liệu")`).click(); await page.waitForTimeout(150);
};
const list = (t) => t.page.$$eval(t.H + ' .inspect-list li', (l) => l.map((e) => e.innerText.replace(/\s+/g, ' ')));
module.exports = kb({
  '054': async (t) => {
    const { page, H } = t;
    for (const [f, sel] of [['priv.docx', '.body-ed'], ['priv.xlsx', 'td[data-a]'], ['priv.pptx', '.slide-stage .slide']]) {
      await t.open(D + f, sel, 600); await insp(t); t.note(await list(t)); await t.shot('-' + f.split('.')[1]);
      for (let i = 0; i < 8; i++) { const b = page.locator(H + ' .inspect-list li:not(:has(b)) button').first(); if (!(await b.count())) break; await b.click(); await page.waitForTimeout(200); }
      t.ok(!(await list(t)).length && await page.locator(H + ' .inspect-ok').count() === 1, f + ': xử lý hết các mục', await list(t));
      const out = await t.save(O + f); const j = JSON.parse(t.py(SCAN, out)); t.ok(!j.leak.length, f + ': XML không còn dấu vết', j.leak); t.ok(!j.rel.length && !j.ct.length, f + ': gói tệp nguyên vẹn', [j.rel, j.ct]); t.ok(j.core.every((x) => !x[1]), f + ': không ghi lại tên người dùng', j.core);
      await t.open(out, sel, 500); t.note((await page.locator(H).innerText()).replace(/\s+/g, ' ').slice(-200));
      if (f === 'priv.xlsx') t.ok((await page.locator(H + ' td[data-a="B1"]').innerText()) === '42', 'công thức trỏ trang ẩn vẫn đúng');
    }
  },
});
