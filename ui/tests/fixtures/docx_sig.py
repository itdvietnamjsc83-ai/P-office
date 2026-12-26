# Dấu định dạng THẬT (đã tính kế thừa kiểu → mặc định tài liệu) của từng đoạn trong tệp DOCX, để so tệp gốc
# với tệp P.Office lưu lại (bộ kịch bản soạn thảo W23). Một đoạn ghi trực tiếp giá trị bằng giá trị của kiểu
# vẫn coi là như nhau – chỉ khác khi Word thực sự hiển thị khác.
# python3 -I docx_sig.py <tệp.docx>  → JSON {sections:[…], paras:[{where,text,align,fli,li,ri,sb,sa,ls,lsr,runs}], tables}
import sys, json
from docx import Document
from docx.shared import Length
from docx.oxml.ns import qn

d = Document(sys.argv[1])
styles_el = d.styles.element
dd = styles_el.find(qn('w:docDefaults'))

def dd_ppr(tag, attr):
    if dd is None: return None
    e = dd.find(qn('w:pPrDefault'))
    e = e.find(qn('w:pPr')) if e is not None else None
    e = e.find(qn(tag)) if e is not None else None
    return e.get(qn(attr)) if e is not None else None

def dd_rpr(tag, attr='w:val'):
    if dd is None: return None
    e = dd.find(qn('w:rPrDefault'))
    e = e.find(qn('w:rPr')) if e is not None else None
    e = e.find(qn(tag)) if e is not None else None
    return e.get(qn(attr)) if e is not None else None

def chain(st):
    while st is not None:
        yield st
        st = st.base_style

# kiểu tra theo id một lần (python-docx tìm kiểu bằng cách duyệt cả bảng kiểu mỗi lần gọi p.style – tệp vài nghìn đoạn rất chậm)
_ps, _rs = {}, {}
def pstyle(p):
    k = p._p.style
    if k not in _ps: _ps[k] = p.style
    return _ps[k]
def rstyle(r):
    k = r._r.style
    if k not in _rs: _rs[k] = r.style
    return _rs[k]

def eff_p(p, name):
    v = getattr(p.paragraph_format, name)
    if v is not None: return v
    for st in chain(pstyle(p)):
        v = getattr(st.paragraph_format, name)
        if v is not None: return v
    return None

def eff_r(r, p, name):
    v = getattr(r.font, name)
    if v is not None: return v
    rs = rstyle(r)
    if rs is not None and rs.name != 'Default Paragraph Font':
        for st in chain(rs):
            v = getattr(st.font, name)
            if v is not None: return v
    for st in chain(pstyle(p)):
        v = getattr(st.font, name)
        if v is not None: return v
    return None

def cm(v): return None if v is None else round(Length(v).cm, 2)
def pt(v): return None if v is None else round(Length(v).pt, 1)

def para(p, where):
    sb = eff_p(p, 'space_before'); sa = eff_p(p, 'space_after')
    if sb is None and dd_ppr('w:spacing', 'w:before'): sb = int(dd_ppr('w:spacing', 'w:before')) * 635
    if sa is None and dd_ppr('w:spacing', 'w:after'): sa = int(dd_ppr('w:spacing', 'w:after')) * 635
    ls = eff_p(p, 'line_spacing'); lsr = eff_p(p, 'line_spacing_rule')
    if ls is None and dd_ppr('w:spacing', 'w:line'):
        ls = int(dd_ppr('w:spacing', 'w:line')) / 240
    if isinstance(ls, Length): ls = round(ls.pt, 1)
    elif ls is not None: ls = round(float(ls), 3)
    al = eff_p(p, 'alignment')
    runs = []
    dsz = dd_rpr('w:sz'); dfont = dd_rpr('w:rFonts', 'w:ascii')
    for r in p.runs:
        if not r.text: continue
        sz = eff_r(r, p, 'size'); f = eff_r(r, p, 'name')
        k = (bool(eff_r(r, p, 'bold')), bool(eff_r(r, p, 'italic')), bool(eff_r(r, p, 'underline')),
             pt(sz) if sz is not None else (int(dsz) / 2 if dsz else None), f or dfont)
        if runs and tuple(runs[-1][1:]) == k: runs[-1][0] += r.text
        else: runs.append([r.text, *k])
    return {'where': where, 'text': p.text, 'align': str(al).split('.')[-1].split(' ')[0] if al is not None else 'LEFT',
            'fli': cm(eff_p(p, 'first_line_indent')) or 0, 'li': cm(eff_p(p, 'left_indent')) or 0, 'ri': cm(eff_p(p, 'right_indent')) or 0,
            'sb': pt(sb) or 0, 'sa': pt(sa) or 0, 'ls': ls, 'lsr': str(lsr).split('.')[-1].split(' ')[0] if lsr is not None else None,
            'keep': bool(eff_p(p, 'keep_with_next')), 'runs': runs}

paras = []
body = d.element.body
ti = 0
for el in body.iterchildren():
    if el.tag == qn('w:p'):
        from docx.text.paragraph import Paragraph
        paras.append(para(Paragraph(el, d), 'body'))
    elif el.tag == qn('w:tbl'):
        from docx.table import Table
        t = Table(el, d)
        cells = t._cells  # lưới ô tính một lần (row.cells tính lại cả bảng mỗi hàng – bảng dài rất chậm)
        ncol = len(t.columns)
        for ri in range(len(t.rows)):
            seen = set()
            for ci, c in enumerate(cells[ri * ncol:(ri + 1) * ncol]):
                if id(c._tc) in seen: continue
                seen.add(id(c._tc))
                for p in c.paragraphs: paras.append(para(p, f't{ti}r{ri}c{ci}'))
        ti += 1
secs = []
for s in d.sections:
    secs.append({'w': cm(s.page_width), 'h': cm(s.page_height), 'mt': cm(s.top_margin), 'mb': cm(s.bottom_margin), 'ml': cm(s.left_margin), 'mr': cm(s.right_margin),
                 'hd': cm(s.header_distance), 'fd': cm(s.footer_distance), 'first': bool(s.different_first_page_header_footer),
                 'hdr': ' / '.join(p.text for p in s.header.paragraphs).strip()})
tables = []
for t in d.tables:
    b = t._tbl.tblPr.find(qn('w:tblBorders'))
    st = t._tbl.tblPr.find(qn('w:tblStyle'))
    tables.append({'rows': len(t.rows), 'cols': len(t.columns), 'style': st.get(qn('w:val')) if st is not None else None,
                   'borders': None if b is None else {c.tag.split('}')[1]: c.get(qn('w:val')) for c in b}})
print(json.dumps({'sections': secs, 'paras': paras, 'tables': tables}, ensure_ascii=False))
