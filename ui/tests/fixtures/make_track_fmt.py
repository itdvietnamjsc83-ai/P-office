# Tệp thử theo dõi đổi định dạng: đoạn thường, danh sách, bảng; phần sau có sẵn dấu của Word (rPrChange, pPrChange, hàng thêm, hàng xóa).
#   python3 make_track_fmt.py <ra.docx>
import sys
from docx import Document
from docx.shared import Pt
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

d = Document(); n = d.styles['Normal']; n.font.name = 'Times New Roman'; n.font.size = Pt(13)
NS = nsdecls('w'); BY = 'w:author="Lan" w:date="2026-12-01T08:00:00Z"'
p = d.add_paragraph('Đoạn một có '); p.add_run('chữ nghiêng').italic = True; p.add_run(' ở giữa.')
d.add_paragraph('Đoạn hai để căn giữa.'); d.add_paragraph('Đoạn ba thành đề mục.')
d.add_paragraph('Mục A', style='List Bullet'); d.add_paragraph('Mục B', style='List Bullet'); d.add_paragraph('Mục C', style='List Bullet')
t = d.add_table(rows=3, cols=2); t.style = 'Table Grid'
for i, r in enumerate(t.rows):
    for j, c in enumerate(r.cells): c.text = f'Ô {i + 1}.{j + 1}'
d.add_paragraph('Hết phần một.')
p = d.add_paragraph('Tệp Word: '); r = p.add_run('chữ đã đậm'); r.bold = True
r._r.rPr.append(parse_xml(f'<w:rPrChange {NS} w:id="901" {BY}><w:rPr><w:i/></w:rPr></w:rPrChange>'))
p = d.add_paragraph('Tệp Word: đoạn căn phải.'); p.alignment = 2
p._p.pPr.append(parse_xml(f'<w:pPrChange {NS} w:id="902" {BY}><w:pPr><w:spacing w:before="240"/><w:jc w:val="center"/></w:pPr></w:pPrChange>'))
t = d.add_table(rows=3, cols=1); t.style = 'Table Grid'
for i, k in enumerate((None, 'ins', 'del')):
    c = t.rows[i].cells[0]; c.text = ''; r = c.paragraphs[0].add_run(('Hàng giữ', 'Hàng thêm', 'Hàng xóa')[i])
    if k:
        t.rows[i]._tr.get_or_add_trPr().append(parse_xml(f'<w:{k} {NS} w:id="{910 + i}" {BY}/>'))
        w = parse_xml(f'<w:{k} {NS} w:id="{920 + i}" {BY}/>'); r._r.addprevious(w); w.append(r._r)
        if k == 'del': tx = r._r.find('{*}t'); tx.tag = tx.tag.replace('}t', '}delText')
d.save(sys.argv[1])
