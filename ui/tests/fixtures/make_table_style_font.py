# Phông mặc định của tệp là Calibri, kiểu bảng Table Grid đặt Times New Roman; chữ trong bảng không ghi phông (W127, 27/12/2026 21:48)
# Bảng dài, có hàng tiêu đề lặp lại. python3 -I make_table_style_font.py <tệp.docx>
import sys
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
d = Document()
def fonts(rpr, name):
    f = rpr.find(qn('w:rFonts'))
    if f is None: f = OxmlElement('w:rFonts'); rpr.insert(0, f)
    for k in list(f.attrib): del f.attrib[k]
    for k in ('ascii', 'hAnsi', 'cs', 'eastAsia'): f.set(qn('w:' + k), name)
st = d.styles.element
fonts(st.find(qn('w:docDefaults')).find(qn('w:rPrDefault')).find(qn('w:rPr')), 'Calibri')
n = d.styles['Normal'].element.find(qn('w:rPr'))
if n is not None: d.styles['Normal'].element.remove(n)
fonts(d.styles['Table Grid'].element.get_or_add_rPr(), 'Times New Roman')
d.add_paragraph('Đoạn ngoài bảng theo phông mặc định.')
t = d.add_table(rows=1, cols=3); t.style = 'Table Grid'
for c, x in zip(t.rows[0].cells, ['TT', 'Nội dung', 'Ghi chú']): c.text = x
t.rows[0]._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
for i in range(60):
    r = t.add_row().cells; r[0].text = str(i + 1); r[1].text = f'Nội dung dòng {i + 1}'; r[2].text = 'Không'
d.save(sys.argv[1])
