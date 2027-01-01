# -*- coding: utf-8 -*-
"""Tóm tắt nội dung một tệp xlsx/docx/pptx thành JSON (dùng để so sánh tệp gốc và tệp P.Office lưu lại).
Dùng: python3 -I compat_inspect.py <tệp>"""
import sys, json, datetime

def xlsx(path):
    from openpyxl import load_workbook
    wb = load_workbook(path)  # công thức giữ nguyên (data_only=False)
    out = {'sheets': [], 'names': sorted(wb.defined_names.keys()) if hasattr(wb.defined_names, 'keys') else []}
    for ws in wb.worksheets:
        cells = {}
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if v is None or v == '': continue
                if isinstance(v, (datetime.datetime, datetime.date, datetime.time, datetime.timedelta)): v = 'T:' + str(v)
                elif isinstance(v, bool): v = 'B:' + str(v)
                elif isinstance(v, float): v = 'N:' + repr(round(v, 9))
                elif isinstance(v, int): v = 'N:' + repr(float(v))
                elif hasattr(v, 'text'): v = 'F:' + str(v.text)  # ArrayFormula
                elif not isinstance(v, str): v = 'S:' + str(v)
                else: v = ('F:' if v.startswith('=') else 'S:') + v
                cells[c.coordinate] = v
        out['sheets'].append({'name': ws.title, 'state': ws.sheet_state, 'cells': cells, 'merged': sorted(str(m) for m in ws.merged_cells.ranges),
                              'images': len(getattr(ws, '_images', [])), 'charts': len(getattr(ws, '_charts', [])), 'freeze': ws.freeze_panes,
                              'hiddenRows': sorted(k for k, d in ws.row_dimensions.items() if d.hidden), 'hiddenCols': sorted(k for k, d in ws.column_dimensions.items() if d.hidden),
                              'tables': sorted(ws.tables.keys()), 'cf': len(ws.conditional_formatting), 'dv': len(ws.data_validations.dataValidation) if ws.data_validations else 0,
                              'protected': bool(ws.protection.sheet), 'printArea': ws.print_area, 'orientation': ws.page_setup.orientation})
    return out

def docx(path):
    from docx import Document
    d = Document(path)
    W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
    def in_box(t, p):  # w:t nằm trong hộp văn bản (txbxContent) neo ở đoạn – là mạch chữ riêng
        x = t.getparent()
        while x is not None and x is not p._p:
            if x.tag == W + 'txbxContent': return True
            x = x.getparent()
        return False
    def ptext(p):  # mọi w:t trong đoạn (kể cả trong fldSimple/hyperlink), bỏ w:delText; chữ hộp văn bản tách riêng
        return ''.join(t.text or '' for t in p._p.iter(W + 't') if not in_box(t, p))
    def boxes(p):  # chữ các hộp văn bản neo ở đoạn: vị trí điểm neo trong đoạn không đổi hiển thị (Word), so như đoạn riêng
        return [''.join(t.text or '' for t in b.iter(W + 't')) for b in p._p.iter(W + 'txbxContent')]
    def is_toc(p):  # đoạn chứa trường TOC (P.Office dựng lại mục lục nên không so sánh)
        return any('TOC' in (i.text or '') for i in p._p.iter(W + 'instrText')) or any('TOC' in (f.get(W + 'instr') or '') for f in p._p.iter(W + 'fldSimple'))
    paras = []
    for p in d.paragraphs:
        if is_toc(p): continue
        t = ptext(p)
        if t.strip(): paras.append(t)
        paras.extend(sorted(x for x in dict.fromkeys(boxes(p)) if x.strip()))
    tables = []
    for t in d.tables:
        tables.append([[c.text for c in r.cells] for r in t.rows])
    try: comments = [c.text for c in d.comments]
    except Exception: comments = []
    return {'paras': paras, 'tables': tables, 'images': len(d.inline_shapes), 'sections': len(d.sections), 'comments': comments,
            'styles': sorted({p.style.name for p in d.paragraphs if p.text.strip()}),
            'headers': [ptext(s.header.paragraphs[0]) if s.header.paragraphs else '' for s in d.sections],
            'orient': [str(s.orientation) for s in d.sections]}

def pptx(path):
    from pptx import Presentation
    pr = Presentation(path)
    slides = []
    for s in pr.slides:
        texts = []
        pics = charts = tables = 0
        for sh in s.shapes:
            if sh.has_text_frame:
                t = sh.text_frame.text.strip()
                if t: texts.append(t)
            if sh.shape_type == 13: pics += 1
            if getattr(sh, 'has_chart', False) and sh.has_chart: charts += 1
            if getattr(sh, 'has_table', False) and sh.has_table:
                tables += 1
                for r in sh.table.rows:
                    for c in r.cells:
                        if c.text.strip(): texts.append(c.text.strip())
        notes = s.notes_slide.notes_text_frame.text.strip() if s.has_notes_slide else ''
        slides.append({'texts': sorted(texts), 'pics': pics, 'charts': charts, 'tables': tables, 'notes': notes, 'hidden': s._element.get('show') == '0'})
    return {'w': pr.slide_width, 'h': pr.slide_height, 'slides': slides}

if __name__ == '__main__':
    f = sys.argv[1]
    fn = {'xlsx': xlsx, 'docx': docx, 'pptx': pptx}[f.rsplit('.', 1)[1].lower()]
    print(json.dumps(fn(f), ensure_ascii=False, default=str))
