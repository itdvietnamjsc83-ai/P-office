"""Tạo bản đối chứng của một docx: đổi mã kiểu dựng sẵn sang kiểu Word tiếng Việt (vi) hoặc mã chuẩn tiếng Anh (en)."""
import sys, re, zipfile
src, dst, mode = sys.argv[1:4]
VI = {'Normal':'Binhthng','Title':'Tiu','Caption':'Chuthich','Quote':'Litrichdn','ListParagraph':'oancuaDanhsach','TOCHeading':'uMucluc',
 'Header':'utrang','Footer':'Chntrang','TableGrid':'LiBang','TableNormal':'BangThngthng','DefaultParagraphFont':'Phngmcinhcuaoanvn',
 'Hyperlink':'Siuktni','FootnoteText':'VnbanCcchu','FootnoteReference':'ThamchiuCcchu','BodyText':'ThnVnban','NoList':'Khngco',
 'CommentText':'VnbanChuthich','CommentReference':'ThamchiuChuthich','TableofFigures':'Banghinhminhhoa','Strong':'Manh','Emphasis':'Nhnmanh'}
for i in range(1,10): VI['Heading%d'%i]='u%d'%i; VI['TOC%d'%i]='Mucluc%d'%i
CANON = {'normal':'Normal','title':'Title','caption':'Caption','quote':'Quote','list paragraph':'ListParagraph','toc heading':'TOCHeading','header':'Header','footer':'Footer','table grid':'TableGrid','normal table':'TableNormal','default paragraph font':'DefaultParagraphFont','hyperlink':'Hyperlink','footnote text':'FootnoteText','footnote reference':'FootnoteReference','body text':'BodyText','no list':'NoList','annotation text':'CommentText','annotation reference':'CommentReference','table of figures':'TableofFigures','strong':'Strong','emphasis':'Emphasis'}
for i in range(1,10): CANON['heading %d'%i]='Heading%d'%i; CANON['toc %d'%i]='TOC%d'%i
z = zipfile.ZipFile(src)
st = z.read('word/styles.xml').decode('utf8')
ids = {m.group(1): (re.search(r'<w:name w:val="([^"]*)"', m.group(2)) or [None,None])[1] for m in re.finditer(r'<w:style\b[^>]*?w:styleId="([^"]+)"[^>]*>([\s\S]*?)</w:style>', st)}
mp = {}
for sid, name in ids.items():
  c = CANON.get((name or '').strip().lower())
  if not c: continue
  tgt = VI.get(c) if mode == 'vi' else c
  if tgt and tgt != sid and tgt not in ids: mp[sid] = tgt
def fix(x):
  x = re.sub(r'<w:(pStyle|rStyle|tblStyle|basedOn|next|link) w:val="([^"]+)"', lambda m: '<w:%s w:val="%s"' % (m.group(1), mp.get(m.group(2), m.group(2))), x)
  return re.sub(r'(<w:style\b[^>]*?w:styleId=")([^"]+)"', lambda m: m.group(1) + mp.get(m.group(2), m.group(2)) + '"', x)
out = zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED)
for it in z.infolist():
  d = z.read(it.filename)
  if it.filename.endswith('.xml') and '_rels/' not in it.filename: d = fix(d.decode('utf8')).encode('utf8')
  out.writestr(it, d)
out.close()
print(len(mp), 'kiểu đổi mã')
