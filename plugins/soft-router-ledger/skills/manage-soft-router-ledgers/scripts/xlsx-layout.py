"""Set the visible right edge; artifact-tool has no documented hidden-column setter."""
import sys,zipfile,os
import xml.etree.ElementTree as E
from pathlib import Path
p=Path(sys.argv[1]);last=int(sys.argv[2]);ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main';q=lambda x:'{'+ns+'}'+x
E.register_namespace('',ns)
with zipfile.ZipFile(p) as z:infos=z.infolist();data={i.filename:z.read(i.filename) for i in infos}
for name in data:
 if name.startswith('xl/worksheets/sheet') and name.endswith('.xml'):
  s=E.fromstring(data[name]);cols=s.find(q('cols'))
  if cols is None:
   cols=E.Element(q('cols'));index=next((i for i,v in enumerate(s) if v.tag==q('sheetData')),len(s));s.insert(index,cols)
  for c in list(cols):
   if int(c.get('min','1'))>last:cols.remove(c)
   elif int(c.get('max','1'))>last:c.set('max',str(last))
  E.SubElement(cols,q('col'),{'min':str(last+1),'max':'16384','width':'0','hidden':'1','customWidth':'1'})
  for row in s.findall(q('sheetData')+'/'+q('row')):
   for c in list(row):
    letters=''.join(x for x in c.get('r','') if x.isalpha());n=0
    for x in letters:n=n*26+ord(x)-64
    if n>last:
     if c.find(q('v')) is not None or c.find(q('f')) is not None:raise ValueError('右侧存在数据，不能裁剪：'+c.get('r'))
     row.remove(c)
  rows=s.find(q('sheetData'))
  def occupied(row):return any(c.find(q('v')) is not None or c.find(q('f')) is not None or c.find(q('is')) is not None for c in row)
  final=max((int(r.get('r')) for r in rows if occupied(r)),default=1)
  for row in list(rows):
   if int(row.get('r'))>final:rows.remove(row)
  dim=s.find(q('dimension'))
  letters='';n=last
  while n:n,r=divmod(n-1,26);letters=chr(65+r)+letters
  if dim is not None:dim.set('ref','A1:'+letters+str(final))
  data[name]=E.tostring(s,encoding='utf-8',xml_declaration=True)
replacement=p.with_name('.'+p.name+'.layout-tmp')
try:
 with zipfile.ZipFile(replacement,'w') as z:
  for info in infos:z.writestr(info,data[info.filename])
 os.replace(replacement,p)
finally:
 if replacement.exists():replacement.unlink()
