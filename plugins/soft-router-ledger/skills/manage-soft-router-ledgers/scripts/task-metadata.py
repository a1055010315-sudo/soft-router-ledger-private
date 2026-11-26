"""Preserve active machine tasks inside the XLSX package, outside visible cells."""
import json,sys,zipfile,os
from pathlib import Path
import xml.etree.ElementTree as E

target=Path(sys.argv[2]);part='customXml/soft-router-active-tasks.xml'
with zipfile.ZipFile(target) as z:
    infos=z.infolist();data={i.filename:z.read(i.filename) for i in infos}
if sys.argv[1]=='read':
    print(E.fromstring(data[part]).text if part in data else '[]')
    raise SystemExit
payload=json.load(sys.stdin)
ns='urn:codex:soft-router:active-tasks:v1'
E.register_namespace('',ns)
root=E.Element('{'+ns+'}activeTasks');root.text=json.dumps(payload,ensure_ascii=False)
data[part]=E.tostring(root,encoding='utf-8',xml_declaration=True)
ct='{http://schemas.openxmlformats.org/package/2006/content-types}'
E.register_namespace('',ct[1:-1])
tree=E.fromstring(data['[Content_Types].xml'])
if not any(n.get('PartName')=='/'+part for n in tree):E.SubElement(tree,ct+'Override',{'PartName':'/'+part,'ContentType':'application/xml'})
data['[Content_Types].xml']=E.tostring(tree,encoding='utf-8',xml_declaration=True)
rel='{http://schemas.openxmlformats.org/package/2006/relationships}'
E.register_namespace('',rel[1:-1])
rels=E.fromstring(data['_rels/.rels'])
if not any(n.get('Target')==part for n in rels):E.SubElement(rels,rel+'Relationship',{'Id':'ledgerActiveTasks','Type':'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml','Target':part})
data['_rels/.rels']=E.tostring(rels,encoding='utf-8',xml_declaration=True)
temporary=target.with_name('.'+target.name+'.task-tmp')
try:
    with zipfile.ZipFile(temporary,'w',zipfile.ZIP_DEFLATED) as z:
        for info in infos:z.writestr(info,data.pop(info.filename))
        for name,content in data.items():z.writestr(name,content)
    os.replace(temporary,target)
finally:
    if temporary.exists():temporary.unlink()
