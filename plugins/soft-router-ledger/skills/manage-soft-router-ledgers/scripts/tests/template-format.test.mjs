import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
import {execFile} from 'node:child_process';
import {promisify} from 'node:util';
import {importXlsx,exportBundle} from '../lib/workbook-io.mjs';
import {appendInventory,inventoryRows,inventorySections,ensurePhoneRow,routeRows} from '../lib/unified-schema.mjs';
import {normalizeInventory,compactPhones} from '../lib/compact-layout.mjs';
import {SpreadsheetFile} from '../lib/runtime.mjs';

const python=process.env.CODEX_WORKSPACE_PYTHON||path.join(os.homedir(),'.cache/codex-runtimes/codex-primary-runtime/dependencies/python/bin/python3');
const templates=fileURLToPath(new URL('../../assets/templates/',import.meta.url));
const styles=fileURLToPath(new URL('../xlsx-format.py',import.meta.url));
const inspect=async file=>JSON.parse((await promisify(execFile)(python,['-c',`
import sys,json,zipfile,xml.etree.ElementTree as E,openpyxl
p=sys.argv[1];w=openpyxl.load_workbook(p);out={}
for s in w:
 rows={str(s.cell(r,1).value).split('\\n')[0]:{'row':r,'status':s.cell(r,8).value,'stateFill':s.cell(r,8).fill.fgColor.rgb,'regionFill':s.cell(r,6).fill.fgColor.rgb,'rowFill':s.cell(r,1).fill.fgColor.rgb} for r in range(1,s.max_row+1) if str(s.cell(r,1).value).startswith('192.0.2.')}
 out[s.title]={'rows':rows,'merges':[str(m) for m in s.merged_cells.ranges],'cf':[str(c.sqref) for c in s.conditional_formatting]}
 with zipfile.ZipFile(p) as z:
  n={'s':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
  for name in z.namelist():
   if name.startswith('xl/worksheets/sheet') and name.endswith('.xml'):
    tree=E.fromstring(z.read(name))
    for rule in tree.findall('s:conditionalFormatting/s:cfRule',n):
     assert rule.get('type')=='expression',name
     assert rule.find('s:formula',n) is not None,name
  st=E.fromstring(z.read('xl/styles.xml'))
  for d in st.findall('s:dxfs/s:dxf',n):
   pat=d.find('s:fill/s:patternFill',n)
   if pat is not None and pat.get('patternType')=='solid':assert pat.find('s:fgColor',n) is not None
print(json.dumps(out,ensure_ascii=False))
`,file])).stdout);

test('库存排序、扩行、任务色、原地消色及重复导出保留原生状态色',async t=>{
 const temp=await fs.mkdtemp(path.join(os.tmpdir(),'ledger-format-'));t.after(()=>fs.rm(temp,{recursive:true,force:true}));
 const bundle={};for(const [key,label]of [['inventory','IP库存表'],['routes','软路由台账'],['phones','手机账号对应表']])bundle[key]=await importXlsx(path.join(templates,label+'.xlsx'));
 appendInventory(bundle.inventory,'小红书',[
  ['192.0.2.1','1080','synthetic','00001','佛山','佛山及广东',46383.5,'备用',''],
  ['192.0.2.2','1080','synthetic','00002','武汉','武汉及湖北',46383.5,'使用中',''],
  ['192.0.2.3','1080','synthetic','00003','武汉','武汉及湖北',46383.5,'故障',''],
  ['192.0.2.4','1080','synthetic','00004','武汉','武汉及湖北',null,'待核实',''],
 ]);
 appendInventory(bundle.inventory,'抖音', [['192.0.2.5','1080','synthetic','00005','武汉','武汉及湖北',46383.5,'使用中','']]);
 let marked=inventoryRows(bundle.inventory).find(r=>r.proxy==='192.0.2.5');marked.sheet.getRangeByIndexes(marked.rowIndex,0,1,9).format.fill='#DDEBF7';
 normalizeInventory(bundle);bundle.inventory.recalculate();const file=path.join(temp,'inventory.xlsx');await exportBundle(bundle,{inventory:file},['inventory']);
 let check=(await inspect(file)).IP库存,rows=check.rows;
 assert.equal(rows['192.0.2.2'].stateFill,'FFDCFCE7');assert.equal(rows['192.0.2.1'].stateFill,'FFF1F5F9');assert.equal(rows['192.0.2.1'].regionFill,'FFFEE2E2');
 assert.equal(rows['192.0.2.4'].stateFill,'FFFEF3C7');assert.equal(rows['192.0.2.3'].rowFill,'FFFFC7CE');assert.equal(rows['192.0.2.5'].stateFill,'FFDDEBF7');
 assert(rows['192.0.2.2'].row<rows['192.0.2.1'].row&&rows['192.0.2.1'].row<rows['192.0.2.4'].row);
 const loaded=await importXlsx(file);bundle.inventory=loaded;marked=inventoryRows(loaded).find(r=>r.proxy==='192.0.2.5');marked.sheet.getRangeByIndexes(marked.rowIndex,0,1,9).format={fill:'#FFFFFF',font:{color:'#334155',bold:false}};
 appendInventory(loaded,'小红书',[['192.0.2.6','1080','synthetic','00006','佛山','佛山及广东',46383.5,'使用中','']]);normalizeInventory(bundle);loaded.recalculate();await exportBundle(bundle,{inventory:file},['inventory']);
 rows=(await inspect(file)).IP库存.rows;assert.equal(rows['192.0.2.5'].stateFill,'FFDCFCE7');assert.equal(rows['192.0.2.6'].stateFill,'FFDCFCE7');
 const wb=await importXlsx(file),sections=inventorySections(wb),data=inventoryRows(wb);assert.equal(data.length,6);assert.equal(data.find(r=>r.proxy==='192.0.2.1').password,'00001');
 for(const sec of sections)for(const r of data.filter(r=>r.platform===sec.platform))assert(r.rowIndex>=sec.start&&r.rowIndex<=sec.end);
 const before=await fs.readFile(file);await promisify(execFile)(python,[styles,file,'inventory']);assert.deepEqual(await fs.readFile(file),before,'重复修补必须幂等且不膨胀样式');
});

test('三页监看模板公式一致、边界可重算、空日期不显示0天且数据不合并',async()=>{
 const file=path.join(templates,'账号监看表.xlsx'),wb=await importXlsx(file),check=await inspect(file);
 for(const s of wb.worksheets.items){
  assert(!check[s.name].merges.some(m=>/6/.test(m)));assert.equal(check[s.name].cf.length,2);
  s.getRange('A6').values=[['测试编号\n测试账号\ndemo_id']];
  for(const [days,label]of [[0,'暂不需更新'],[2,'暂不需更新'],[3,'建议更新'],[6,'建议更新'],[7,'优先更新'],[-1,'日期异常']]){
   s.getRange('E6').formulas=[['=TODAY()-('+days+')']];wb.recalculate();assert.equal(s.getRange('F6').values[0][0],days);assert.equal(s.getRange('C6').values[0][0],label);
  }
  s.getRange('E6').clear({applyTo:'contents'});wb.recalculate();assert.equal(s.getRange('F6').values[0][0]||'','');assert.equal(s.getRange('C6').values[0][0],'日期待补');
 }
});

test('监看同步扩展及收缩规则范围，保留截图文件原字节',async t=>{
 const temp=await fs.mkdtemp(path.join(os.tmpdir(),'ledger-monitor-format-'));t.after(()=>fs.rm(temp,{recursive:true,force:true}));
 const wb=await importXlsx(path.join(templates,'账号监看表.xlsx')),s=wb.worksheets.getItem('夜场');
 s.getRange('A6').values=[['P1号手机\n测试账号\ndemo_id']];
 s.images.add({dataUrl:'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=',anchor:{from:{row:5,col:1},extent:{widthPx:20,heightPx:20}}});
 const input=path.join(temp,'input.xlsx'),output=path.join(temp,'output.xlsx'),payload=path.join(temp,'records.json');await(await SpreadsheetFile.exportXlsx(wb)).save(input);
 const run=async count=>{
  await fs.writeFile(payload,JSON.stringify({夜场:Array.from({length:count},(_,i)=>({phone:'P'+(i+1),identity:'P'+(i+1)+'号手机\n测试账号\n'+(i===0?'demo_id':'demo_'+i),date:46350})),家居:[],调查:[]}));
  await promisify(execFile)(python,[fileURLToPath(new URL('../monitor-sync.py',import.meta.url)),input,output,payload]);
 };
 await run(45);let check=await inspect(output);assert.deepEqual(check.夜场.cf,['C6:C50','F6:F50']);
 await promisify(execFile)(python,['-c',`import sys,zipfile,hashlib
with zipfile.ZipFile(sys.argv[1]) as a,zipfile.ZipFile(sys.argv[2]) as b:
 x={n:hashlib.sha256(a.read(n)).hexdigest() for n in a.namelist() if n.startswith('xl/media/')}
 y={n:hashlib.sha256(b.read(n)).hexdigest() for n in b.namelist() if n.startswith('xl/media/')}
 assert x and x==y
`,input,output]);
 await run(1);check=await inspect(output);assert.deepEqual(check.夜场.cf,['C6','F6']);
 for(const page of ['家居','调查'])assert(!check[page].merges.some(m=>/6/.test(m)));
});

test('手机压紧与按需新增保留编号和人工色，三页字体及表头页签一致；路由状态着色',async t=>{
 const temp=await fs.mkdtemp(path.join(os.tmpdir(),'ledger-three-style-'));t.after(()=>fs.rm(temp,{recursive:true,force:true}));
 const phones=await importXlsx(path.join(templates,'手机账号对应表.xlsx')),routes=await importXlsx(path.join(templates,'软路由台账.xlsx'));
 const page=phones.worksheets.getItem('夜场');
 page.getRange('A8:I8').values=[['04','','武汉','','','演示账号\n0000123','IP','保留文字','夜场']];
 page.getRange('A10:I10').values=[['6','','武汉','','','演示账号2\n0000456','蓝V','保留人工色','夜场']];page.getRange('A10:I10').format.fill='#FFF2CC';
 compactPhones(phones);let added=ensurePhoneRow(phones,'夜场','08');assert.equal(added.rowIndex,9);
 added.sheet.getRange('A10:I10').clear({applyTo:'contents'});compactPhones(phones);
 const s=routes.worksheets.getItem('软路由3');s.getRange('G8:G12').values=[['使用中'],['空闲'],['待核验'],['关闭'],['使用中']];s.getRange('A12:H12').format.fill='#DDEBF7';
 const files={phones:path.join(temp,'phones.xlsx'),routes:path.join(temp,'routes.xlsx')};await exportBundle({phones,routes},files,['phones','routes']);
 await promisify(execFile)(python,['-c',`
import sys,openpyxl
w=openpyxl.load_workbook(sys.argv[1]);expected={'家居':'FF2563EB','调查':'FF0F766E','夜场':'FF7C3AED'}
for s in w:
 assert s.max_row==(9 if s.title=='夜场' else 7),(s.title,s.max_row)
 assert s['A7'].fill.fgColor.rgb==expected[s.title] and s.sheet_properties.tabColor.rgb==expected[s.title]
 for row in s:
  for c in row:
   if c.value is not None:assert c.font.name=='Microsoft YaHei'
   if c.row>=7 and c.value is not None:assert c.font.sz==10
s=w['夜场'];assert s['A8'].value=='04' and s['A9'].value=='6';assert s['F8'].value.endswith('0000123');assert s['A9'].fill.fgColor.rgb=='FFFFF2CC'
w=openpyxl.load_workbook(sys.argv[2]);s=w['软路由3']
assert [s['G'+str(r)].fill.fgColor.rgb for r in range(8,13)]==['FFDCFCE7','FFF1F5F9','FFFEF3C7','FFFEE2E2','FFDDEBF7']
for s in w:assert [s.cell(r,1).value for r in range(8,68)]==['Name'+str(i) for i in range(1,61)]
`,files.phones,files.routes]);
 const loaded=await importXlsx(files.phones);assert.equal(ensurePhoneRow(loaded,'家居','J1').rowIndex,7);assert.equal(ensurePhoneRow(loaded,'夜场','09').rowIndex,9);
 const reloaded=await importXlsx(files.routes);assert.equal(routeRows(reloaded).length,180);
});
