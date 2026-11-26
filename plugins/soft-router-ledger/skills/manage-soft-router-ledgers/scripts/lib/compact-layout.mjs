import {inventoryRows,inventorySections,phoneRows,routeRows,canonical,refreshInventoryCounts,text} from './unified-schema.mjs';

// Staging uses the same workbook so copyFrom carries native cell formatting.
// Only the data area is rearranged; sheet titles and header style stay intact.
export function normalizeInventory(bundle){
 const wb=bundle.inventory,s=wb.worksheets.getItem('IP库存'),sections=inventorySections(wb),rows=inventoryRows(wb);
 const routes=routeRows(bundle.routes),phones=phoneRows(bundle.phones),last=s.getUsedRange(false).values.findLastIndex(r=>r.slice(0,9).some(v=>text(v)))+1;
 const groups=sections.map(sec=>({sec,rows:rows.filter(r=>r.platform===sec.platform)}));
 for(const r of rows){
  r.height=r.sheet.getRangeByIndexes(r.rowIndex,0,1,9).format.rowHeight||72;
  const used=routes.filter(t=>t.proxy===r.proxy).flatMap(t=>t.phones).flatMap(id=>phones.filter(p=>p.canonical===canonical(id)).map(p=>p.business));
  const business=[...new Set(used)].join('、')||r.business||'未分配';
  r.display=r.proxy+'\n'+business;
 }
 const rank=status=>({'使用中':0,'备用':1,'待核实':2,'待核验':2,'故障':3,'停用':4})[status]??2;
 const desired=groups.flatMap(g=>[g.sec.platform,...g.rows.toSorted((a,b)=>rank(a.status)-rank(b.status)).flatMap(r=>[r.display,...r.values.slice(1)])]);
 const existing=groups.flatMap(g=>[g.sec.platform,...g.rows.flatMap(r=>r.values)]);
 const blankCount=sections.reduce((n,g)=>n+(g.end-g.start+1)-groups.find(x=>x.sec===g).rows.length,0);
 if(JSON.stringify(desired)===JSON.stringify(existing)&&blankCount===0)return false;
 const width=9,stageRow=last+3;
 s.getRangeByIndexes(stageRow,0,last,width).copyFrom(s.getRangeByIndexes(0,0,last,width),'all');
 const sourceRow=(row)=>s.getRangeByIndexes(stageRow+row,0,1,width);
 for(const g of sections)s.unmergeCells(`A${g.band+1}:I${g.band+1}`);
 const start=sections[0].band;s.getRangeByIndexes(start,0,last-start,width).clear({applyTo:'all'});
 let at=start;
 for(const {sec,rows:records} of groups){
  s.getRangeByIndexes(at,0,1,width).copyFrom(sourceRow(sec.band),'all');s.mergeCells(`A${at+1}:I${at+1}`);s.getRangeByIndexes(at,0,1,width).format.rowHeight=25;at++;
  s.getRangeByIndexes(at,0,1,width).copyFrom(sourceRow(sec.header),'all');s.getRangeByIndexes(at,0,1,width).format.rowHeight=30;at++;
  for(const r of records.toSorted((a,b)=>rank(a.status)-rank(b.status))){
   const target=s.getRangeByIndexes(at,0,1,width);target.copyFrom(sourceRow(r.rowIndex),'all');
   s.getRangeByIndexes(at,0,1,1).values=[[r.display]];s.getRangeByIndexes(at,0,1,1).format.wrapText=true;
   target.format.rowHeight=Math.max(40,r.height);at++;
  }
 }
 s.getRangeByIndexes(stageRow,0,last,width).clear({applyTo:'all'});
 refreshInventoryCounts(wb);return true;
}

export function compactPhones(wb){
 let changed=false;
 for(const s of wb.worksheets.items){
  const raw=s.getUsedRange(false).values,header=raw.findIndex(r=>r[0]==='手机编号'&&r[8]==='业务');
  if(header<0)continue;
  const records=raw.map((v,i)=>({v,i,height:s.getRangeByIndexes(i,0,1,9).format.rowHeight||36})).filter(r=>r.i>header&&r.v.slice(0,9).some(v=>text(v)));
  if(records.every((r,i)=>r.i===header+1+i)&&raw.length===header+1+records.length)continue;
  const last=raw.length,stage=last+3;
  s.getRangeByIndexes(stage,0,last,9).copyFrom(s.getRangeByIndexes(0,0,last,9),'all');
  if(last>header+1)s.getRangeByIndexes(header+1,0,last-header-1,9).clear({applyTo:'all'});
  for(const [i,r]of records.entries()){
   const target=s.getRangeByIndexes(header+1+i,0,1,9);target.copyFrom(s.getRangeByIndexes(stage+r.i,0,1,9),'all');target.format.rowHeight=r.height;
  }
  s.getRangeByIndexes(stage,0,last,9).clear({applyTo:'all'});changed=true;
 }
 return changed;
}

export function compactMaster(wb){
 let changed=false;
 for(const s of wb.worksheets.items){
  const raw=s.getUsedRange(false).values,last=raw.findLastIndex(r=>r.slice(0,11).some(v=>text(v)))+1,values=raw.slice(0,last);
  const bands=values.map((v,i)=>({i,label:text(v[0]).split(' · ')[0]})).filter(b=>['普通IP','蓝V','手机卡'].includes(b.label));
  if(bands.length!==3)continue;
  const groups=bands.map((b,j)=>({...b,records:values.map((v,i)=>({v,i,height:s.getRangeByIndexes(i,0,1,11).format.rowHeight||60})).filter(r=>r.i>b.i&&r.i<(bands[j+1]?.i??last)&&text(r.v[0])&&!text(r.v[0]).includes(' · '))}));
  const wanted=6+groups.reduce((n,g)=>n+1+g.records.length,0);
  if(groups.every((g,j)=>g.records.every((r,k)=>r.i===g.i+1+k)&&(bands[j+1]?.i??last)===g.i+1+g.records.length))continue;
  const stage=last+3;s.getRangeByIndexes(stage,0,last,11).copyFrom(s.getRangeByIndexes(0,0,last,11),'all');
  for(const b of bands)s.unmergeCells(`A${b.i+1}:K${b.i+1}`);
  s.getRangeByIndexes(5,0,last-5,11).clear({applyTo:'all'});let at=5;
  for(const g of groups){
   s.getRangeByIndexes(at,0,1,11).copyFrom(s.getRangeByIndexes(stage+g.i,0,1,11),'all');s.mergeCells(`A${at+1}:K${at+1}`);
   s.getRangeByIndexes(at,0,1,1).values=[[g.label+' · '+g.records.length+'台']];s.getRangeByIndexes(at,0,1,11).format.rowHeight=25;at++;
   for(const r of g.records){const dst=s.getRangeByIndexes(at,0,1,11),src=s.getRangeByIndexes(stage+r.i,0,1,11);dst.copyFrom(src,'all');dst.format.rowHeight=r.height;at++;}
  }
  s.getRangeByIndexes(stage,0,last,11).clear({applyTo:'all'});changed=true;
 }
 return changed;
}

export function insertMasterRow(sheet,index,sourceIndex){
 const raw=sheet.getUsedRange(false).values,last=raw.findLastIndex(r=>r.slice(0,11).some(v=>text(v)))+1,values=raw.slice(0,last);
 const bands=values.map((v,i)=>({i,value:text(v[0])})).filter(b=>b.value.includes(' · '));
 for(const b of bands)sheet.unmergeCells(`A${b.i+1}:K${b.i+1}`);
 for(let r=last-1;r>=index;r--){const to=sheet.getRangeByIndexes(r+1,0,1,11),from=sheet.getRangeByIndexes(r,0,1,11);to.copyFrom(from,'all');to.format.rowHeight=from.format.rowHeight||60;}
 const row=sheet.getRangeByIndexes(index,0,1,11);row.copyFrom(sheet.getRangeByIndexes(sourceIndex>=index?sourceIndex+1:sourceIndex,0,1,11),'all');row.clear({applyTo:'contents'});
 row.format={fill:'#FFFFFF',font:{color:'#334155',bold:false},rowHeight:60,wrapText:true};
 for(const b of bands){const at=b.i+(b.i>=index?1:0);sheet.mergeCells(`A${at+1}:K${at+1}`);}
 return index;
}
