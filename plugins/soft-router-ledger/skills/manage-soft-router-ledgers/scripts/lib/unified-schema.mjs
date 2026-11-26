import {CURRENT_PHONE_HEADERS,EXPECTED_HEADERS} from './config.mjs';
export const text=v=>v==null?'':String(v).trim();
export const canonical=v=>text(v).replace(/\s+/g,'').toUpperCase();
export const inventoryAddress=v=>text(v).split(/\r?\n/)[0].trim();
export const inventoryBusiness=v=>text(v).split(/\r?\n/).slice(1).join('、').trim();
export const businesses=['夜场','家居','抖音调查','小红书调查'];
export const phonePageFor=business=>business==='家居'?'家居':business==='夜场'?'夜场':'调查';
export function phonePages(wb){
  const names=new Set(wb.worksheets.items.map(s=>s.name)),pages=['家居','调查','夜场'];
  if(pages.some(name=>names.has(name))){
    if(!pages.every(name=>names.has(name))||names.has('手机账号'))throw new Error('手机账号分页不完整或与旧合并页混用；需明确家居、调查、夜场三页。');
    return pages.map(name=>wb.worksheets.getItem(name));
  }
  if(names.has('手机账号'))return [wb.worksheets.getItem('手机账号')];
  throw new Error('手机账号表缺少家居、调查、夜场分页（或旧9列手机账号合并页）。');
}
export function phoneRows(wb){
  const rows=[];const seen=new Set();
  for(const sheet of phonePages(wb)){
    const values=sheet.getUsedRange(false).values;
    const header=values.findIndex(r=>[...CURRENT_PHONE_HEADERS,'业务'].every((h,i)=>r[i]===h));
    if(header<0)throw new Error(sheet.name+'需使用已通过的9列手机底表。');
    for(let i=header+1;i<values.length;i++)if(text(values[i][0])){
      const v=values[i],business=text(v[8]);if(!businesses.includes(business))throw new Error('未知业务：'+business);
      if(sheet.name!=='手机账号'&&phonePageFor(business)!==sheet.name)throw new Error(`${sheet.name}页的${text(v[0])}业务为${business}，不能跨页登记。`);
      const key=business+':'+canonical(v[0]);if(seen.has(key))throw new Error('业务内手机编号重复：'+key);seen.add(key);
      rows.push({sheet,rowIndex:i,phone:text(v[0]),canonical:canonical(v[0]),business,sheetName:sheet.name,model:text(v[1]),region:text(v[2]),xhsAccount:text(v[3]),xhsStatus:text(v[4]),douyinAccount:text(v[5]),douyinStatus:text(v[6]),note:text(v[7]),values:v.slice(0,9)});
    }
  }return rows;
}
export function routeRows(wb){
  const out=[];
  for(let router=1;router<=3;router++){
    const sheet=wb.worksheets.getItem('软路由'+router),values=sheet.getUsedRange(false).values;
    const rows=values.map((v,i)=>({v,i})).filter(({v})=>/^Name([1-9]|[1-5]\d|60)$/.test(text(v[0])));
    if(rows.length!==60||new Set(rows.map(r=>r.v[0])).size!==60)throw new Error('软路由'+router+'的Name1～60不完整或重复。');
    for(const {v,i}of rows)out.push({sheet,router,rowIndex:i,name:text(v[0]),proxy:text(v[1]),region:text(v[2]),phones:v.slice(3,6).map(text).filter(Boolean),status:text(v[6]),note:text(v[7])});
  }return out;
}
export function inventorySections(wb){
  const sheet=wb.worksheets.getItem('IP库存'),values=sheet.getUsedRange(false).values;
  let last=values.length-1;while(last>=0&&!(values[last]||[]).slice(0,9).some(v=>text(v)))last--;
  const headers=values.map((r,i)=>({r,i})).filter(({r})=>EXPECTED_HEADERS.inventory.every((h,c)=>r[c]===h));
  if(headers.length!==2)throw new Error('IP库存应有小红书、抖音两个表头。');
  return headers.map(({i},index)=>({sheet,platform:index===0?'小红书':'抖音',band:i-1,header:i,start:i+1,end:index===0?headers[1].i-2:last}));
}
export function inventoryRows(wb){
  const out=[],seen=new Set();
  for(const section of inventorySections(wb)){
    const values=section.sheet.getUsedRange(false).values;
    for(let i=section.start;i<=section.end;i++){
      const v=values[i]||[];if(!text(v[0]))continue;
      const proxy=inventoryAddress(v[0]);if(seen.has(proxy.toLowerCase()))throw new Error('IP库存重复：'+proxy);seen.add(proxy.toLowerCase());
      out.push({...section,rowIndex:i,proxy,business:inventoryBusiness(v[0]),port:text(v[1]),username:text(v[2]),password:text(v[3]),region:text(v[4]),partition:text(v[5]),expiry:v[6],status:text(v[7]),note:text(v[8]),values:v.slice(0,9)});
    }
  }return out;
}
export function regionPartition(region){
  if(/南京|江苏/.test(region))return '南京及江苏';if(/上海/.test(region))return '上海';
  if(/杭州|浙江/.test(region))return '杭州及浙江';if(/武汉|湖北/.test(region))return '武汉及湖北';
  if(/佛山|广东|广州/.test(region))return '佛山及广东';return text(region)||'待核验';
}
export function writeNote(record,column,note){record.sheet.getRangeByIndexes(record.rowIndex,column,1,1).values=[[note]];record.note=note;}
export function appendNote(record,column,line){writeNote(record,column,[record.note,line].filter(Boolean).join('\n'));}
export function setPhoneBinding(route,phones){if(phones.length>3)throw new Error('槽位最多保留3个历史手机，不允许溢出');route.sheet.getRangeByIndexes(route.rowIndex,3,1,3).values=[[...phones,...Array(3-phones.length).fill('')]];route.phones=phones;}
export function ensurePhoneRow(wb,business,phone){
  if(!businesses.includes(business))throw new Error('新增手机必须明确业务');
  const existing=phoneRows(wb).find(r=>r.business===business&&r.canonical===canonical(phone));if(existing)return existing;
  const pages=phonePages(wb),sheet=pages.find(s=>s.name===phonePageFor(business))||pages[0],values=sheet.getUsedRange(false).values;
  let i=values.findIndex((r,i)=>i>=7&&r.slice(0,9).every(v=>!text(v)));
  if(i<0){i=Math.max(7,values.length);const target=sheet.getRangeByIndexes(i,0,1,9);if(i>7)target.copyFrom(sheet.getRangeByIndexes(i-1,0,1,9),'all');target.clear({applyTo:'contents'});target.format={rowHeight:36,fill:'#FFFFFF',font:{name:'Microsoft YaHei',size:10,color:'#334155',bold:false},wrapText:true,verticalAlignment:'center',horizontalAlignment:'center',borders:{preset:'all',style:'thin',color:'#E2E8F0'}};}
  sheet.getRangeByIndexes(i,0,1,1).setNumberFormat('@');sheet.getRangeByIndexes(i,0,1,9).values=[[phone,'','','','','','','',business]];
  return phoneRows(wb).find(r=>r.business===business&&r.canonical===canonical(phone));
}
export function appendInventory(wb,platform,rows){
  let section=inventorySections(wb).find(s=>s.platform===platform);if(!section)throw new Error('平台只能是小红书或抖音');
  const s=section.sheet,v=s.getUsedRange(false).values;
  let blanks=[];for(let i=section.start;i<=section.end;i++)if(!(v[i]||[]).slice(0,9).some(x=>text(x)))blanks.push(i);
  if(blanks.length<rows.length){
    const count=Math.max(10,rows.length-blanks.length),at=section.end+1;
    if(platform==='小红书'){
      const bottom=inventorySections(wb)[1];s.unmergeCells(`A${bottom.band+1}:I${bottom.band+1}`);
      for(let i=v.length-1;i>=at;i--){s.getRangeByIndexes(i+count,0,1,9).copyFrom(s.getRangeByIndexes(i,0,1,9),'all');s.getRangeByIndexes(i+count,0,1,9).format.rowHeight=s.getRangeByIndexes(i,0,1,9).format.rowHeight||40;}
      s.getRangeByIndexes(at,0,count,9).clear({applyTo:'all'});s.mergeCells(`A${bottom.band+count+1}:I${bottom.band+count+1}`);
    }
    for(let i=at;i<at+count;i++){const t=s.getRangeByIndexes(i,0,1,9);t.clear({applyTo:'all'});t.format={rowHeight:48,fill:'#FFFFFF',font:{name:'Microsoft YaHei',size:10,color:'#334155',bold:false},wrapText:true,verticalAlignment:'center'};}
    // The final empty platform has no populated last row yet. Keep the freshly
    // allocated row indexes instead of rediscovering them from trimmed values.
    blanks.push(...Array.from({length:count},(_,n)=>at+n));
  }
  rows.forEach((row,n)=>{const i=blanks[n];s.getRangeByIndexes(i,0,1,9).values=[row];s.getRangeByIndexes(i,0,1,6).setNumberFormat('@');s.getRangeByIndexes(i,6,1,1).setNumberFormat('yyyy-mm-dd"\n"hh:mm:ss');});
  refreshInventoryCounts(wb);
}
export function refreshInventoryCounts(wb){
  const sections=inventorySections(wb),s=sections[0].sheet;
  const populated=sections.filter(r=>r.end>=r.start);
  const count=(col,criteria)=>populated.map(r=>`COUNTIF(${col}${r.start+1}:${col}${r.end+1},${criteria})`).join('+')||'0';
  s.getRange('B4').formulas=[['='+(populated.map(r=>`COUNTA(A${r.start+1}:A${r.end+1})`).join('+')||'0')]];
  for(const [cell,status]of [['D4','使用中'],['F4','备用'],['B5','停用']])s.getRange(cell).formulas=[['='+count('H',`"${status}"`)]];
  s.getRange('B5').formulas=[['='+count('H','"停用"')+'+'+count('H','"故障"')]];
  for(const [label,cell]of [['A7','B7'],['C7','D7'],['E7','F7'],['G7','H7'],['A8','B8'],['E8','F8'],['G8','H8']])s.getRange(cell).formulas=[[`=IF(${label}="",0,${count('F',label)})`]];
  s.getRange('D8').formulas=[['=B4-SUM(B7,D7,F7,H7,B8,F8,H8)']];
}
export function validateState(bundle){
  const phones=phoneRows(bundle.phones),routes=routeRows(bundle.routes),inventory=inventoryRows(bundle.inventory);
  const bindings=new Map(),ips=new Map();
  for(const r of routes){
    if(r.proxy&&r.proxy!=='1.1.1.1'){if(ips.has(r.proxy))throw new Error('同一IP占用多个槽位：'+r.proxy);ips.set(r.proxy,r);}
    for(const p of r.phones){const k=canonical(p);if(bindings.has(k))throw new Error('手机重复绑定：'+p);bindings.set(k,r);}
  }
  return {phones,routes,inventory,bindings};
}
