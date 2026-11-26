import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import {importXlsx,loadBundle,exportBundle} from './workbook-io.mjs';
import {Workbook} from './runtime.mjs';
import {publishVersion,localVersion,exists,digest} from './version-store.mjs';
import {prepareSyncedMaster,prepareMaster,masterFieldColumn,masterFieldValue} from './master.mjs';
import {text,canonical,businesses,phoneRows,routeRows,inventoryRows,inventorySections,ensurePhoneRow,appendInventory,refreshInventoryCounts,regionPartition,writeNote,appendNote,setPhoneBinding,validateState} from './unified-schema.mjs';
import {activeBackendTasks,buildBackendTaskLine,removeClosedTaskHistory,compactInventoryStateNote,backendInstruction} from './backend-tasks.mjs';
import {normalizeInventory,compactPhones} from './compact-layout.mjs';
import {prepareMonitor} from './monitor.mjs';
const colors={红:{fill:'#FFC7CE',font:{color:'#9C0006',bold:true}},黄:{fill:'#FFF2CC',font:{color:'#9C6500',bold:true}},蓝:{fill:'#DDEBF7',font:{color:'#1F4E78',bold:true}}};
const settlement=new Set(['complete-backend-task','confirm-route-change','resolve-alert','set-backend-status','settle-colors']);
const canon=v=>canonical(v);
const key=r=>r.router+':'+r.name;
const timestamp=()=>new Intl.DateTimeFormat('sv-SE',{timeZone:'Asia/Shanghai',year:'numeric',month:'2-digit',day:'2-digit',hour:'2-digit',minute:'2-digit',hour12:false}).format(new Date());
const shortTime=()=>timestamp().slice(5);
const xhsBusiness=b=>['家居','小红书调查'].includes(b);
const matrix=m=>m.map(row=>row.map(value=>value==null||value===''?null:value));
const dataSignature=w=>JSON.stringify(w.worksheets.items.map(s=>{const v=s.getUsedRange(false).values,f=s.getUsedRange(false).formulas,last=v.findLastIndex((r,i)=>r.some(x=>x!=null&&x!=='')||(f[i]||[]).some(x=>x))+1;return {name:s.name,values:matrix(v.slice(0,last)),formulas:matrix(f.slice(0,last))};}));
function styleKind(r,width){const f=r.sheet.getRangeByIndexes(r.rowIndex,0,1,width).format;const hex=text(f.fill.color?.hex||f.fill.color?.value).toUpperCase();return hex==='#FDE2E2'?'结构红':Object.keys(colors).find(c=>hex===colors[c].fill)||'';}
function mark(r,color,width){const prior=styleKind(r,width);if(prior==='结构红'||prior==='红'&&color!=='红'||prior==='黄'&&color==='蓝')return;const range=r.sheet.getRangeByIndexes(r.rowIndex,0,1,width);range.format=colors[color];}
function clearMark(r,width,remaining=[],preserve=''){
  if(styleKind(r,width)==='结构红')return;
  const next=['红','黄','蓝'].find(c=>remaining.some(t=>t.color===c));
  if(next)mark(r,next,width);else if(preserve)mark(r,preserve,width);else r.sheet.getRangeByIndexes(r.rowIndex,0,1,width).format={fill:'#FFFFFF',font:{color:'#334155',bold:false}};
}
function requireValue(v,label){if(!text(v))throw new Error('缺少'+label);return text(v);}
function routeTarget(state,o,prefix=''){
  const router=Number(o[prefix+'router']),raw=requireValue(o[prefix+'name'],'完整Name');let n=Number(raw.replace(/^Name/i,''));
  if(![1,2,3].includes(router)||!Number.isInteger(n)||n<1||n>60)throw new Error('路由或槽位不合法');
  const ap=text(o[prefix+'ap']).toUpperCase();
  if(ap){if(router!==3||!['AP1','AP2'].includes(ap)||n>30)throw new Error('AP本地Name应为软路由3/AP1或AP2/Name1～30');if(ap==='AP2')n+=30;}
  const r=state.routes.find(r=>r.router===router&&r.name==='Name'+n);if(!r)throw new Error('找不到槽位');return r;
}
function findPhone(state,o,required=true){
  const id=canon(requireValue(o.phone,'完整手机编号')),business=text(o.business||o.sheet);
  const rows=state.phones.filter(p=>p.canonical===id&&(!business||p.business===business));
  if(rows.length>1||required&&rows.length!==1)throw new Error('手机匹配不唯一，请明确业务和完整编号');return rows[0];
}
function findIp(state,ip){const rows=state.inventory.filter(r=>r.proxy===ip);if(rows.length!==1)throw new Error('IP库存缺失或不唯一：'+ip);return rows[0];}
function tasks(state){return state.routes.flatMap(r=>activeBackendTasks(r.note,{router:r.router,name:r.name}).map(t=>({...t,route:r})));}
function count(note){const all=[...text(note).matchAll(/累计(\d+)次/g)];return all.length?Number(all.at(-1)[1]):null;}
function currentCount(state,ip){return state.routes.filter(r=>r.proxy===ip).flatMap(r=>r.phones).filter(id=>state.phones.some(p=>p.canonical===canon(id)&&xhsBusiness(p.business))).length;}
function setCount(ip,value,pending=false){const note=ip.note.split('\n').filter(line=>!/^累计\d+次(?:｜历史待核验)?$/.test(line)).join('\n');writeNote(ip,8,[note,`累计${value}次${pending?'｜历史待核验':''}`].filter(Boolean).join('\n'));}
function seedCount(state,ip){const n=count(ip.note);if(n!==null)return n;const base=currentCount(state,ip.proxy);setCount(ip,base,true);return base;}
function reserveCheck(state,ip,except){if(tasks(state).some(t=>t.targetIp===ip&&(!except||key(t.route)!==key(except))))throw new Error('IP已被其他活动任务预留');}
function capacityCheck(state,route,business,ip,excludePhone=''){
  if(route.status==='关闭')throw new Error('目标槽位已关闭');if(tasks(state).some(t=>key(t.route)===key(route)))throw new Error('目标槽位有未完成任务');
  const peers=route.phones.filter(p=>canon(p)!==canon(excludePhone));
  if(peers.length>=2)throw new Error('目标槽位已满2号，历史3号配置不再加号');
  const expected=xhsBusiness(business)?'小红书':'抖音';if(ip.platform!==expected)throw new Error('目标IP平台与业务不匹配');
  if(peers.some(id=>!state.phones.some(p=>p.canonical===canon(id)&&xhsBusiness(p.business)===xhsBusiness(business))))throw new Error('不能混用抖音与小红书IP');
  if(peers.some(id=>state.phones.find(p=>p.canonical===canon(id))?.business!==business))throw new Error('不能自动跨业务共用IP');
  const risk=styleKind(ip,9);if(risk==='红'||risk==='结构红'||ip.status==='停用')throw new Error('风险或停用IP不能用于上号');
  reserveCheck(state,ip.proxy,route);
}
function taskLine(route,color,{phone='',action='台账修改',currentIp=route.proxy,targetIp=route.proxy,pendingType='backend',result='',preservePrior=true}={}){
  const prior=styleKind(route,8);const keep=preservePrior&&prior&&prior!=='蓝'&&!activeBackendTasks(route.note).length?`保留原${prior}`:'';
  return buildBackendTaskLine({timestamp:shortTime(),color,router:route.router,name:route.name,phone,subject:route.name,action,currentIp,targetIp,pendingType,result:[result,keep].filter(Boolean).join('；')});
}
function cleanup(route,task,phone,ip,state){
  const keep=(task.raw.match(/保留原(红|黄)/)||[])[1]||'';
  writeNote(route,7,removeClosedTaskHistory(route.note,task));
  if(phone)writeNote(phone,7,removeClosedTaskHistory(phone.note,task));
  if(ip)writeNote(ip,8,removeClosedTaskHistory(ip.note,task));
  const remaining=activeBackendTasks(route.note,{router:route.router,name:route.name});clearMark(route,8,remaining,keep);
  if(phone)clearMark(phone,9,activeBackendTasks(phone.note),keep);
}
async function backendRows(options){
  const out=[],seen=new Set();
  for(let router=1;router<=3;router++){
    const file=options['backend-route'+router];if(!file)continue;
    const data=await fs.readFile(path.resolve(file));let values;
    if(data[0]===80&&data[1]===75){const wb=await importXlsx(path.resolve(file));values=wb.worksheets.getItemAt(0).getUsedRange(false).values;}
    else{
      const raw=data.toString('utf8').replace(/^\uFEFF/,'');if(raw.includes('<table'))throw new Error('HTML格式的xls请先转换为CSV或xlsx；不猜测AP来源。');
      const wb=await Workbook.fromCSV(raw,{sheetName:'后台'});values=wb.worksheets.getItem('后台').getUsedRange(false).values;
    }
    const index=values.findIndex(r=>r.includes('ID')&&r.includes('代理IP'));if(index<0)throw new Error('后台文件缺少ID、代理IP字段');const headers=values[index],id=headers.indexOf('ID'),ip=headers.indexOf('代理IP');
    for(const row of values.slice(index+1)){
      let name=text(row[id]);if(!name)continue;if(/^\d+$/.test(name))name='Name'+name;
      const n=Number(name.replace('Name',''));if(!Number.isInteger(n)||n<1)throw new Error('后台ID无效');
      if(n>60){if(text(row[ip])&&text(row[ip])!=='1.1.1.1')throw new Error('后台存在Name60范围外的已配置IP');continue;}
      const k=router+':'+name;if(seen.has(k))throw new Error('后台槽位重复：'+k);seen.add(k);out.push({router,name,proxy:text(row[ip]),region:text(row[headers.indexOf('地区')])});
    }
  }if(!out.length)throw new Error('请明确提供backend-route1/2/3的SK5全局编号数据');return out;
}

export async function runUnified(root,source,command,options={}){
  const started=Date.now();const bundle=await loadBundle(source);let state=validateState(bundle);
  const originals=Object.fromEntries(Object.entries(bundle).map(([k,w])=>[k,dataSignature(w)]));
  const dirty=new Set(),lines=[],fieldChanges=[],masterOnlyFields=[],touchedFields=new Set();let operations=[],masterCache,expectedMasterHash;
  const mutate=k=>dirty.add(k);
  const refresh=()=>{state=validateState(bundle);return state;};
  async function perform(cmd,o){
    if(cmd==='update-phone-fields'||cmd==='update-master-fields'){
      const entries=o['entries-file']?JSON.parse(await fs.readFile(path.resolve(o['entries-file']),'utf8')):o.entries?(typeof o.entries==='string'?JSON.parse(o.entries):o.entries):[{business:o.business||o.sheet,phone:o.phone,fields:typeof o.fields==='string'?JSON.parse(o.fields):o.fields}];
      if(!Array.isArray(entries)||!entries.length)throw new Error('至少提供一条资料修改');const touched=new Set();
      for(const e of entries){
        const p=findPhone(state,{...e,business:e.business||e.sheet});if(!e.fields||typeof e.fields!=='object')throw new Error('缺少字段');
        for(const [field,value]of Object.entries(e.fields)){
          if(value!==null&&typeof value!=='string'||typeof value==='string'&&value.startsWith('='))throw new Error('资料值必须是文本，不能写公式');
          const logicalField=cmd==='update-master-fields'?(masterFieldColumn[field]??field):field;
          const k=p.business+':'+p.phone+':'+logicalField;if(touched.has(k)||touchedFields.has(k))throw new Error('同批重复修改同一字段');touched.add(k);touchedFields.add(k);
          if(cmd==='update-master-fields'){
            if(!['抖音状态','抖音状态/上次更新日期','抖音是否推流/推流日期','小红书状态','小红书状态/上次更新日期','小红书是否推流/推流日期'].includes(field))throw new Error('总表专属字段只允许平台状态、更新时间或推流信息');
            if(!masterCache){expectedMasterHash=digest(await fs.readFile(path.join(root,'业务总表.xlsx')));masterCache=prepareMaster(await importXlsx(path.join(root,'业务总表.xlsx')));}
            const page=p.business==='家居'?'家居':p.business==='夜场'?'夜场':'调查';
            const values=masterCache.worksheets.getItem(page).getUsedRange(false).values,row=values.find(r=>canon(r[0])===p.canonical),col=masterFieldColumn[field];
            if(text(row?.[col])!==masterFieldValue(field,value,row?.[col]))masterOnlyFields.push({business:p.business,phone:p.phone,field,value});continue;
          }
          const fields=['手机编号','设备型号','地区','小红书账号','小红书状态','抖音账号','抖音状态','备注','业务'],c=fields.indexOf(field);
          if(c<=0||c===8)throw new Error('不能通过资料修改编号或业务');
          if(p.business==='夜场'&&field==='抖音状态'&&value&&!['IP','蓝V','手机卡'].includes(value))throw new Error('夜场分类仅允许IP、蓝V、手机卡；实际状态请用update-master-fields');
          const before=text(p.values[c]);if(before===text(value))continue;
          p.sheet.getRangeByIndexes(p.rowIndex,c,1,1).values=[[value||'']];fieldChanges.push({phone:p.phone,business:p.business,field,before,after:value||''});mutate('phones');
          lines.push(`${p.business}${p.phone}号的${field}改为“${value||'空白'}”。`);
        }
      }
    }else if(cmd==='add-ips-to-inventory'){
      const platform=text(o.platform||o['inventory-sheet']||'小红书').replace('专用','');if(!['小红书','抖音'].includes(platform))throw new Error('平台只能是小红书或抖音');
      const raw=o['entries-file']?await fs.readFile(path.resolve(o['entries-file']),'utf8'):o.entries;
      const used=new Set(state.inventory.map(i=>i.proxy.toLowerCase()));const rows=text(raw).split(/\r?\n/).filter(Boolean).map((line,i)=>{
        const p=line.split('|').map(text);if(p.length<5||p.length>6||p.slice(0,5).some(x=>!x)||!p[0].includes('.'))throw new Error('第'+(i+1)+'行应为IP|端口|用户名|密码|到期时间[|地区]');
        if(used.has(p[0].toLowerCase()))throw new Error('重复IP：'+p[0]);used.add(p[0].toLowerCase());
        const match=p[4].match(/^(\d{4}-\d{2}-\d{2})(?:[ T](\d{2}:\d{2}(?::\d{2})?))?$/);if(!match)throw new Error('到期时间格式无效');
        const datetime=match[1]+'T'+(match[2]||'00:00:00');const date=new Date(datetime+'Z');if(Number.isNaN(date.getTime())||date.toISOString().slice(0,10)!==match[1])throw new Error('到期日期无效');
        const serial=date.getTime()/86400000+25569,region=p[5]||o.region||'待核验';if(o.business&&!businesses.includes(o.business))throw new Error('未知库存业务');return [p[0]+(o.business?'\n'+o.business:''),p[1],p[2],p[3],region,regionPartition(region),serial,'备用',''];
      });if(!rows.length)throw new Error('没有IP资料');appendInventory(bundle.inventory,platform,rows);mutate('inventory');lines.push(`${platform}库存新增${rows.length}个IP，先放备用。`);
    }else if(cmd==='stage-ips-to-empty-names'){
      const raw=o['entries-file']?await fs.readFile(path.resolve(o['entries-file']),'utf8'):o.entries;
      const input=text(raw).split(/\r?\n/).filter(Boolean);const missing=input.filter(line=>!state.inventory.some(ip=>ip.proxy===line.split('|')[0].trim()));
      if(missing.length){await perform('add-ips-to-inventory',{entries:missing.join('\n'),platform:'小红书',region:o.region});refresh();}
      const ips=input.map(line=>findIp(state,line.split('|')[0].trim()));if(new Set(ips.map(i=>i.proxy)).size!==ips.length)throw new Error('同批重复IP');
      const explicit=text(o.targets).split(',').filter(Boolean).map(t=>{const m=t.match(/^软路由([123])-(Name\d+)$/);if(!m)throw new Error('目标格式为软路由N-NameN');return routeTarget(state,{router:m[1],name:m[2]});});
      const free=state.routes.filter(r=>(!r.proxy||r.proxy==='1.1.1.1')&&!r.phones.length&&r.status!=='关闭'&&!tasks(state).some(t=>key(t.route)===key(r)));
      const targets=explicit.length?explicit:free.slice(0,ips.length);if(targets.length!==ips.length||new Set(targets.map(key)).size!==targets.length)throw new Error('目标槽位数量不足或重复');
      for(let i=0;i<ips.length;i++){
        const ip=ips[i],r=targets[i];if(!free.some(f=>key(f)===key(r))||ip.platform!=='小红书'||ip.status!=='备用'||['红','结构红'].includes(styleKind(ip,9))||state.routes.some(s=>s.proxy===ip.proxy))throw new Error('空槽配置要求唯一的小红书备用IP');reserveCheck(state,ip.proxy);
        const line=taskLine(r,'蓝',{action:'配置IP',targetIp:ip.proxy});r.sheet.getRangeByIndexes(r.rowIndex,1,1,2).values=[[ip.proxy,ip.region]];appendNote(r,7,line);mark(r,'蓝',8);mutate('routes');
        lines.push(`软路由${r.router}/${r.name}预配置${ip.proxy}，已标蓝，库存仍为备用，等后台完成。`);
      }
    }else if(cmd==='add-account'){
      let p=findPhone(state,o,false);const business=p?.business||text(o.business||o.sheet);if(!businesses.includes(business))throw new Error('新手机必须明确业务');
      const id=requireValue(o.phone,'手机编号');if(state.bindings.has(canon(id)))return;
      const route=routeTarget(state,o),ip=findIp(state,requireValue(o.ip,'IP'));
      if(route.proxy&&route.proxy!=='1.1.1.1'&&route.proxy!==ip.proxy)throw new Error('目标槽位当前IP与指定IP不同');
      if(state.routes.some(r=>key(r)!==key(route)&&r.proxy===ip.proxy))throw new Error('IP已在其他槽位使用');
      capacityCheck(state,route,business,ip);if(!p){p=ensurePhoneRow(bundle.phones,business,id);mutate('phones');}
      seedCount(state,ip);const old=route.proxy;
      route.sheet.getRangeByIndexes(route.rowIndex,1,1,2).values=[[ip.proxy,ip.region]];setPhoneBinding(route,[...route.phones,id]);
      const line=taskLine(route,'蓝',{phone:id,action:'加号',currentIp:old,targetIp:ip.proxy});appendNote(route,7,line);appendNote(p,7,line);mark(route,'蓝',8);mark(p,'蓝',9);
      if(business==='夜场'){p.sheet.getRangeByIndexes(p.rowIndex,2,1,1).values=[['武汉']];if(!p.douyinStatus)p.sheet.getRangeByIndexes(p.rowIndex,6,1,1).values=[['IP']];}
      else p.sheet.getRangeByIndexes(p.rowIndex,2,1,1).values=[[ip.region]];
      ['routes','inventory','phones'].forEach(mutate);lines.push(`${business}${id}号登记到软路由${route.router}/${route.name}，已标蓝，等后台完成；累计次数暂不增加。`);
    }else if(['offboard-account','ban-account','logout-account'].includes(cmd)){
      const p=findPhone(state,o);const platform=text(o.platform);
      if(platform){
        if(!['小红书','抖音'].includes(platform))throw new Error('平台只能是小红书或抖音');
        const c=platform==='小红书'?3:5;p.sheet.getRangeByIndexes(p.rowIndex,c,1,1).values=[['']];
        if(!(p.business==='夜场'&&platform==='抖音'))p.sheet.getRangeByIndexes(p.rowIndex,c+1,1,1).values=[['']];
        fieldChanges.push({business:p.business,phone:p.phone,field:platform+'账号',before:p.values[c],after:''});mutate('phones');
        lines.push(`${p.business}${p.phone}号只下掉${platform}，保留另一平台和原网络关系。`);return;
      }
      const route=state.bindings.get(p.canonical);if(!route)throw new Error('该手机没有软路由绑定；只下平台账号时请指定platform');
      if(o.router||o.name){const specified=routeTarget(state,o);if(key(specified)!==key(route))throw new Error('指定槽位与手机实际绑定不同');}
      if(tasks(state).some(t=>t.phone&&canon(t.phone)===p.canonical))throw new Error('该手机有活动加号，请先完成或取消');
      const reason=cmd==='ban-account'?'封禁':cmd==='logout-account'?'掉线':requireValue(o.reason,'下号原因');if(!['封禁','掉线','消耗'].includes(reason))throw new Error('下号原因应为封禁、掉线或消耗');
      const ip=findIp(state,route.proxy),color=reason==='封禁'?'红':'黄';seedCount(state,ip);setPhoneBinding(route,route.phones.filter(id=>canon(id)!==p.canonical));
      p.sheet.getRangeByIndexes(p.rowIndex,0,1,9).clear({applyTo:'contents'});clearMark(p,9);
      if(o['keep-ip']){
        if(reason==='封禁')throw new Error('封禁风险不能直接按可用IP结算，请先核实风险');
        ip.sheet.getRangeByIndexes(ip.rowIndex,7,1,1).values=[[route.phones.length?'使用中':'备用']];
        route.sheet.getRangeByIndexes(route.rowIndex,6,1,1).values=[[route.phones.length?'使用中':'空闲']];
        appendNote(route,7,`${p.phone}账号${reason}下号，原IP按用户确认保留可用。`);
        ['routes','inventory','phones'].forEach(mutate);lines.push(`${p.phone}账号${reason}下号，IP保留${route.phones.length?'在用':'备用'}，累计不减少。`);return;
      }
      const line=taskLine(route,color,{phone:p.phone,action:color==='红'?'换IP':'观察IP'});appendNote(route,7,line);appendNote(ip,8,line);mark(route,color,8);mark(ip,color,9);
      ['routes','inventory','phones'].forEach(mutate);lines.push(`${p.business}${p.phone}号因${reason}下号，原IP标${color}，累计次数不减少。`);
    }else if(cmd==='replace-ip'){
      const route=routeTarget(state,o),ip=findIp(state,requireValue(o['new-ip'],'新IP'));if(route.proxy===ip.proxy)return;
      if(tasks(state).some(t=>key(t.route)===key(route)&&t.color==='蓝'))throw new Error('槽位仍有蓝色任务');
      if(state.routes.some(r=>key(r)!==key(route)&&r.proxy===ip.proxy))throw new Error('新IP已占用');reserveCheck(state,ip.proxy,route);
      const risk=styleKind(ip,9);if(['红','结构红'].includes(risk)||ip.status==='停用')throw new Error('新IP为风险或停用');
      const old=findIp(state,route.proxy);if(old.platform!==ip.platform)throw new Error('换IP不能跨平台');seedCount(state,old);seedCount(state,ip);
      const color=styleKind(old,9)==='红'?'红':'黄',oldIP=route.proxy;
      // Close only the previous task for this slot; its standalone issue text is retained.
      const previous=activeBackendTasks(route.note,{router:route.router,name:route.name});for(const t of previous){writeNote(route,7,removeClosedTaskHistory(route.note,t));writeNote(old,8,removeClosedTaskHistory(old.note,t));}
      route.sheet.getRangeByIndexes(route.rowIndex,1,1,2).values=[[ip.proxy,ip.region]];
      const inherited=(previous.map(t=>t.raw.match(/保留原(红|黄)/)?.[0]).find(Boolean))||'';
      const line=taskLine(route,color,{action:'换IP',currentIp:oldIP,targetIp:ip.proxy,preservePrior:false,result:inherited});appendNote(route,7,line);appendNote(old,8,line);appendNote(ip,8,line);mark(route,color,8);
      for(const id of route.phones){const p=state.phones.find(p=>p.canonical===canon(id));if(p&&p.business!=='夜场')p.sheet.getRangeByIndexes(p.rowIndex,2,1,1).values=[[ip.region]];}
      ['routes','inventory','phones'].forEach(mutate);lines.push(`软路由${route.router}/${route.name}登记换IP：${oldIP} → ${ip.proxy}，原操作色保留，等后台完成。`);
    }else if(cmd==='move-slot'){
      const p=findPhone(state,o),from=state.bindings.get(p.canonical),to=routeTarget(state,o,'to-');if(!from)throw new Error('手机没有旧槽位');if(key(from)===key(to))return;
      if(tasks(state).some(t=>key(t.route)===key(from)&&!/故障|报修/.test(t.actionText+' '+t.result)))throw new Error('原槽位有未完成任务');
      const ip=findIp(state,to.proxy);capacityCheck(state,to,p.business,ip,p.phone);
      setPhoneBinding(from,from.phones.filter(id=>canon(id)!==p.canonical));setPhoneBinding(to,[...to.phones,p.phone]);
      for(const r of [from,to]){const line=taskLine(r,'蓝',{action:'台账修改',pendingType:'confirmation',result:'换槽位；不计次'});appendNote(r,7,line);mark(r,'蓝',8);}
      if(p.business!=='夜场')p.sheet.getRangeByIndexes(p.rowIndex,2,1,1).values=[[ip.region]];
      ['routes','phones'].forEach(mutate);lines.push(`${p.business}${p.phone}号从软路由${from.router}/${from.name}移到软路由${to.router}/${to.name}，两处标蓝待确认；不重复累计上号。`);
    }else if(cmd==='extend-expiry'){
      const months=Number(o.months);if(!Number.isInteger(months)||!months)throw new Error('月份应为非零整数');
      for(const ip of state.inventory){
        if(typeof ip.expiry!=='number')continue;const date=new Date((ip.expiry-25569)*86400000),day=date.getUTCDate();date.setUTCDate(1);date.setUTCMonth(date.getUTCMonth()+months);const end=new Date(Date.UTC(date.getUTCFullYear(),date.getUTCMonth()+1,0)).getUTCDate();date.setUTCDate(Math.min(day,end));
        ip.sheet.getRangeByIndexes(ip.rowIndex,6,1,1).values=[[date.getTime()/86400000+25569]];
      }mutate('inventory');lines.push(`库存IP到期日顺延${months}个月，保留原时分秒。`);
    }else if(cmd==='mark-route-row'){
      const route=routeTarget(state,o);route.sheet.getRangeByIndexes(route.rowIndex,0,1,8).format={fill:'#FDE2E2',font:{color:'#C00000',bold:true}};mutate('routes');lines.push(`软路由${route.router}/${route.name}标记结构红，后续普通消色不清除它。`);
    }else if(cmd==='sync-backend'){
      if(!o['accept-backend']||!o.confirm)throw new Error('以后台覆盖必须是用户明确指令并传accept-backend和confirm');
      const rows=await backendRows(o);
      for(const data of rows){const route=state.routes.find(r=>r.router===data.router&&r.name===data.name);if(route.proxy===data.proxy)continue;
        if(tasks(state).some(t=>key(t.route)===key(route)))throw new Error('后台覆盖目标有活动任务');if(data.proxy&&data.proxy!=='1.1.1.1')findIp(state,data.proxy);
        const line=taskLine(route,'蓝',{action:'台账修改',currentIp:route.proxy,targetIp:data.proxy,pendingType:'confirmation'});
        route.sheet.getRangeByIndexes(route.rowIndex,1,1,1).values=[[data.proxy]];appendNote(route,7,line);mark(route,'蓝',8);mutate('routes');lines.push(`软路由${route.router}/${route.name}按后台更新IP，标蓝待确认。`);
      }
    }else if(cmd==='set-backend-status'){
      if(o.status!=='verified')throw new Error('待办颜色只能由实际登记操作产生');
      const ids=text(o.phones||o.phone).split(',').filter(Boolean);if(!ids.length)throw new Error('需明确手机');
      for(const id of ids){await perform('complete-backend-task',{...o,phone:id});refresh();}
    }else if(settlement.has(cmd)){
      if(!o.confirm)throw new Error('消色结算必须有用户明确完成确认，再传--confirm');
      if(cmd==='settle-colors'){
        if(!o.all&&!o.router&&!o.phone&&!o.ip)throw new Error('批量消色需明确all或手机、IP、路由范围');
        const rs=state.routes.filter(r=>(!o.router||r.router===Number(o.router))&&(!o.phone||r.phones.some(id=>canon(id)===canon(o.phone)))&&(!o.ip||r.proxy===o.ip));
        const ips=new Set(rs.map(r=>r.proxy)),ids=new Set(rs.flatMap(r=>r.phones).map(canon));
        for(const [records,width,col,k] of [[rs,8,7,'routes'],[state.inventory.filter(i=>o.all||ips.has(i.proxy)),9,8,'inventory'],[state.phones.filter(p=>o.all||ids.has(p.canonical)),9,7,'phones']])for(const r of records){
          const pending=activeBackendTasks(r.note);if(pending.some(t=>t.color==='蓝'&&t.pendingType==='backend'))throw new Error('存在尚需累计/库存结算的蓝待后台任务，请先按具体任务完成，不能仅消色');
          for(const t of pending.filter(t=>['黄','蓝'].includes(t.color))){
            writeNote(r,col,removeClosedTaskHistory(r.note,t));
            if(k==='routes'&&t.pendingType==='confirmation'&&/换槽位/.test(t.raw)){
              const ip=state.inventory.find(i=>i.proxy===r.proxy);
              if(ip&&!['红','结构红'].includes(styleKind(ip,9))){ip.sheet.getRangeByIndexes(ip.rowIndex,7,1,1).values=[[r.phones.length?'使用中':'备用']];mutate('inventory');}
              if(!activeBackendTasks(r.note).some(t=>t.color==='红'))r.sheet.getRangeByIndexes(r.rowIndex,6,1,1).values=[[r.phones.length?'使用中':'空闲']];
            }
          }
          for(let c=0;c<width;c++){const cell=r.sheet.getRangeByIndexes(r.rowIndex,c,1,1),fill=text(cell.format.fill.color?.hex).toUpperCase();if(['#DDEBF7','#FFF2CC'].includes(fill)){cell.format={fill:'#FFFFFF',font:{color:'#334155',bold:false}};mutate(k);}}
        }
        lines.push('按用户明确确认结算指定黄蓝标记；红色、未知日期及账号状态保留。');return;
      }
      if(cmd==='resolve-alert'){
        const ip=findIp(state,requireValue(o.ip,'IP'));if(tasks(state).some(t=>t.currentIp===ip.proxy||t.targetIp===ip.proxy))throw new Error('IP仍有活动任务，不能直接解除');
        throw new Error('未找到可由本流程安全清除的活动任务；人工标色不自动清除。');
      }
      let selected=tasks(state);
      if(o.phone)selected=selected.filter(t=>canon(t.phone)===canon(o.phone));
      if(o.router||o.name){const r=routeTarget(state,o);selected=selected.filter(t=>key(t.route)===key(r));}
      if(cmd==='confirm-route-change')selected=selected.filter(t=>t.pendingType==='confirmation');else selected=selected.filter(t=>t.pendingType!=='confirmation');
      if(!o.phone&&!o.router)throw new Error('需明确要完成的手机或槽位');if(!selected.length)return;if(selected.length!==1)throw new Error('待办不唯一，请明确槽位及任务类型');
      const t=selected[0],route=t.route,p=state.phones.find(p=>p.canonical===canon(t.phone));
      if(t.pendingType==='confirmation'){
        cleanup(route,t,p,null,state);mutate('routes');if(p)mutate('phones');lines.push(`已按用户确认完成软路由${route.router}/${route.name}的修改，清除对应蓝色。`);
        if(/换槽位/.test(t.raw)){
          const ip=state.inventory.find(i=>i.proxy===route.proxy);
          if(ip&&!['红','结构红'].includes(styleKind(ip,9))){ip.sheet.getRangeByIndexes(ip.rowIndex,7,1,1).values=[[route.phones.length?'使用中':'备用']];mutate('inventory');}
          if(!activeBackendTasks(route.note).some(t=>t.color==='红'))route.sheet.getRangeByIndexes(route.rowIndex,6,1,1).values=[[route.phones.length?'使用中':'空闲']];
        }
      }else{
        if(t.color==='红'&&t.currentIp===t.targetIp&&!(o.repaired&&/故障|报修/.test(t.actionText+' '+t.result)))throw new Error('红色风险需换IP；故障修复须明确repaired，不能直接消色');
        if(t.color==='黄'&&t.currentIp===t.targetIp&&!o['keep-ip'])throw new Error('保留原IP需明确--keep-ip');
        const ip=findIp(state,t.targetIp||route.proxy),old=state.inventory.find(i=>i.proxy===t.currentIp);
        const amount=t.color==='蓝'?(p&&xhsBusiness(p.business)?1:0):(t.currentIp!==t.targetIp?route.phones.filter(id=>state.phones.some(p=>p.canonical===canon(id)&&xhsBusiness(p.business))).length:0);
        setCount(ip,(count(ip.note)??currentCount(state,ip.proxy))+amount,ip.note.includes('历史待核验'));
        ip.sheet.getRangeByIndexes(ip.rowIndex,7,1,1).values=[[route.phones.length?'使用中':'备用']];
        cleanup(route,t,p,ip,state);
        if(old&&old.proxy!==ip.proxy){writeNote(old,8,removeClosedTaskHistory(old.note,t));if(!state.routes.some(r=>r.proxy===old.proxy)){old.sheet.getRangeByIndexes(old.rowIndex,7,1,1).values=[['待核验']];clearMark(old,9,activeBackendTasks(old.note));}}
        else clearMark(ip,9,activeBackendTasks(ip.note));
        ['routes','inventory'].forEach(mutate);if(p)mutate('phones');lines.push(`已按用户确认完成软路由${route.router}/${route.name}${p?'、'+p.phone+'号':''}，结算库存并清除本次操作色。`);
      }
    }else if(cmd==='cancel-add-task'){
      if(!o.confirm)throw new Error('取消待办需明确用户指令');const p=findPhone(state,o),ts=tasks(state).filter(t=>t.color==='蓝'&&canon(t.phone)===p.canonical);if(ts.length!==1)throw new Error('没有唯一的待完成加号');
      const t=ts[0],r=t.route,ip=findIp(state,t.targetIp);setPhoneBinding(r,r.phones.filter(id=>canon(id)!==p.canonical));cleanup(r,t,p,ip,state);
      p.sheet.getRangeByIndexes(p.rowIndex,0,1,9).clear({applyTo:'contents'});
      if(!r.phones.length&&t.currentIp!==t.targetIp)r.sheet.getRangeByIndexes(r.rowIndex,1,1,2).values=[[t.currentIp||'','']];
      ['routes','inventory','phones'].forEach(mutate);lines.push(`取消${p.phone}号的待完成加号，累计次数没增加。`);
    }else if(cmd==='fault-ip'){
      const ip=findIp(state,requireValue(o.ip,'故障IP'));ip.sheet.getRangeByIndexes(ip.rowIndex,7,1,1).values=[['故障']];mark(ip,'红',9);
      const rs=state.routes.filter(r=>r.proxy===ip.proxy);
      if(!rs.length)appendNote(ip,8,requireValue(o.reason||'用户反馈连接故障','故障原因'));
      for(const r of rs){const line=taskLine(r,'红',{action:'故障报修',result:o.reason||'用户反馈连接故障'});appendNote(r,7,line);appendNote(ip,8,line);mark(r,'红',8);}
      ['routes','inventory'].forEach(mutate);lines.push(`${ip.proxy}故障，库存标红，等待修复或替换；未自动移除同槽手机。`);
    }else if(cmd==='flag-ip'){
      const ip=findIp(state,o.ip),color=requireValue(o.level,'红/黄级别');if(!['红','黄'].includes(color))throw new Error('级别只能红或黄');
      const rs=state.routes.filter(r=>r.proxy===ip.proxy);if(!rs.length)throw new Error('未绑定IP的风险请用备注登记，不能伪造槽位任务');
      for(const r of rs){const line=taskLine(r,color,{action:color==='红'?'换IP':'观察IP',result:requireValue(o.reason,'原因')});appendNote(r,7,line);appendNote(ip,8,line);mark(r,color,8);}mark(ip,color,9);['routes','inventory'].forEach(mutate);lines.push(`${ip.proxy}标${color}：${o.reason}。`);
    }else if(cmd==='set-ip-count'){
      const ip=findIp(state,o.ip),n=Number(o.count);if(!Number.isInteger(n)||n<0)throw new Error('累计次数应为非负整数');if(count(ip.note)===n&&!ip.note.includes('历史待核验'))return;setCount(ip,n);mutate('inventory');lines.push(`${ip.proxy}累计上号次数核准为${n}次。`);
    }else if(cmd==='sync-phone-regions'){
      for(const p of state.phones)if(p.business!=='夜场'){const region=state.bindings.get(p.canonical)?.region||'';if(p.region!==region){p.sheet.getRangeByIndexes(p.rowIndex,2,1,1).values=[[region]];mutate('phones');}}
      if(dirty.size)lines.push('按当前绑定同步手机地区。');
    }else if(cmd==='archive-current'||cmd==='migrate-layout'){
      if(cmd==='migrate-layout')mutate('routes');
      if(cmd==='migrate-layout'&&o['business-map']){
        const map=typeof o['business-map']==='string'?JSON.parse(o['business-map']):o['business-map'];
        for(const [proxy,business] of Object.entries(map)){if(!businesses.includes(business))throw new Error('未知库存业务');const ip=findIp(state,proxy);ip.sheet.getRangeByIndexes(ip.rowIndex,0,1,1).values=[[ip.proxy+'\n'+business]];mutate('inventory');}
      }
      lines.push(cmd==='migrate-layout'?'按新规范整理IP业务显示、状态顺序和总表空行。':'将当前完整三表补归档。');
    }
    else throw new Error('统一底表入口暂不接受该命令：'+cmd+'；不得调用旧发布流程。');
  }

  if(['query-phone','list-backend-tasks','list-alerts','audit','recommend-add-account','sync-backend'].includes(command)&&!(command==='sync-backend'&&options['accept-backend'])){
    if(command==='query-phone'){const p=findPhone(state,options),r=state.bindings.get(p.canonical);return {ok:true,phone:p.phone,business:p.business,route:r?{router:r.router,name:r.name,ip:r.proxy}:null,accounts:{小红书:p.xhsAccount,抖音:p.douyinAccount},tasks:tasks(state).filter(t=>r&&key(t.route)===key(r)).map(backendInstruction)};}
    if(command==='recommend-add-account'){
      const business=findPhone(state,options,false)?.business||options.business;if(!businesses.includes(business))throw new Error('请明确业务');
      const candidates=[];for(const r of state.routes){const ip=state.inventory.find(i=>i.proxy===r.proxy);if(!ip||options.region&&ip.region!==options.region)continue;try{capacityCheck(state,r,business,ip);if(['使用中','备用'].includes(ip.status))candidates.push({router:r.router,name:r.name,ap:r.router===3?(Number(r.name.slice(4))>30?'AP2':'AP1'):null,localName:r.router===3?'Name'+((Number(r.name.slice(4))-1)%30+1):r.name,wifi:r.note.match(/WiFi[：:]\s*([^；;\n]+)/i)?.[1]||'',ip:ip.proxy,region:ip.region,expiryKnown:typeof ip.expiry==='number',current:r.phones.length,phones:r.phones,shared:r.phones.length>0});}catch{}}
      return {ok:true,candidates:candidates.sort((a,b)=>a.current-b.current),spareIps:state.inventory.filter(i=>i.status==='备用'&&i.platform===(xhsBusiness(business)?'小红书':'抖音')&&(!options.region||i.region===options.region)&&!state.routes.some(r=>r.proxy===i.proxy)&&!tasks(state).some(t=>t.targetIp===i.proxy)).map(i=>({ip:i.proxy,region:i.region}))};
    }
    if(command==='sync-backend'){const rows=await backendRows(options);return {ok:true,readOnly:true,differences:rows.flatMap(b=>{const r=state.routes.find(r=>r.router===b.router&&r.name===b.name);return r.proxy===b.proxy?[]:[{router:b.router,name:b.name,ledgerIP:r.proxy,backendIP:b.proxy}];}),colorsCleared:false};}
    return {ok:true,readOnly:true,counts:{phones:state.phones.length,IPs:state.inventory.length,slots:state.routes.length},tasks:tasks(state).map(backendInstruction),unboundPhones:state.phones.filter(p=>!state.bindings.has(p.canonical)&&!p.note.includes('手机号')).map(p=>p.phone)};
  }
  if(command==='batch'){
    operations=options['entries-file']?JSON.parse(await fs.readFile(path.resolve(options['entries-file']),'utf8')):JSON.parse(options.entries||'[]');
    if(!Array.isArray(operations)||!operations.length)throw new Error('批量任务不能为空');
    // Preserve user order: a mixed batch archives the real changes once; only all-settlement batches update in place.
    for(const operation of operations){await perform(operation.command,operation.options||{});refresh();}
  }else{operations=[{command,options}];await perform(command,options);refresh();}
  // Protect standalone manual colors; only task-owning branches can clear them.
  if(!dirty.size&&!masterOnlyFields.length&&!['archive-current','migrate-layout'].includes(command))return {ok:true,noChange:true,operation:command,reason:'没有实际变化，未生成归档。',sourceVersion:source.timestamp,timing:{totalMs:Date.now()-started}};
  if(options['dry-run'])return {ok:true,dryRun:true,operation:command,changes:lines,sourceVersion:source.timestamp,timing:{totalMs:Date.now()-started}};
  const temporary=await fs.mkdtemp(path.join(os.tmpdir(),'ledger-unified-'));
  try{
    if(normalizeInventory(bundle))dirty.add('inventory');
    if(compactPhones(bundle.phones))dirty.add('phones');
    if(dirty.has('inventory'))refreshInventoryCounts(bundle.inventory);
    const changed=[...dirty].filter(k=>dataSignature(bundle[k])!==originals[k]||command==='migrate-layout'&&k==='routes'||operations.some(o=>settlement.has(o.command)||['flag-ip','add-account','move-slot','mark-route-row'].includes(o.command)));
    for(const k of changed)bundle[k].recalculate();
    const expected=Object.fromEntries(changed.map(k=>[k,dataSignature(bundle[k])])),paths=Object.fromEntries(changed.map(k=>[k,path.join(temporary,k+'.xlsx')]));
    const exportStarted=Date.now();await exportBundle(bundle,paths,changed);
    for(const k of changed){const reopened=await importXlsx(paths[k]);if(dataSignature(reopened)!==expected[k]){
      const before=JSON.parse(expected[k]),after=JSON.parse(dataSignature(reopened));let where='';
      outer:for(let s=0;s<before.length;s++)for(const type of ['values','formulas'])for(let r=0;r<Math.max(before[s][type].length,after[s][type].length);r++)for(let c=0;c<Math.max(before[s][type][r]?.length||0,after[s][type][r]?.length||0);c++){
        const x=before[s][type][r]?.[c],y=after[s][type][r]?.[c];if(JSON.stringify(x)!==JSON.stringify(y)){where=` ${before[s].name}/${type}/${r+1}/${c+1} (${typeof x}→${typeof y}${typeof x==='number'&&typeof y==='number'?';误差'+Math.abs(x-y):''})`;break outer;}
      }throw new Error('导出改变了数据或公式：'+k+where);
    }}
    const master=await prepareSyncedMaster(root,bundle,temporary,{fields:fieldChanges,masterOnlyFields,masterWorkbook:masterCache,expectedMasterHash});
    const additionalFiles=await prepareMonitor(root,bundle,master.workbook,temporary,{fields:fieldChanges,masterOnlyFields,operations,force:command==='migrate-layout'});
    const inPlace=operations.every(o=>settlement.has(o.command));
    const note=timestamp()+'\n'+[...lines,...masterOnlyFields.map(e=>`${e.business}${e.phone}号${e.field}改为“${e.value||'空白'}”。`)].join('\n')+'\n已同步业务总表。'+(inPlace?'本次在原归档结算消色，未新建归档。':'');
    const result=await publishVersion({root,source,preparedPaths:paths,requestedTimestamp:options.timestamp,inPlace,operationNote:note,...master,additionalFiles});
    return {ok:true,operation:command,sourceVersion:source.timestamp,outputVersion:result.timestamp,outputDir:result.outputDir,outputPaths:result.outputPaths,currentPaths:result.currentPaths,inPlace,masterPath:master.masterPath,changes:lines,backendInstructions:tasks(refresh()).map(backendInstruction),verification:{changedKeys:changed,copiedUnchanged:Object.keys(bundle).filter(k=>!changed.includes(k)),rendered:false},timing:{exportVerifyPublishMs:Date.now()-exportStarted,totalMs:Date.now()-started}};
  }finally{await fs.rm(temporary,{recursive:true,force:true});}
}
