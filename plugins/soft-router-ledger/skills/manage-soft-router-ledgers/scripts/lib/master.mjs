import fs from 'node:fs/promises';
import path from 'node:path';
import os from 'node:os';
import {fileURLToPath} from 'node:url';
import {execFile} from 'node:child_process';
import {promisify} from 'node:util';
import {importXlsx} from './workbook-io.mjs';
import {SpreadsheetFile} from './runtime.mjs';
import {text,canonical,phonePageFor,phoneRows,routeRows,inventoryRows} from './unified-schema.mjs';
import {digest,exists} from './version-store.mjs';
import {compactMaster,insertMasterRow} from './compact-layout.mjs';
import {fitLedgerText} from './text-layout.mjs';

export const MASTER_HEADERS=['手机编号','抖音账号','抖音状态/上次更新日期','抖音是否推流/推流日期','小红书账号','小红书状态/上次更新日期','小红书是否推流/推流日期','WiFi / 槽位','IP / 手机号','到期日','备注'];
export const MASTER_DISPLAY_HEADERS=MASTER_HEADERS.map(h=>/状态\/|推流\//.test(h)?h.replace('/','/\n'):h);
export const pageFor=phonePageFor;
export function phoneNetwork(note){
  const phone=text(note).match(/手机号[：:]\s*([^\n；;|｜]+)/),owner=text(note).match(/卡主[：:]\s*([^\n；;|｜]+)/);
  return phone?[phone[1].trim(),owner?'卡主：'+owner[1].trim():''].filter(Boolean).join('\n'):'';
}
const bands={夜场:[1,2,3,6,17,29],家居:[1,2,3,6,17,29],调查:[1,2,3,6,17,29]};
const widths={A:12,B:22,C:17,D:18,E:20,F:17,G:18,H:20,I:29,J:13,K:9};
const groupLabels=['普通IP','蓝V','手机卡'];
const classLabel=value=>({'IP':'普通IP','蓝V':'蓝V','手机卡':'手机卡'})[text(value)]||'';
function sections(sheet){
  const values=sheet.getUsedRange(false).values;
  const found=groupLabels.map(label=>({label,index:values.findIndex(row=>text(row[0]).startsWith(label+' · '))}));
  if(found.every(s=>s.index<0))return [];
  if(found.some(s=>s.index<0)||found.some((s,i)=>i&&s.index<=found[i-1].index))throw new Error(sheet.name+'总表分区不完整或顺序错误。');
  return found.map((s,i)=>({...s,start:s.index+1,end:i<2?found[i+1].index-1:values.length-1}));
}
function ensureEmptySections(sheet,reference){
  if(sections(sheet).length)return;
  if(dataRows(sheet).length)return; // A populated legacy view is not restructured during a data update.
  if(text(sheet.getRange('A6').values[0][0]))sheet.unmergeCells('A6:K6');
  for(const [band,start,end,label,source,height]of [[6,7,16,'普通IP',7,60],[17,18,28,'蓝V',19,60],[29,30,46,'手机卡',30,44]]){
    sheet.getRange(`A${band}:K${band}`).copyFrom(reference.getRange(`A${band}:K${band}`),'all');sheet.mergeCells(`A${band}:K${band}`);
    sheet.getRange('A'+band).values=[[label+' · 0台']];sheet.getRange(`A${band}:K${band}`).format.rowHeight=25;
    for(let row=start;row<=end;row++){
      const target=sheet.getRange(`A${row}:K${row}`);target.copyFrom(reference.getRange(`A${source}:K${source}`),'all');
      target.clear({applyTo:'contents'});target.format.rowHeight=height;
    }
  }
}

export async function exportMaster(wb,file){
  fitLedgerText(wb,'master');
  wb.recalculate();
  const snapshot=book=>JSON.stringify(book.worksheets.items.map(s=>{
    const raw=s.getUsedRange(false).values,formulas=s.getUsedRange(false).formulas,last=raw.findLastIndex(r=>r.slice(0,11).some(v=>v!=null&&v!==''))+1,values=raw.slice(0,last);
    return {name:s.name,rows:values.map((row,i)=>({values:row.slice(0,11).map(v=>v==null||v===''?null:v),formulas:(formulas[i]||[]).slice(0,11).map(v=>v==null||v===''?null:v)}))};
  }));
  const expected=snapshot(wb);await(await SpreadsheetFile.exportXlsx(wb)).save(file);
  const python=process.env.CODEX_WORKSPACE_PYTHON||path.join(os.homedir(),'.cache/codex-runtimes/codex-primary-runtime/dependencies/python/bin/python3');
  await promisify(execFile)(python,[fileURLToPath(new URL('../xlsx-layout.py',import.meta.url)),file,'11']);
  const reopened=await importXlsx(file);if(snapshot(reopened)!==expected)throw new Error('业务总表导出与预期数据或公式不一致，停止发布。');
}

function migrateOldSheet(sheet){
  if(JSON.stringify(sheet.getRange('A5:K5').values[0].map(v=>typeof v==='string'?v.replace(/\n/g,''):v))===JSON.stringify(MASTER_HEADERS))return false;
  const old=sheet.getRange('I5').values[0][0]==='备注'&&sheet.getRange('K5').values[0][0]!=='备注';
  if(!old)throw new Error('总表表头与当前11列底表不一致，请先单独迁移。');
  const last=sheet.getUsedRange(false).rowCount||60;
  if(old){
    sheet.getRange(`L1:T${last}`).copyFrom(sheet.getRange(`A1:I${last}`),'all');
    const mergedRows=(bands[sheet.name]||[]).filter(r=>r<=last&&(r<=6||text(sheet.getRange('A'+r).values[0][0]).includes(' · ')));
    for(const r of mergedRows)sheet.unmergeCells(`A${r}:I${r}`);
    sheet.getRange(`A1:K${last}`).clear({applyTo:'all'});
    const map={A:'L',B:'M',C:'N',E:'O',F:'P',H:'Q',I:'R',J:'S',K:'T'};
    for(const [dst,src] of Object.entries(map))sheet.getRange(`${dst}1:${dst}${last}`).copyFrom(sheet.getRange(`${src}1:${src}${last}`),'all');
    sheet.getRange(`D1:D${last}`).clear({applyTo:'all'});sheet.getRange(`G1:G${last}`).clear({applyTo:'all'});
    for(let r=5;r<=last;r++)if(!(bands[sheet.name]||[]).includes(r))for(const [from,to]of [['C','D'],['F','G']]){
      sheet.getRange(`${to}${r}`).copyFrom(sheet.getRange(`${from}${r}`),'all');sheet.getRange(`${to}${r}`).clear({applyTo:'contents'});
    }
    for(const r of mergedRows)sheet.mergeCells(`A${r}:K${r}`);
    sheet.getRange(`L1:T${last}`).clear({applyTo:'all'});
  }
  sheet.getRange('A5:K5').values=[MASTER_DISPLAY_HEADERS];
  for(const [c,w] of Object.entries(widths))sheet.getRange(`${c}1:${c}${last}`).format.columnWidth=w;
  sheet.getRange('A5:K5').format.wrapText=true;sheet.getRange('A5:K5').format.rowHeight=42;
  sheet.getRange(`A1:K${last}`).format.verticalAlignment='center';sheet.getRange(`C6:G${last}`).format.wrapText=true;
  sheet.getRange(`J7:J${last}`).setNumberFormat('yyyy-mm-dd"\n"hh:mm:ss');sheet.getRange(`A7:A${last}`).setNumberFormat('@');
  return true;
}

export function prepareMaster(wb){
  let migrated=false;for(const sheet of wb.worksheets.items)if(migrateOldSheet(sheet))migrated=true;
  const night=wb.worksheets.getItem('夜场');
  if(migrated)night.getRange('A3').values=[['抖音、小红书状态及推流信息分别填写；日期写在斜杠后，未反馈留空。AP与SK5槽位分开写明。']];
  for(const name of ['家居','调查'])if(!wb.worksheets.items.some(s=>s.name===name)){
    const s=wb.worksheets.add(name);s.showGridLines=false;
    for(const [c,w] of Object.entries(widths))s.getRange(`${c}1:${c}20`).format.columnWidth=w;
    s.getRange('A1:K5').copyFrom(night.getRange('A1:K5'),'all');
    for(const r of [1,2,3])s.mergeCells(`A${r}:K${r}`);
    s.getRange('A1').values=[['业务总表｜'+name]];s.getRange('A2').values=[[name+'0台']];s.getRange('A3').values=[['抖音、小红书状态及推流信息分别填写，状态未反馈留空。']];
    for(const [r,height]of [[1,36],[2,27],[3,25],[4,6],[5,42],[6,25]])s.getRange(`A${r}:K${r}`).format.rowHeight=height;
  }
  for(const name of ['家居','调查'])ensureEmptySections(wb.worksheets.getItem(name),night);
  return wb;
}
function dataRows(s){return s.getUsedRange(false).values.map((v,i)=>({v,i})).filter(({v,i})=>i>4&&text(v[0])&&!text(v[0]).includes(' · ')&&text(v[0])!=='手机编号');}
export const masterFieldColumn={
  '抖音状态':2,'抖音状态/上次更新日期':2,'抖音是否推流/推流日期':3,
  '小红书状态':5,'小红书状态/上次更新日期':5,'小红书是否推流/推流日期':6,
};
export function masterFieldValue(field,value,current){
  const next=text(value);
  if(['抖音状态','小红书状态'].includes(field)&&next&&!next.includes('/')){
    const previous=text(current),slash=previous.indexOf('/');
    return next+(slash>=0?previous.slice(slash):'');
  }
  return next;
}
export async function prepareSyncedMaster(root,bundle,temp,{fields=[],masterWorkbook,masterOnlyFields=[],expectedMasterHash}={}){
  const masterPath=path.join(root,'业务总表.xlsx');if(!await exists(masterPath))throw new Error('根目录缺少业务总表，先使用第四张底表初始化。');
  const masterHash=digest(await fs.readFile(masterPath));if(expectedMasterHash&&masterHash!==expectedMasterHash)throw new Error('读取后业务总表已被修改，停止同步。');
  const wb=masterWorkbook||await importXlsx(masterPath);prepareMaster(wb);
  const phones=phoneRows(bundle.phones),routes=routeRows(bundle.routes),inv=inventoryRows(bundle.inventory),byIp=new Map(inv.map(r=>[r.proxy,r]));
  for(const page of ['夜场','家居','调查']){
    const sh=wb.worksheets.getItem(page),records=phones.filter(p=>pageFor(p.business)===page),existing=dataRows(sh),groups=sections(sh);const seen=new Set();
    for(const p of records){if(seen.has(p.canonical))throw new Error(page+'总表同编号存在多个业务：'+p.phone);seen.add(p.canonical);}
    for(const old of existing)if(!records.some(p=>p.canonical===canonical(old.v[0])))sh.getRangeByIndexes(old.i,0,1,11).clear({applyTo:'contents'});
    for(const p of records){
      const changed=field=>fields.some(f=>f.phone===p.phone&&f.business===p.business&&f.field===field);
      const binding=routes.filter(r=>r.phones.some(id=>canonical(id)===p.canonical));if(binding.length>1)throw new Error('总表同步发现重复绑定：'+p.phone);
      const route=binding[0],ip=route?byIp.get(route.proxy):null;let wifi='',network='',expiry='';
      let row=existing.find(r=>canonical(r.v[0])===p.canonical);
      if(!row){
        const values=sh.getUsedRange(false).values;
        const label=classLabel(p.douyinStatus)||(/手机号[：:]/.test(p.note)?'手机卡':route?'普通IP':'');
        if(groups.length&&!label)throw new Error(`${page}${p.phone}缺少普通IP、蓝V或手机卡分类依据，不能猜放分区。`);
        const group=groups.find(g=>g.label===label);
        let i=values.findIndex((r,i)=>i>=(group?.start??6)&&i<=(group?.end??values.length-1)&&r.slice(0,11).every(v=>!text(v)));
        if(i<0&&group){
          i=insertMasterRow(sh,group.end+1,Math.min(group.start,sh.getUsedRange(false).values.length-1));
          for(const old of existing)if(old.i>=i)old.i++;
          for(const g of groups){if(g.index>=i){g.index++;g.start++;g.end++;}else if(g.end>=i-1)g.end++;}
        }
        if(i<0)i=values.length;
        const from=group?group.start:6;sh.getRangeByIndexes(i,0,1,11).copyFrom(sh.getRangeByIndexes(from,0,1,11),'all');sh.getRangeByIndexes(i,0,1,11).clear({applyTo:'contents'});row={i,v:[]};
      }
      if(route){const m=route.note.match(/WiFi[：:]\s*([^；;\n]+)/i),n=Number(route.name.slice(4));wifi=route.router===3?`${m?.[1]||''}\nAP${n>30?2:1} / Name${n>30?n-30:n}\nSK5 / ${route.name}`.trim():`软路由${route.router} / ${route.name}${m?'\n'+m[1]:''}`;network=route.proxy+(ip?.port?':'+ip.port:'')+(ip?.username?'\n账号：'+ip.username:'')+(ip?.password?'\n密码：'+ip.password:'');expiry=ip?.expiry??'';}else if(/手机号[：:]/.test(p.note))network=phoneNetwork(p.note);
      const rowStatus=row.v[2]||'',rowDyStream=row.v[3]||'',rowXhsStatus=row.v[5]||'',rowXhsStream=row.v[6]||'',rowNote=row.v[10]||'';
      const status=p.business==='夜场'||classLabel(p.douyinStatus)?rowStatus:(changed('抖音状态')?masterFieldValue('抖音状态',p.douyinStatus,rowStatus):(rowStatus||p.douyinStatus));
      const dy=changed('抖音账号')?p.douyinAccount:(p.douyinAccount||row.v[1]||''),xhs=changed('小红书账号')?p.xhsAccount:(p.xhsAccount||row.v[4]||'');
      const xhsStatus=changed('小红书状态')?masterFieldValue('小红书状态',p.xhsStatus,rowXhsStatus):(rowXhsStatus||p.xhsStatus);
      const values=[p.phone,dy,status,rowDyStream,xhs,xhsStatus,rowXhsStream,wifi,network,expiry,p.business==='夜场'?'武汉':(p.region||rowNote)];
      sh.getRangeByIndexes(row.i,0,1,11).values=[values];sh.getRangeByIndexes(row.i,0,1,1).setNumberFormat('@');sh.getRangeByIndexes(row.i,9,1,1).setNumberFormat('yyyy-mm-dd"\n"hh:mm:ss');sh.getRangeByIndexes(row.i,0,1,11).format.rowHeight=Math.max(sh.getRangeByIndexes(row.i,0,1,11).format.rowHeight||0,route?60:44);
    }
    const current=dataRows(sh),counts=groups.map(g=>({label:g.label,count:current.filter(r=>r.i>=g.start&&r.i<=g.end).length}));
    sh.getRange('A2').values=[[page+records.length+'台'+counts.map(g=>`　${g.label}${g.count}台`).join('')]];
    if(groups.length)for(const g of groups)sh.getRange('A'+(g.index+1)).values=[[`${g.label} · ${counts.find(c=>c.label===g.label).count}台`]];
    else sh.getRange('A6').values=[['账号 · '+records.length+'台']];
  }
  for(const e of masterOnlyFields){const s=wb.worksheets.getItem(pageFor(e.business)),rows=dataRows(s).filter(r=>canonical(r.v[0])===canonical(e.phone));if(rows.length!==1)throw new Error('总表状态目标不唯一');const c=masterFieldColumn[e.field];if(c===undefined)throw new Error('总表字段不允许更新：'+e.field);s.getRangeByIndexes(rows[0].i,c,1,1).values=[[masterFieldValue(e.field,e.value,rows[0].v[c])]];}
  compactMaster(wb);
  const file=path.join(temp,'master.xlsx');await exportMaster(wb,file);return {masterPath,masterHash,preparedMasterPath:file,workbook:wb};
}
