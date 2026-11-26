import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import assert from 'node:assert/strict';
import { importXlsx, exportBundle } from './workbook-io.mjs';
import { CURRENT_PHONE_HEADERS, NIGHT_ACCOUNT_TYPES, ACCOUNT_STATUSES, phoneSheetNames } from './config.mjs';
import { publishVersion } from './version-store.mjs';

const canonical=value=>String(value??'').replace(/\s+/g,'').toUpperCase();
function headerInfo(sheet) {
  const values=sheet.getUsedRange(false).values;
  const index=values.findIndex(row=>CURRENT_PHONE_HEADERS.every((h,i)=>row[i]===h));
  if(index<0)throw new Error(`${sheet.name}需要8列表头；结构升级应单独处理。`);
  return {values,index};
}
function snapshot(workbook) {
  return Object.fromEntries(workbook.worksheets.items.map(s=>[s.name,{values:s.getUsedRange(false).values,formulas:s.getUsedRange(false).formulas}]));
}
function parseJson(value,label) {
  try{return JSON.parse(value);}catch{throw new Error(`${label}必须是有效JSON。`);}
}
export async function updatePhoneFields(root,source,options) {
  const started=Date.now();
  let entries;
  if(options['entries-file'])entries=parseJson(await fs.readFile(path.resolve(options['entries-file']),'utf8'),'entries-file');
  else if(options.entries)entries=parseJson(options.entries,'entries');
  else entries=[{sheet:options.sheet,phone:options.phone,fields:parseJson(options.fields||'{}','fields')}];
  if(!Array.isArray(entries)||!entries.length)throw new Error('至少提供一条手机资料修改。');
  const loadStarted=Date.now();
  const workbook=await importXlsx(source.paths.phones);
  const importMs=Date.now()-loadStarted;
  const initial=snapshot(workbook);
  const allowedSheets=new Set(phoneSheetNames(workbook));
  const sheetCache=new Map();
  const touched=new Set();
  const planned=[];
  for(const entry of entries) {
    if(!allowedSheets.has(entry.sheet)||!canonical(entry.phone))throw new Error('必须明确 --sheet 和完整手机编号；不能猜测业务分页。');
    if(!entry.fields||typeof entry.fields!=='object'||Array.isArray(entry.fields))throw new Error('fields应为字段和值的对象。');
    if(!sheetCache.has(entry.sheet)) {
      const sheet=workbook.worksheets.getItem(entry.sheet);
      sheetCache.set(entry.sheet,{sheet,...headerInfo(sheet)});
    }
    const {sheet,values,index}=sheetCache.get(entry.sheet);
    const matches=values.map((row,i)=>({row,i})).filter(x=>x.i>index&&canonical(x.row[0])===canonical(entry.phone));
    if(matches.length!==1)throw new Error(`${entry.sheet}手机${entry.phone}匹配到${matches.length}行，停止以免误改。`);
    const target=matches[0];
    for(const [field,value] of Object.entries(entry.fields)) {
      const column=CURRENT_PHONE_HEADERS.indexOf(field);
      if(column<=0)throw new Error(`普通资料修改不能变更手机编号或未知字段：${field}`);
      if(value!==null&&typeof value!=='string')throw new Error(`${field}请使用文本或null。`);
      if(typeof value==='string'&&value.startsWith('='))throw new Error('资料字段不能写入公式。');
      if(field==='地区'&&entry.sheet!=='夜场')throw new Error('其他业务的地区由已核实IP绑定同步，请使用sync-phone-regions。');
      if(field==='抖音状态'&&entry.sheet==='夜场'&&value&&!NIGHT_ACCOUNT_TYPES.includes(value))throw new Error('夜场抖音状态只能填蓝V、IP、手机卡。');
      if(['小红书状态','抖音状态'].includes(field)&&entry.sheet!=='夜场'&&value&&!ACCOUNT_STATUSES.includes(value))throw new Error('账号状态不在当前业务约定内。');
      const coordinate=`${entry.sheet}:${target.i}:${column}`;
      if(touched.has(coordinate))throw new Error(`同一批重复修改：${entry.sheet}/${entry.phone}/${field}`);
      touched.add(coordinate);
      const before=target.row[column]??'';
      const after=value??'';
      if(before===after)continue;
      planned.push({sheet:entry.sheet,phone:String(entry.phone),row:target.i+1,column,field,before,after});
    }
  }
  if(!planned.length)return {ok:true,operation:'update-phone-fields',sourceVersion:source.timestamp,noChange:true,reason:'字段值未变化，未导出、未生成版本。',timing:{importMs,totalMs:Date.now()-started}};
  for(const change of planned)workbook.worksheets.getItem(change.sheet).getRangeByIndexes(change.row-1,change.column,1,1).values=[[change.after]];
  for(const name of new Set(planned.filter(p=>p.field==='设备型号').map(p=>p.sheet))) {
    const {sheet,index}=sheetCache.get(name);
    if(sheet.getRange('E4').values[0][0]==='已填设备型号'&&!sheet.getRange('F4').formulas[0][0]) {
      const values=sheet.getUsedRange(false).values;
      const count=values.slice(index+1).filter(row=>canonical(row[0])&&String(row[1]??'').trim()).length;
      sheet.getRange('F4').values=[[count]];
    }
  }
  const expected=snapshot(workbook);
  if(options['dry-run'])return {ok:true,operation:'update-phone-fields',dryRun:true,sourceVersion:source.timestamp,changes:{fields:planned},timing:{importMs,totalMs:Date.now()-started}};
  const temporary=await fs.mkdtemp(path.join(os.tmpdir(),'ledger-phone-fast-'));
  try {
    workbook.recalculate();
    const staged=path.join(temporary,'phones.xlsx');
    const exportStart=Date.now();
    await exportBundle({phones:workbook},{phones:staged},['phones']);
    const exportMs=Date.now()-exportStart;
    const verifyStart=Date.now();
    const reopened=await importXlsx(staged);
    assert.deepEqual(snapshot(reopened),expected,'导出改变了非目标数据或公式。');
    for(const [name,before] of Object.entries(initial)) {
      if(!planned.some(p=>p.sheet===name))assert.deepEqual(snapshot(reopened)[name],before,'未修改分页的数据发生变化。');
    }
    const verifyMs=Date.now()-verifyStart;
    if(options.render)for(const name of new Set(planned.map(p=>p.sheet))) {
      const row=Math.min(...planned.filter(p=>p.sheet===name).map(p=>p.row));
      await reopened.render({sheetName:name,range:`A${row}:H${row}`,scale:1,format:'png'});
    }
    const publishStart=Date.now();
    const published=await publishVersion({root,source,preparedPaths:{phones:staged},requestedTimestamp:options.timestamp});
    return {ok:true,operation:'update-phone-fields',sourceVersion:source.timestamp,outputVersion:published.timestamp,outputPaths:published.outputPaths,currentPaths:published.currentPaths,outputDir:published.outputDir,
      changes:{fields:planned},verification:{mode:'changed-workbook',reimported:true,rendered:Boolean(options.render),copiedUnchanged:['routes','inventory']},
      timing:{importMs,exportMs,verifyMs,publishMs:Date.now()-publishStart,totalMs:Date.now()-started}};
  }finally{await fs.rm(temporary,{recursive:true,force:true});}
}
