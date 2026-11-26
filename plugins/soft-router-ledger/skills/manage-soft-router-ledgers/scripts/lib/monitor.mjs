import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import {execFile} from 'node:child_process';
import {promisify} from 'node:util';
import {fileURLToPath} from 'node:url';
import {phoneRows,canonical} from './unified-schema.mjs';
import {digest,exists} from './version-store.mjs';

export async function prepareMonitor(root,bundle,master,temp,{fields=[],masterOnlyFields=[],force=false,operations=[]}={}){
 const identity=fields.some(f=>/账号|状态/.test(f.field));
 const status=masterOnlyFields.some(f=>/状态/.test(f.field));
 if(!force&&!identity&&!status&&!operations.some(o=>['add-account','offboard-account','ban-account','logout-account','cancel-add-task'].includes(o.command)))return [];
 const target=path.join(root,'账号监看表.xlsx');let source=target;
 const targetHash=await exists(target)?digest(await fs.readFile(target)):null;
 if(!await exists(source))source=fileURLToPath(new URL('../../assets/templates/账号监看表.xlsx',import.meta.url));
 const payload={};
 // Existing six-column monitor is for Douyin. Adding a second platform needs an explicit platform choice.
 for(const page of ['夜场','家居','调查']){
  const sh=master.worksheets.getItem(page),rows=sh.getUsedRange(false).values;
  const phones=phoneRows(bundle.phones).filter(p=>(p.business==='夜场'?'夜场':p.business==='家居'?'家居':'调查')===page);
  payload[page]=rows.filter(r=>r[0]&&phones.some(p=>p.canonical===canonical(r[0]))).flatMap(r=>{
   const p=phones.find(p=>p.canonical===canonical(r[0]));if(!p.douyinAccount&&!r[1]&&p.business!=='夜场')return [];
   const state=String(r[2]||''),date=state.match(/\/(\d{4}-\d{2}-\d{2})/);
   const item={phone:p.phone,identity:p.phone+'号手机\n'+String(r[1]||p.douyinAccount),date:date?Date.parse(date[1]+'T00:00:00Z')/86400000+25569:null};
   const touched=force||fields.some(f=>f.phone===p.phone&&f.business===p.business&&/状态/.test(f.field))||masterOnlyFields.some(f=>f.phone===p.phone&&f.business===p.business&&/抖音状态/.test(f.field));
   if(touched){item.status=state.split('/')[0];item.dateProvided=true;}
   return [item];
  });
 }
 const input=path.join(temp,'monitor-input.json'),prepared=path.join(temp,'monitor.xlsx');await fs.writeFile(input,JSON.stringify(payload));
 const python=process.env.CODEX_WORKSPACE_PYTHON||path.join(os.homedir(),'.cache/codex-runtimes/codex-primary-runtime/dependencies/python/bin/python3');
 await promisify(execFile)(python,[fileURLToPath(new URL('../monitor-sync.py',import.meta.url)),source,prepared,input]);
 return [{path:target,hash:targetHash,preparedPath:prepared,label:'账号监看表.xlsx'}];
}
