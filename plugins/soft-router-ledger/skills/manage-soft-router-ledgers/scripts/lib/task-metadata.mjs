import os from 'node:os';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
import {execFile,spawn} from 'node:child_process';
import {promisify} from 'node:util';
import fs from 'node:fs/promises';
import {inflateRawSync} from 'node:zlib';
import {activeBackendTasks,parseBackendTaskLine} from './backend-tasks.mjs';
const python=()=>process.env.CODEX_WORKSPACE_PYTHON||path.join(os.homedir(),'.cache/codex-runtimes/codex-primary-runtime/dependencies/python/bin/python3');
const helper=fileURLToPath(new URL('../task-metadata.py',import.meta.url));
export async function hydrateTasks(wb,file){
 const bytes=await fs.readFile(file),part='customXml/soft-router-active-tasks.xml';let entries=[];
 if(bytes.includes(Buffer.from(part))){
  let end=bytes.length-22;while(end>=Math.max(0,bytes.length-65557)&&bytes.readUInt32LE(end)!==0x06054b50)end--;
  if(end<0)throw new Error('XLSX目录损坏');let offset=bytes.readUInt32LE(end+16);
  for(let n=0;n<bytes.readUInt16LE(end+10);n++){
   if(bytes.readUInt32LE(offset)!==0x02014b50)throw new Error('XLSX中央目录损坏');
   const len=bytes.readUInt16LE(offset+28),extra=bytes.readUInt16LE(offset+30),comment=bytes.readUInt16LE(offset+32),name=bytes.subarray(offset+46,offset+46+len).toString();
   if(name===part){const local=bytes.readUInt32LE(offset+42),start=local+30+bytes.readUInt16LE(local+26)+bytes.readUInt16LE(local+28),compressed=bytes.subarray(start,start+bytes.readUInt32LE(offset+20));const xml=(bytes.readUInt16LE(offset+10)===8?inflateRawSync(compressed):compressed).toString();const content=xml.match(/<[^!?][^>]*>([\s\S]*)<\//)?.[1]||'[]';entries=JSON.parse(content.replace(/&lt;/g,'<').replace(/&gt;/g,'>').replace(/&quot;/g,'"').replace(/&apos;/g,"'").replace(/&amp;/g,'&'));break;}
   offset+=46+len+extra+comment;
  }
 }
 for(const entry of entries){
  const sheet=wb.worksheets.items.find(s=>s.name===entry.sheet);if(!sheet)continue;
  const range=sheet.getRangeByIndexes(entry.row,entry.column,1,1);
  if(range.values[0][0]!==entry.display)throw new Error('可见任务备注被手工修改，请先核对该槽位后再写入：'+entry.sheet+'/'+(entry.row+1));
  range.values=[[entry.raw]];
 }
 return wb;
}
export function packTasks(wb){
 const payload=[];
 for(const s of wb.worksheets.items){
  const values=s.getUsedRange(false).values;
  for(let row=0;row<values.length;row++)for(const column of [7,8]){
   const raw=values[row]?.[column];if(typeof raw!=='string'||!raw.includes('｜'))continue;
   const tasks=activeBackendTasks(raw);if(!tasks.length)continue;
   const plain=raw.split('\n').filter(l=>!parseBackendTaskLine(l));
   const configuration=plain.filter(l=>/WiFi[：:]|^内网[：:]|^SK5/.test(l)).join('；');
   const action=tasks.map(t=>t.pendingType==='confirmation'?'资料已登记，等你确认完成':`${t.actionText.replace(/^Name\d+/,'')||'网络调整'}待实际处理`).join('；');
   const display=[configuration,action+'；完成后请回告。'].filter(Boolean).join('\n');
   payload.push({sheet:s.name,row,column,raw,display});s.getRangeByIndexes(row,column,1,1).values=[[display]];
  }
 }
 return {payload,restore(){for(const e of payload)wb.worksheets.getItem(e.sheet).getRangeByIndexes(e.row,e.column,1,1).values=[[e.raw]];}};
}
export async function saveTaskMetadata(file,payload){
 await new Promise((resolve,reject)=>{const p=spawn(python(),[helper,'write',file],{stdio:['pipe','ignore','pipe']});let err='';p.stderr.on('data',b=>err+=b);p.on('error',reject);p.on('exit',code=>code?reject(new Error(err)):resolve());p.stdin.end(JSON.stringify(payload));});
}
