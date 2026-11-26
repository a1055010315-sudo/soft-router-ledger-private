import fs from 'node:fs/promises';
import path from 'node:path';
import os from 'node:os';
import crypto from 'node:crypto';
import {FILE_PREFIX} from './config.mjs';
const keys=Object.keys(FILE_PREFIX);
export const archiveName='';
const pattern=/^\d{8}_\d{4}(?:\d{2})?(?:-\d{3})?$/;
export const digest=b=>crypto.createHash('sha256').update(b).digest('hex');
export async function exists(p){try{await fs.access(p);return true;}catch(e){if(e.code==='ENOENT')return false;throw e;}}
export function pathsFor(dir,version){return Object.fromEntries(keys.map(k=>[k,path.join(dir,`${FILE_PREFIX[k]}_${version}.xlsx`)]));}
export function localVersion(date=new Date()){
  const p=new Intl.DateTimeFormat('en-CA',{timeZone:'Asia/Shanghai',year:'numeric',month:'2-digit',day:'2-digit',hour:'2-digit',minute:'2-digit',second:'2-digit',hourCycle:'h23'}).formatToParts(date);
  const v=t=>p.find(x=>x.type===t).value;
  return `${v('year')}${v('month')}${v('day')}_${v('hour')}${v('minute')}${v('second')}`;
}
export async function chooseVersion(root,requested){
  const base=requested||localVersion();if(!pattern.test(base))throw new Error('版本格式应为YYYYMMDD_HHmmss。');
  for(let i=0;i<1000;i++){
    const candidate=i?`${base}-${String(i).padStart(3,'0')}`:base;
    if(!await exists(path.join(root,candidate))&&!await exists(path.join(root,'归档',candidate)))return candidate;
    if(requested)throw new Error('版本已存在：'+candidate);
  }throw new Error('当前时间版本序号已用尽。');
}
export async function resolveLedgerSource(root,requested='latest'){
  if(await exists(path.join(root,'.ledger-write.lock')))throw new Error('台账存在写锁，请先检查恢复，不能同时更新。');
  const candidates=[];
  for(const parent of [root,path.join(root,'归档')])if(await exists(parent))for(const e of await fs.readdir(parent,{withFileTypes:true}))if(e.isDirectory()&&pattern.test(e.name)&&(requested==='latest'||e.name===requested))candidates.push({directory:path.join(parent,e.name),timestamp:e.name});
  candidates.sort((a,b)=>b.timestamp.localeCompare(a.timestamp));
  for(const c of candidates){
    const paths=pathsFor(c.directory,c.timestamp);
    if(!(await Promise.all(keys.map(k=>exists(paths[k])))).every(Boolean))throw new Error('最新版本缺少完整三表，不能退回或混版：'+c.timestamp);
    const hashes={};for(const k of keys)hashes[k]=digest(await fs.readFile(paths[k]));
    const notePath=path.join(c.directory,'本次操作.md');
    return {...c,paths,hashes,origin:'version',notePath,noteHash:await exists(notePath)?digest(await fs.readFile(notePath)):null};
  }
  throw new Error('没有完整时间归档；根目录文件仅作空模板，不读取为当前数据。');
}
export async function assertSourceUnchanged(source){
  for(const k of keys)if(digest(await fs.readFile(source.paths[k]))!==source.hashes[k])throw new Error(`读取后${FILE_PREFIX[k]}已被修改，停止发布。`);
  if(source.notePath){const now=await exists(source.notePath)?digest(await fs.readFile(source.notePath)):null;if(now!==source.noteHash)throw new Error('操作记录已被修改，停止发布。');}
}

// One transaction for the complete trio, short operation note, and root master.
// Settlement mutates the current version in place; ordinary writes create one version.
export async function publishVersion({root,source,preparedPaths={},requestedTimestamp,inPlace=false,operationNote='已更新台账。',masterPath,masterHash,preparedMasterPath,backupRoot,additionalFiles=[]}){
  const lockPath=path.join(root,'.ledger-write.lock');
  const lock=await fs.open(lockPath,'wx').catch(e=>{if(e.code==='EEXIST')throw new Error('已有台账写入任务，不能同时更新。');throw e;});
  let stage,finalDir,baselineDir,committed=false,recoveryFailed=false;const replacements=[];
  try{
    await lock.writeFile(JSON.stringify({pid:process.pid,started:new Date().toISOString()}));
    const assertAll=async()=>{await assertSourceUnchanged(source);for(const item of [...additionalFiles,...(masterPath?[{path:masterPath,hash:masterHash,label:'业务总表'}]:[])]){const current=await exists(item.path)?digest(await fs.readFile(item.path)):null;if(current!==item.hash)throw new Error('读取后'+item.label+'已被修改，停止发布。');}};
    await assertAll();
    const timestamp=inPlace?source.timestamp:await chooseVersion(root,requestedTimestamp);
    stage=await fs.mkdtemp(path.join(root,'.ledger-pending-'));
    const stagedPaths=pathsFor(stage,timestamp);
    for(const k of keys){const from=preparedPaths[k]||source.paths[k];await fs.copyFile(from,stagedPaths[k]);if(digest(await fs.readFile(from))!==digest(await fs.readFile(stagedPaths[k])))throw new Error('归档复制校验失败。');}
    const oldNote=inPlace&&await exists(source.notePath)?await fs.readFile(source.notePath,'utf8'):'';
    const note=(oldNote?oldNote.trimEnd()+'\n\n':'')+operationNote.trim()+'\n';
    const stagedNote=path.join(stage,'本次操作.md');await fs.writeFile(stagedNote,note,'utf8');
    const baselineBase=backupRoot||process.env.LEDGER_BACKUP_ROOT||path.join(os.homedir(),'.codex','backups','soft-router-ledgers');
    await fs.mkdir(baselineBase,{recursive:true});baselineDir=await fs.mkdtemp(path.join(baselineBase,`更新前_${localVersion()}_`));
    for(const k of keys)await fs.copyFile(source.paths[k],path.join(baselineDir,path.basename(source.paths[k])));
    if(source.notePath&&await exists(source.notePath))await fs.copyFile(source.notePath,path.join(baselineDir,'本次操作.md'));
    if(masterPath&&await exists(masterPath))await fs.copyFile(masterPath,path.join(baselineDir,'业务总表.xlsx'));
    for(const item of additionalFiles)if(await exists(item.path))await fs.copyFile(item.path,path.join(baselineDir,path.basename(item.path)));
    async function prepare(from,to,backup){
      const existed=await exists(to),replacement=path.join(path.dirname(to),`.ledger-${crypto.randomUUID()}.tmp`);
      await fs.copyFile(from,replacement);replacements.push({to,replacement,backup,existed,written:false});
    }
    if(inPlace){
      for(const k of keys)if(preparedPaths[k])await prepare(stagedPaths[k],source.paths[k],path.join(baselineDir,path.basename(source.paths[k])));
      await prepare(stagedNote,source.notePath,path.join(baselineDir,'本次操作.md'));
    }
    if(preparedMasterPath)await prepare(preparedMasterPath,masterPath,path.join(baselineDir,'业务总表.xlsx'));
    for(const item of additionalFiles)await prepare(item.preparedPath,item.path,path.join(baselineDir,path.basename(item.path)));
    await assertAll();
    if(!inPlace){finalDir=path.join(root,timestamp);await fs.rename(stage,finalDir);stage=null;}
    for(const item of replacements){await fs.rename(item.replacement,item.to);item.written=true;}
    committed=true;
    const outputPaths=inPlace?source.paths:pathsFor(finalDir,timestamp);
    return {timestamp,outputDir:inPlace?source.directory:finalDir,outputPaths,currentPaths:outputPaths,baselineDir,inPlace,masterPath:preparedMasterPath?masterPath:null};
  }catch(error){
    for(const item of [...replacements].reverse())if(item.written)try{if(item.existed)await fs.copyFile(item.backup,item.to);else await fs.unlink(item.to);}catch(e){recoveryFailed=true;error.message+=`；恢复失败，保留写锁和备份：${baselineDir}（${e.code}）`;}
    throw error;
  }finally{
    for(const item of replacements)if(await exists(item.replacement))await fs.unlink(item.replacement);
    if(stage)await fs.rm(stage,{recursive:true,force:true});
    if(finalDir&&!committed&&!recoveryFailed)await fs.rm(finalDir,{recursive:true,force:true});
    await lock.close();if(!recoveryFailed)await fs.unlink(lockPath);
  }
}
