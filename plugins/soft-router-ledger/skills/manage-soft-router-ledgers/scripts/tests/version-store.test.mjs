import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import {resolveLedgerSource,publishVersion,pathsFor,digest} from '../lib/version-store.mjs';

async function fixture(t){
  const root=await fs.mkdtemp(path.join(os.tmpdir(),'ledger-store-test-'));
  t.after(()=>fs.rm(root,{recursive:true,force:true}));
  const version='20261120_2106',dir=path.join(root,version);await fs.mkdir(dir);
  const paths=pathsFor(dir,version);
  for(const [key,p] of Object.entries(paths))await fs.writeFile(p,`current-${key}`);
  await fs.writeFile(path.join(dir,'本次操作.md'),'初始归档\n');
  for(const [key,p] of Object.entries(pathsFor(root,'root')))await fs.writeFile(path.join(root,path.basename(p).replace('_root','')),'blank-template');
  const backup=path.join(root,'test-backups');await fs.mkdir(backup);
  return {root,version,dir,paths,backup};
}

test('只从最新完整时间目录读取，忽略根目录空模板',async t=>{
  const f=await fixture(t);const source=await resolveLedgerSource(f.root);
  assert.equal(source.timestamp,f.version);assert.deepEqual(source.paths,f.paths);assert.equal(source.origin,'version');
});

test('普通更新发布一个完整三表加操作记录的新目录',async t=>{
  const f=await fixture(t),source=await resolveLedgerSource(f.root);
  const staged=path.join(f.root,'phones-prepared.bin');await fs.writeFile(staged,'edited-phones');
  const result=await publishVersion({root:f.root,source,preparedPaths:{phones:staged},requestedTimestamp:'20261121_190001',backupRoot:f.backup});
  assert.equal(await fs.readFile(result.outputPaths.phones,'utf8'),'edited-phones');
  assert.equal(await fs.readFile(result.outputPaths.routes,'utf8'),'current-routes');
  assert.equal(await fs.readFile(path.join(result.outputDir,'本次操作.md'),'utf8'),'已更新台账。\n');
  assert.deepEqual((await fs.readdir(result.outputDir)).sort(),['IP库存表_20261121_190001.xlsx','手机账号对应表_20261121_190001.xlsx','本次操作.md','软路由台账_20261121_190001.xlsx']);
  assert.equal(await fs.readFile(path.join(f.root,'IP库存表.xlsx'),'utf8'),'blank-template');
});

test('来源被改动时停止发布，不创建新目录',async t=>{
  const f=await fixture(t),source=await resolveLedgerSource(f.root);
  await fs.writeFile(source.paths.phones,'user-edit');
  await assert.rejects(publishVersion({root:f.root,source,backupRoot:f.backup}),/已被修改/);
  assert.equal((await fs.readdir(f.root)).filter(n=>/^\d{8}_/.test(n)).length,1);
});

test('消色结算原地更新同一版本，不创建新目录',async t=>{
  const f=await fixture(t),source=await resolveLedgerSource(f.root);
  const staged=path.join(f.root,'phones-prepared.bin');await fs.writeFile(staged,'settled-phones');
  const result=await publishVersion({root:f.root,source,preparedPaths:{phones:staged},inPlace:true,operationNote:'用户确认完成并清色。',backupRoot:f.backup});
  assert.equal(result.inPlace,true);assert.equal(result.outputDir,f.dir);assert.equal(await fs.readFile(source.paths.phones,'utf8'),'settled-phones');
  assert.equal((await fs.readdir(f.root)).filter(n=>/^\d{8}_/.test(n)).length,1);
  assert.ok((await fs.readFile(source.notePath,'utf8')).includes('用户确认完成并清色'));
});

test('写锁存在时拒绝发布',async t=>{
  const f=await fixture(t),source=await resolveLedgerSource(f.root);
  await fs.writeFile(path.join(f.root,'.ledger-write.lock'),'other');
  await assert.rejects(publishVersion({root:f.root,source,backupRoot:f.backup}),/不能同时更新/);
  assert.equal(await fs.readFile(path.join(f.root,'.ledger-write.lock'),'utf8'),'other');
});

test('总表替换失败时撤销新归档，保留来源和总表',async t=>{
  const f=await fixture(t),source=await resolveLedgerSource(f.root),masterPath=path.join(f.root,'业务总表.xlsx');
  await fs.writeFile(masterPath,'master-before');const prepared=path.join(f.root,'master-new.bin');await fs.writeFile(prepared,'master-after');
  const rename=fs.rename;fs.rename=async(from,to)=>{if(to===masterPath)throw new Error('simulated master locked');return rename(from,to);};
  try{await assert.rejects(publishVersion({root:f.root,source,masterPath,masterHash:digest(await fs.readFile(masterPath)),preparedMasterPath:prepared,requestedTimestamp:'20261121_190002',backupRoot:f.backup}),/master locked/);}finally{fs.rename=rename;}
  assert.equal(await fs.readFile(masterPath,'utf8'),'master-before');
  assert(!(await fs.readdir(f.root)).includes('20261121_190002'));
  for(const k of Object.keys(source.paths))assert.equal(digest(await fs.readFile(source.paths[k])),source.hashes[k]);
  assert(!(await fs.readdir(f.root)).some(n=>n.endsWith('.tmp')||n==='.ledger-write.lock'||n.startsWith('.ledger-pending-')));
});

test('原地结算中途失败时恢复已替换三表和操作记录',async t=>{
  const f=await fixture(t),source=await resolveLedgerSource(f.root),prepared=path.join(f.root,'new.bin');await fs.writeFile(prepared,'changed');
  const rename=fs.rename;fs.rename=async(from,to)=>{if(to===source.notePath)throw new Error('simulated note locked');return rename(from,to);};
  try{await assert.rejects(publishVersion({root:f.root,source,preparedPaths:{phones:prepared},inPlace:true,operationNote:'completed',backupRoot:f.backup}),/note locked/);}finally{fs.rename=rename;}
  assert.equal(await fs.readFile(source.paths.phones,'utf8'),'current-phones');assert.equal(await fs.readFile(source.notePath,'utf8'),'初始归档\n');
  assert.equal((await fs.readdir(f.root)).filter(n=>/^\d{8}_/.test(n)).length,1);
});

test('监看表发布失败时回滚已更新总表并撤销新归档',async t=>{
 const f=await fixture(t),source=await resolveLedgerSource(f.root),masterPath=path.join(f.root,'业务总表.xlsx'),monitor=path.join(f.root,'账号监看表.xlsx'),prepared=path.join(f.root,'new.bin');
 await fs.writeFile(masterPath,'master-before');await fs.writeFile(monitor,'monitor-before');await fs.writeFile(prepared,'changed');
 const rename=fs.rename;fs.rename=async(from,to)=>{if(to===monitor)throw new Error('monitor locked');return rename(from,to);};
 try{await assert.rejects(publishVersion({root:f.root,source,masterPath,masterHash:digest(await fs.readFile(masterPath)),preparedMasterPath:prepared,additionalFiles:[{path:monitor,hash:digest(await fs.readFile(monitor)),preparedPath:prepared,label:'监看表'}],requestedTimestamp:'20261121_190003',backupRoot:f.backup}),/monitor locked/);}finally{fs.rename=rename;}
 assert.equal(await fs.readFile(masterPath,'utf8'),'master-before');assert.equal(await fs.readFile(monitor,'utf8'),'monitor-before');assert(!(await fs.readdir(f.root)).includes('20261121_190003'));
});
