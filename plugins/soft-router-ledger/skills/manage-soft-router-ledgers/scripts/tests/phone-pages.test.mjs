import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import {Workbook} from '../lib/runtime.mjs';
import {importXlsx,loadBundle,exportBundle} from '../lib/workbook-io.mjs';
import {phoneRows,ensurePhoneRow} from '../lib/unified-schema.mjs';
import {CURRENT_PHONE_HEADERS} from '../lib/config.mjs';
import {prepareSyncedMaster,prepareMaster,exportMaster} from '../lib/master.mjs';
import {resolveLedgerSource,digest} from '../lib/version-store.mjs';
import {run} from '../ledger_tool.mjs';
const templates=path.resolve(import.meta.dirname,'../../assets/templates');
const fixture=process.env.LEDGER_THREE_PAGE_FIXTURE;

test('手机三页按业务定位、兼容旧合并页并拒绝错页和混版',async()=>{
  const w=await importXlsx(path.join(templates,'手机账号对应表.xlsx'));
  assert.deepEqual(w.worksheets.items.map(s=>s.name),['家居','调查','夜场']);assert.equal(phoneRows(w).length,0);
  for(const [business,phone,page]of [['家居','04','家居'],['夜场','04','夜场'],['抖音调查','DY01','调查'],['小红书调查','XH01','调查']]){
    const r=ensurePhoneRow(w,business,phone);assert.equal(r.sheet.name,page);assert.equal(r.values[8],business);
  }
  assert.equal(phoneRows(w).length,4);assert.equal(ensurePhoneRow(w,'夜场','04').sheet.name,'夜场');
  w.worksheets.getItem('家居').getRange('I8').values=[['夜场']];assert.throws(()=>phoneRows(w),/不能跨页/);
  const legacy=Workbook.create(),s=legacy.worksheets.add('手机账号');s.getRange('A1').values=[['手机账号对应表']];s.getRange('A7:I7').values=[[...CURRENT_PHONE_HEADERS,'业务']];
  assert.equal(ensurePhoneRow(legacy,'家居','J1').sheet.name,'手机账号');assert.equal(phoneRows(legacy).length,1);
  legacy.worksheets.add('家居');assert.throws(()=>phoneRows(legacy),/不完整|混用/);
});

test('三分页真实副本：资料批量、加号、AP2隔离、分区和原地消色',{skip:!fixture},async t=>{
  const temp=await fs.mkdtemp(path.join(os.tmpdir(),'ledger-phone-pages-test-'));t.after(()=>fs.rm(temp,{recursive:true,force:true}));
  const root=path.join(temp,'台账');await fs.mkdir(root);const version='20261123_000000',dir=path.join(root,version);await fs.mkdir(dir);
  for(const [key,label]of Object.entries({routes:'软路由台账',inventory:'IP库存表',phones:'手机账号对应表'}))await fs.copyFile(path.join(fixture,key+'.xlsx'),path.join(dir,`${label}_${version}.xlsx`));
  await fs.copyFile(path.join(fixture,'master.xlsx'),path.join(root,'业务总表.xlsx'));await fs.writeFile(path.join(dir,'本次操作.md'),'隔离测试');
  const oldBackup=process.env.LEDGER_BACKUP_ROOT;process.env.LEDGER_BACKUP_ROOT=path.join(temp,'backups');t.after(()=>{if(oldBackup)process.env.LEDGER_BACKUP_ROOT=oldBackup;else delete process.env.LEDGER_BACKUP_ROOT;});
  const call=(command,options={})=>run([command,'--root',root,...Object.entries(options).flatMap(([k,v])=>v===true?['--'+k]:['--'+k,typeof v==='string'?v:JSON.stringify(v)])]);
  const load=async key=>importXlsx((await resolveLedgerSource(root)).paths[key]);
  const initial=await resolveLedgerSource(root);assert.equal(phoneRows(await load('phones')).length,38);
  const after=await call('update-phone-fields',{entries:[{business:'夜场',phone:'04',fields:{抖音账号:'测试04\n10000000004'}},{business:'夜场',phone:'4',fields:{抖音账号:'测试4\n10000000044'}}]});
  assert.equal(digest(await fs.readFile(after.outputPaths.routes)),initial.hashes.routes);assert.equal(digest(await fs.readFile(after.outputPaths.inventory)),initial.hashes.inventory);
  let p=phoneRows(await load('phones'));assert.equal(p.find(r=>r.phone==='04').douyinAccount,'测试04\n10000000004');assert.equal(p.find(r=>r.phone==='4').douyinAccount,'测试4\n10000000044');
  const result=await call('batch',{entries:[{command:'add-ips-to-inventory',options:{platform:'小红书',entries:'192.0.2.88|28165|test-user|00001234|2027-01-31 18:24:24|南京'}},{command:'add-account',options:{business:'家居',phone:'JTEST',router:3,ap:'AP2',name:'Name1',ip:'192.0.2.88'}}]});
  p=phoneRows(await load('phones'));assert.equal(p.find(r=>r.phone==='JTEST').sheet.name,'家居');
  let m=await importXlsx(path.join(root,'业务总表.xlsx'));assert.equal(m.worksheets.getItem('家居').getRange('A7').values[0][0],'JTEST');
  for(const name of ['家居','调查'])for(const [r,label]of [[6,'普通IP'],[17,'蓝V'],[29,'手机卡']])assert(m.worksheets.getItem(name).getRange('A'+r).values[0][0].startsWith(label+' · '));
  assert.equal(m.worksheets.getItem('家居').getRange('C7').values[0][0]||'','');
  assert(m.worksheets.getItem('家居').getRange('H7').values[0][0].includes('AP2 / Name1\nSK5 / Name31'));
  await call('complete-backend-task',{business:'家居',phone:'JTEST',confirm:true});assert.equal((await resolveLedgerSource(root)).timestamp,result.outputVersion);
  assert.equal(String(phoneRows(await load('phones')).find(r=>r.phone==='JTEST').sheet.getRange('A8').format.fill.color?.hex).toUpperCase(),'#FFFFFF');
  const bundle=await loadBundle(await resolveLedgerSource(root));ensurePhoneRow(bundle.phones,'小红书调查','XHS1').sheet.getRange('H8').values=[['手机号：13800000000\n卡主：测试']];
  const sync=await prepareSyncedMaster(root,bundle,temp);assert.equal(sync.workbook.worksheets.getItem('调查').getRange('A30').values[0][0],'XHS1');assert.equal(sync.workbook.worksheets.getItem('调查').getRange('A29').values[0][0],'手机卡 · 1台');
  // A manually sized account row and actual status/date must survive synchronization.
  const night=sync.workbook.worksheets.getItem('夜场');night.getRange('A18:K18').format.rowHeight=91;night.getRange('C18').values=[['限流/2026-11-20']];await exportMaster(sync.workbook,path.join(root,'业务总表.xlsx'));
  const kept=await prepareSyncedMaster(root,bundle,temp);assert.equal(kept.workbook.worksheets.getItem('夜场').getRange('A18:K18').format.rowHeight,91);assert.equal(kept.workbook.worksheets.getItem('夜场').getRange('C18').values[0][0],'限流/2026-11-20');
});
