import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
import {run} from '../ledger_tool.mjs';
import {resolveLedgerSource,digest} from '../lib/version-store.mjs';
import {importXlsx} from '../lib/workbook-io.mjs';
import {inventoryRows,routeRows,phoneRows} from '../lib/unified-schema.mjs';
import {phoneNetwork} from '../lib/master.mjs';

test('手机号和卡主显示不混入账号状态及操作说明',()=>{
 assert.equal(phoneNetwork('手机号：13800000000\n卡主：测试\n账号限流，等待恢复。'),'13800000000\n卡主：测试');
 assert.equal(phoneNetwork('手机号：待确认\n卡主：待确认'),'待确认\n卡主：待确认');
});

test('监看日期公式随输入重算，缺日期不显示0天',async()=>{
 const file=fileURLToPath(new URL('../../assets/templates/账号监看表.xlsx',import.meta.url)),wb=await importXlsx(file),s=wb.worksheets.getItem('夜场');
 s.getRange('A6').values=[['测试手机\n测试账号']];s.getRange('E6').formulas=[['=TODAY()-8']];wb.recalculate();
 assert.equal(s.getRange('F6').values[0][0],8);assert.equal(s.getRange('C6').values[0][0],'优先更新');
 s.getRange('E6').clear({applyTo:'contents'});wb.recalculate();assert.equal(s.getRange('F6').values[0][0]||'','');assert.equal(s.getRange('C6').values[0][0],'日期待补');
});

test('五模板真实闭环：两行IP、自动扩行、标色、消耗、故障修复、批量确认及回滚',async t=>{
 const temp=await fs.mkdtemp(path.join(os.tmpdir(),'ledger-flow-v3-'));t.after(()=>fs.rm(temp,{recursive:true,force:true}));
 const root=path.join(temp,'台账');await fs.mkdir(root);const version='20261124_000000',dir=path.join(root,version);await fs.mkdir(dir);
 const templates=fileURLToPath(new URL('../../assets/templates/',import.meta.url));
 for(const label of ['软路由台账','IP库存表','手机账号对应表'])await fs.copyFile(path.join(templates,label+'.xlsx'),path.join(dir,label+'_'+version+'.xlsx'));
 for(const label of ['业务总表','账号监看表'])await fs.copyFile(path.join(templates,label+'.xlsx'),path.join(root,label+'.xlsx'));
 const previous=process.env.LEDGER_BACKUP_ROOT;process.env.LEDGER_BACKUP_ROOT=path.join(temp,'backups');t.after(()=>{if(previous===undefined)delete process.env.LEDGER_BACKUP_ROOT;else process.env.LEDGER_BACKUP_ROOT=previous;});
 const call=(cmd,options={})=>run([cmd,'--root',root,...Object.entries(options).flatMap(([k,v])=>v===true?['--'+k]:['--'+k,typeof v==='string'?v:JSON.stringify(v)])]);
 const load=async key=>importXlsx((await resolveLedgerSource(root)).paths[key]);
 const versions=async()=>(await fs.readdir(root)).filter(n=>/^\d{8}_/.test(n)).length;
 const entries='192.0.2.1|1080|synthetic|00001234|2027-01-31 12:34:56|武汉\n192.0.2.2|1080|synthetic|00005678|2027-01-31 12:34:56|武汉';
 await call('batch',{entries:[{command:'add-ips-to-inventory',options:{platform:'小红书',entries}},{command:'add-account',options:{business:'家居',phone:'J1',router:3,ap:'AP2',name:'Name1',ip:'192.0.2.1'}}]});
 assert.equal(routeRows(await load('routes')).find(r=>r.router===3&&r.name==='Name1').phones.length,0);
 let inv=inventoryRows(await load('inventory'));assert.equal(inv.length,2);assert.equal(inv[0].business,'家居');assert.equal(inv[0].password,'00001234');
 let master=await importXlsx(path.join(root,'业务总表.xlsx'));let vals=master.worksheets.getItem('家居').getUsedRange(false).values;assert.equal(vals.filter(r=>r[0]==='J1').length,1);
 let last=vals.findLastIndex(r=>r.some(v=>v!=null&&v!==''));assert(vals.slice(5,last+1).every(r=>r[0]));
 const pending=await versions();await assert.rejects(call('complete-backend-task',{phone:'J1'}),/用户明确/);
 assert((await call('complete-backend-task',{phone:'J1',confirm:true})).inPlace);assert.equal(await versions(),pending);
 inv=inventoryRows(await load('inventory'));assert.equal(inv.find(i=>i.proxy==='192.0.2.1').status,'使用中');assert.match(inv.find(i=>i.proxy==='192.0.2.1').note,/累计1次/);
 assert((await call('complete-backend-task',{phone:'J1',confirm:true})).noChange);
 await call('offboard-account',{business:'家居',phone:'J1',reason:'消耗','keep-ip':true});assert.equal(phoneRows(await load('phones')).length,0);
 inv=inventoryRows(await load('inventory'));assert.equal(inv.find(i=>i.proxy==='192.0.2.1').status,'备用');assert.match(inv.find(i=>i.proxy==='192.0.2.1').note,/累计1次/);
 await call('fault-ip',{ip:'192.0.2.1',reason:'手机现场测试无法联网'});assert.equal(inventoryRows(await load('inventory')).find(i=>i.proxy==='192.0.2.1').status,'故障');
 await assert.rejects(call('add-account',{business:'家居',phone:'JBAD',router:3,ap:'AP2',name:'Name1',ip:'192.0.2.1'}),/未完成|风险|停用/);
 await call('complete-backend-task',{router:3,ap:'AP2',name:'Name1',confirm:true,repaired:true});assert.equal(inventoryRows(await load('inventory')).find(i=>i.proxy==='192.0.2.1').status,'备用');
 await call('stage-ips-to-empty-names',{entries:'192.0.2.2|1080|synthetic|00005678|2027-01-31 12:34:56|武汉',targets:'软路由3-Name32'});
 await assert.rejects(call('settle-colors',{all:true,confirm:true}),/蓝待后台/);
 await call('complete-backend-task',{router:3,ap:'AP2',name:'Name2',confirm:true});
 await call('add-account',{business:'家居',phone:'J2',router:3,ap:'AP2',name:'Name1',ip:'192.0.2.1'});await call('complete-backend-task',{phone:'J2',confirm:true});
 await call('move-slot',{phone:'J2','to-router':3,'to-ap':'AP2','to-name':'Name2'});const beforeSettle=await versions();await call('settle-colors',{all:true,confirm:true});assert.equal(await versions(),beforeSettle);
 inv=inventoryRows(await load('inventory'));assert.equal(inv.find(i=>i.proxy==='192.0.2.1').status,'备用');assert.equal(inv.find(i=>i.proxy==='192.0.2.2').status,'使用中');
 const before=await resolveLedgerSource(root),masterHash=digest(await fs.readFile(path.join(root,'业务总表.xlsx')));
 await assert.rejects(call('batch',{entries:[{command:'update-phone-fields',options:{business:'家居',phone:'J2',fields:{小红书账号:'不能保存'}}},{command:'add-account',options:{business:'家居',phone:'BAD',router:3,name:'Name31',ip:'192.0.2.2'}}]}),/当前IP/);
 assert.equal((await resolveLedgerSource(root)).timestamp,before.timestamp);assert.equal(digest(await fs.readFile(path.join(root,'业务总表.xlsx'))),masterHash);
 const mixedBefore=await versions();
 await call('batch',{entries:[{command:'add-account',options:{business:'家居',phone:'J3',router:3,ap:'AP2',name:'Name1',ip:'192.0.2.1'}},{command:'complete-backend-task',options:{phone:'J3',confirm:true}}]});
 assert.equal(await versions(),mixedBefore+1,'实际更新与完成回告合批只归档一次');
 assert.equal(inventoryRows(await load('inventory')).find(i=>i.proxy==='192.0.2.1').status,'使用中');
});
