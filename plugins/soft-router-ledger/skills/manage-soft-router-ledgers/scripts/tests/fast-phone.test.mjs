import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs/promises';
import path from 'node:path';
import os from 'node:os';
import {run} from '../ledger_tool.mjs';
import {resolveLedgerSource,digest} from '../lib/version-store.mjs';
import {importXlsx} from '../lib/workbook-io.mjs';

const input=process.env.LEDGER_FIXTURE_ROOT;
test('实际格式副本：批量修改、保留04与4、未变表原样归档、无变化不写入', {skip:!input},async t=>{
  const root=await fs.mkdtemp(path.join(os.tmpdir(),'ledger-fast-integration-'));
  t.after(()=>fs.rm(root,{recursive:true,force:true}));
  for(const entry of await fs.readdir(input,{withFileTypes:true})) {
    if(entry.isFile()&&entry.name.endsWith('.xlsx')&&!entry.name.startsWith('.'))await fs.copyFile(path.join(input,entry.name),path.join(root,entry.name));
  }
  const beforeSource=await resolveLedgerSource(root);
  const before=await importXlsx(beforeSource.paths.phones);
  const beforeNight=before.worksheets.getItem('夜场').getUsedRange(false).values;
  const oldOtherSheets=Object.fromEntries(before.worksheets.items.filter(s=>s.name!=='夜场').map(s=>[s.name,s.getUsedRange(false).values]));
  const entries=[{sheet:'夜场',phone:'04',fields:{'抖音账号':'测试普通IP名称'}},{sheet:'夜场',phone:'4',fields:{'抖音账号':'测试手机卡名称'}}];
  const result=await run(['update-phone-fields','--root',root,'--entries',JSON.stringify(entries)]);
  assert.equal(result.verification.rendered,false);
  assert.deepEqual(result.verification.copiedUnchanged,['routes','inventory']);
  for(const key of ['routes','inventory'])assert.equal(digest(await fs.readFile(result.outputPaths[key])),beforeSource.hashes[key]);
  const after=await importXlsx(result.currentPaths.phones);
  const night=after.worksheets.getItem('夜场');
  const records=night.getUsedRange(false).values;
  for(const [id,name] of [['04','测试普通IP名称'],['4','测试手机卡名称']]) {
    const row=records.find(r=>r[0]===id);
    assert.equal(row[5],name);assert.equal(row[2],'武汉');
  }
  for(const [name,values] of Object.entries(oldOtherSheets))assert.deepEqual(after.worksheets.getItem(name).getUsedRange(false).values,values);
  assert.equal(night.getRange('H1').format.columnWidth,before.worksheets.getItem('夜场').getRange('H1').format.columnWidth);
  assert.equal(night.getRange('A7').format.font.name,before.worksheets.getItem('夜场').getRange('A7').format.font.name);
  const sourceAfter=await resolveLedgerSource(root);
  assert.equal(sourceAfter.timestamp,result.outputVersion,'根目录应识别已同步版本，不能沿用旧文件名日期');
  const model=await run(['update-phone-fields','--root',root,'--sheet','夜场','--phone','5','--fields',JSON.stringify({'设备型号':'6s'})]);
  const modelBook=await importXlsx(model.currentPaths.phones);
  assert.equal(modelBook.worksheets.getItem('夜场').getRange('F4').values[0][0],1,'型号数量统计应随本次字段更新');
  const count=(await fs.readdir(path.join(root,'归档'))).length;
  const unchanged=await run(['update-phone-fields','--root',root,'--entries',JSON.stringify(entries)]);
  assert.equal(unchanged.noChange,true);
  assert.equal((await fs.readdir(path.join(root,'归档'))).length,count);
  assert(beforeNight.some(r=>r[0]==='04')&&beforeNight.some(r=>r[0]==='4'));
  await assert.rejects(run(['update-phone-fields','--root',root,'--sheet','夜场','--phone','04','--fields',JSON.stringify({'抖音状态':'在线'})]),/蓝V、IP、手机卡/);
  console.log(JSON.stringify({benchmark:'batch-edit-two-phones',timing:result.timing,noChangeTiming:unchanged.timing}));
});
