import path from 'node:path';
import {resolveLedgerSource,exists} from './lib/version-store.mjs';
import {runUnified} from './lib/unified-ledger.mjs';
export function help(){return {usage:[
 'update-phone-fields --root <目录> --business 夜场 --phone <完整编号> --fields <JSON>',
 'update-phone-fields --root <目录> --entries-file <批量资料JSON>',
 'update-master-fields --root <目录> --business 夜场 --phone <编号> --fields <平台状态/更新时间/推流信息JSON>',
 'batch --root <目录> --entries-file <[{command,options}]批量JSON>',
 'query-phone --root <目录> --business 夜场 --phone <编号>',
 'add-ips-to-inventory --root <目录> --platform 小红书|抖音 --entries-file <IP资料文本>',
 'stage-ips-to-empty-names --root <目录> --entries-file <IP资料> [--targets 软路由1-Name1,...]',
 'recommend-add-account --root <目录> --business 家居 --phone J1',
 'add-account --root <目录> --business 家居 --phone J1 --router 3 [--ap AP2] --name Name1 --ip <IP>',
 'offboard-account --root <目录> --business 夜场 --phone 8 --platform 小红书|抖音',
 'offboard-account --root <目录> --phone J1 --reason 封禁|掉线',
 'replace-ip --root <目录> --router 3 [--ap AP2] --name Name1 --new-ip <IP>',
 'move-slot --root <目录> --phone J1 --to-router 3 [--to-ap AP2] --to-name Name2',
 'complete-backend-task --root <目录> (--phone J1 | --router 3 --ap AP2 --name Name1) --confirm [--keep-ip]',
 'confirm-route-change --root <目录> --router 3 [--ap AP2] --name Name1 --confirm',
 'cancel-add-task --root <目录> --phone J1 --confirm',
 'flag-ip --root <目录> --ip <IP> --level 红|黄 --reason <原因>',
 'fault-ip --root <目录> --ip <IP> --reason <故障现象>',
 'settle-colors --root <目录> --all --confirm（仅用户已明确允许当前黄蓝全部消色）',
 'migrate-layout --root <目录>（整理IP两行业务、状态排序及总表空行）',
 'set-ip-count --root <目录> --ip <IP> --count <次数>',
 'extend-expiry --root <目录> --months 1',
 'sync-backend --root <目录> --backend-route1|2|3 <CSV或xlsx> [--accept-backend --confirm]',
 'audit | list-backend-tasks | list-alerts --root <目录>',
 'sync-phone-regions | archive-current --root <目录>',
 'mark-route-row --root <目录> --router 1 --name Name1',
 '所有写命令支持--dry-run；查询及无变化不归档；消色确认在原归档完成。'
],source:'只读取最新完整时间归档；根目录三表仅为空模板。'};}
function args(argv){const options={},positionals=[];for(let i=0;i<argv.length;i++){
 const arg=argv[i];if(!arg.startsWith('--')){positionals.push(arg);continue;}
 const equal=arg.indexOf('=');if(equal>=0){options[arg.slice(2,equal)]=arg.slice(equal+1);continue;}
 const key=arg.slice(2);options[key]=i+1<argv.length&&!argv[i+1].startsWith('--')?argv[++i]:true;
}return {command:positionals[0]||'help',options};}
export async function run(argv){
 const started=Date.now();const {command,options}=args(argv);if(command==='help'||options.help)return help();
 try{
  if(!options.root)throw new Error('需提供--root');const root=path.resolve(options.root);if(!await exists(root))throw new Error('台账目录不存在');
  const source=await resolveLedgerSource(root,options.source||'latest');const result=await runUnified(root,source,command,options);
  result.timing={...result.timing,totalMs:Date.now()-started};return result;
 }catch(error){error.timing={totalMs:Date.now()-started};error.report={status:'处理失败',operation:command,pending:[error.message],formalLedgerChanged:false};throw error;}
}
