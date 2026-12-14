import {spawn} from 'node:child_process';
import {existsSync} from 'node:fs';
import {homedir} from 'node:os';
import {join} from 'node:path';
import {fileURLToPath} from 'node:url';
export function help(){return {usage:['scripts/run-ledger.mjs help','详见 references/fast-workflow.md']};}
export async function run(argv){
  const py=process.platform==='win32'?'python.exe':'bin/python3';
  const local=join(homedir(),'.cache/codex-runtimes/codex-primary-runtime/dependencies/python',py);
  const exe=process.env.CODEX_WORKSPACE_PYTHON || (existsSync(local)?local:process.platform==='win32'?'python':'python3');
  const tool=fileURLToPath(new URL('./ledger.py',import.meta.url));
  return new Promise((resolve,reject)=>{
    const child=spawn(exe,['-B','-X','utf8',tool],{stdio:['pipe','pipe','pipe']});
    let result='',errors='';child.stdout.setEncoding('utf8');child.stderr.setEncoding('utf8');
    child.stdout.on('data',s=>result+=s);child.stderr.on('data',s=>errors+=s);
    child.on('error',reject);child.stdin.on('error',reject);
    child.on('close',code=>{try{const data=JSON.parse(result);if(code||!data.ok)reject(Object.assign(new Error(data.error),data));else resolve(data);}
      catch{reject(new Error('运行环境不可用，请检查 Python、openpyxl、lxml 和时区数据。'+(errors.includes('ModuleNotFoundError')?errors.split('\n').slice(-2)[0]:'')));}});
    child.stdin.end(JSON.stringify(argv));
  });
}
