import fs from "node:fs/promises";
import { FileBlob, SpreadsheetFile } from "./runtime.mjs";
import {hydrateTasks,packTasks,saveTaskMetadata} from './task-metadata.mjs';
import {execFile} from 'node:child_process';
import {promisify} from 'node:util';
import {fileURLToPath} from 'node:url';
import os from 'node:os';
import path from 'node:path';
import {fitLedgerText} from './text-layout.mjs';

export async function importXlsx(filePath) {
  return hydrateTasks(await SpreadsheetFile.importXlsx(await FileBlob.load(filePath)),filePath);
}

export async function loadBundle(source) {
  const [routes, inventory, phones] = await Promise.all([
    importXlsx(source.paths.routes),
    importXlsx(source.paths.inventory),
    importXlsx(source.paths.phones),
  ]);
  return { routes, inventory, phones };
}

export async function exportBundle(bundle, paths, selectedKeys = Object.keys(bundle)) {
  await Promise.all(selectedKeys.map(async key => {
    const packed=packTasks(bundle[key]);
    try{fitLedgerText(bundle[key],key);const output=await SpreadsheetFile.exportXlsx(bundle[key]);await output.save(paths[key]);if(['inventory','monitor','routes','phones'].includes(key)){
      const python=process.env.CODEX_WORKSPACE_PYTHON||path.join(os.homedir(),'.cache/codex-runtimes/codex-primary-runtime/dependencies/python/bin/python3');
      await promisify(execFile)(python,[fileURLToPath(new URL('../xlsx-layout.py',import.meta.url)),paths[key],String({inventory:9,monitor:6,routes:8,phones:9}[key])]);
      await promisify(execFile)(python,[fileURLToPath(new URL('../xlsx-format.py',import.meta.url)),paths[key],key]);
    }if(packed.payload.length)await saveTaskMetadata(paths[key],packed.payload);}
    finally{packed.restore();}
  }));
  for (const filePath of selectedKeys.map(key=>paths[key])) {
    const stat = await fs.stat(filePath);
    if (!stat.isFile() || stat.size === 0) {
      throw new Error(`导出文件无效：${filePath}`);
    }
  }
}
