import path from 'node:path';
import os from 'node:os';
import { createRequire } from 'node:module';
import { pathToFileURL } from 'node:url';

let runtime;
try {
  runtime = await import('@oai/artifact-tool');
} catch (error) {
  if (error.code !== 'ERR_MODULE_NOT_FOUND') throw error;
  const candidates = [
    process.env.CODEX_WORKSPACE_NODE_MODULES,
    path.join(os.homedir(), '.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules'),
  ].filter(Boolean);
  for (const directory of candidates) {
    try {
      const require = createRequire(path.join(directory, '__ledger_runtime__.cjs'));
      runtime = await import(pathToFileURL(require.resolve('@oai/artifact-tool')).href);
      break;
    } catch (candidateError) {
      if (!['MODULE_NOT_FOUND', 'ERR_MODULE_NOT_FOUND'].includes(candidateError.code)) throw candidateError;
    }
  }
  if (!runtime) throw new Error('请先调用 load_workspace_dependencies，并通过 CODEX_WORKSPACE_NODE_MODULES 指定返回的 node_modules；不自动安装依赖。');
}
export const { FileBlob, SpreadsheetFile, Workbook } = runtime;
