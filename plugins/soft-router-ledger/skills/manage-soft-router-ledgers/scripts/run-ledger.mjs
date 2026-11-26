import { run } from './ledger_tool.mjs';

try {
  console.log(JSON.stringify(await run(process.argv.slice(2)),null,2));
} catch(error) {
  console.error(JSON.stringify({error:error.message,report:error.report,timing:error.timing},null,2));
  process.exitCode=1;
}
