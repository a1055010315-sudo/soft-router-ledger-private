import fs from "node:fs/promises";
import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

export async function importXlsx(filePath) {
  return SpreadsheetFile.importXlsx(await FileBlob.load(filePath));
}

export async function loadBundle(source) {
  const [routes, inventory, phones] = await Promise.all([
    importXlsx(source.paths.routes),
    importXlsx(source.paths.inventory),
    importXlsx(source.paths.phones),
  ]);
  return { routes, inventory, phones };
}

export async function exportBundle(bundle, paths) {
  const [routes, inventory, phones] = await Promise.all([
    SpreadsheetFile.exportXlsx(bundle.routes),
    SpreadsheetFile.exportXlsx(bundle.inventory),
    SpreadsheetFile.exportXlsx(bundle.phones),
  ]);
  const exports = { routes, inventory, phones };
  await Promise.all(
    Object.keys(exports).map((key) => exports[key].save(paths[key])),
  );
  for (const filePath of Object.values(paths)) {
    const stat = await fs.stat(filePath);
    if (!stat.isFile() || stat.size === 0) {
      throw new Error(`导出文件无效：${filePath}`);
    }
  }
}
