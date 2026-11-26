import {
  ACCOUNT_STATUSES,
  BUSINESS_PREFIXES,
  CURRENT_PHONE_HEADERS,
  DEVICE_MODELS,
  LEGACY_PHONE_HEADERS,
  PHONE_CAPACITY,
  PHONE_COLUMN_COUNT,
  PHONE_NOTE_COLUMN_INDEX,
  SHEETS,
  XHS_BUSINESS_SHEETS,
} from "./config.mjs";

function text(value) {
  return value === null || value === undefined ? "" : String(value).trim();
}

function canonicalPhone(value) {
  return text(value).replace(/\s+/g, "").toUpperCase();
}

function phoneHeaderIndex(values) {
  return values.findIndex((row) =>
    [CURRENT_PHONE_HEADERS, LEGACY_PHONE_HEADERS].some((headers) =>
      headers.every((header, index) => text(row[index]) === header)
    ),
  );
}

export function businessSheetForPhone(phone, existingRecord = null) {
  if (existingRecord?.sheetName) return existingRecord.sheetName;
  const canonical = canonicalPhone(phone);
  const match = BUSINESS_PREFIXES.find(({ prefix }) => canonical.startsWith(prefix));
  return match?.sheet ?? "小红书调查";
}

export function isXhsBusinessSheet(sheetName) {
  return XHS_BUSINESS_SHEETS.has(sheetName);
}

export function findBlankPhoneRow(workbook, sheetName) {
  const sheet = workbook.worksheets.getItem(sheetName);
  const values = sheet.getUsedRange(false).values;
  const headerIndex = phoneHeaderIndex(values);
  if (headerIndex < 0) throw new Error(`${sheetName}表头不符合约定`);
  for (let rowIndex = headerIndex + 1; rowIndex < values.length; rowIndex += 1) {
    const row = values[rowIndex] ?? [];
    if (row.slice(0, PHONE_COLUMN_COUNT).every((value) => text(value) === "")) {
      return { sheet, sheetName, rowIndex };
    }
  }
  return null;
}

export function countBlankPhoneRows(workbook, sheetName) {
  const sheet = workbook.worksheets.getItem(sheetName);
  const values = sheet.getUsedRange(false).values;
  const headerIndex = phoneHeaderIndex(values);
  if (headerIndex < 0) throw new Error(`${sheetName}表头不符合约定`);
  return values.slice(headerIndex + 1)
    .filter((row) =>
      (row ?? []).slice(0, PHONE_COLUMN_COUNT)
        .every((value) => text(value) === ""),
    ).length;
}

function formatReservedPhoneRows(sheet, startRow, endRow) {
  const values=sheet.getUsedRange(false).values;
  const header=phoneHeaderIndex(values);
  const blank=values.findIndex((row,i)=>i>header&&row.slice(0,PHONE_COLUMN_COUNT).every(v=>text(v)===""));
  const previous=sheet.getRange(`A${blank>=0?blank+1:startRow-1}:H${blank>=0?blank+1:startRow-1}`);
  for(let row=startRow;row<=endRow;row++) {
    const target=sheet.getRange(`A${row}:H${row}`);
    target.copyFrom(previous,"all");
    target.clear({applyTo:"contents"});
    if(blank<0) {
      target.format.fill=PHONE_CAPACITY.bodyFill;
      target.format.font.color=PHONE_CAPACITY.bodyFont;
      target.format.font.bold=false;
    }
  }
}

export function ensurePhoneCapacity(workbook) {
  const changes = [];
  for (const sheetName of SHEETS.phones) {
    const sheet = workbook.worksheets.getItem(sheetName);
    const values = sheet.getUsedRange(false).values;
    const headerIndex = phoneHeaderIndex(values);
    if (headerIndex < 0) throw new Error(`${sheetName}表头不符合约定`);
    const blankBefore = values.slice(headerIndex + 1)
      .filter((row) =>
        (row ?? []).slice(0, PHONE_COLUMN_COUNT)
          .every((value) => text(value) === ""),
      ).length;
    if (blankBefore >= PHONE_CAPACITY.minimumBlankRows) continue;

    const addCount = PHONE_CAPACITY.targetBlankRows - blankBefore;
    const startRow = values.length + 1;
    const endRow = startRow + addCount - 1;
    const range = sheet.getRange(`A${startRow}:H${endRow}`);
    range.clear({ applyTo: "contents" });
    formatReservedPhoneRows(sheet, startRow, endRow);
    changes.push({
      workbook: "phones",
      sheet: sheetName,
      blankBefore,
      addedRows: addCount,
      blankAfter: PHONE_CAPACITY.targetBlankRows,
      rows: `${startRow}:${endRow}`,
    });
  }
  return changes;
}
