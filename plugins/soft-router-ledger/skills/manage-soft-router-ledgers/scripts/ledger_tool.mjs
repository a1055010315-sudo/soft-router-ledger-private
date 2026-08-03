import fs from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { Workbook } from "@oai/artifact-tool";
import {
  ACCOUNT_STATUSES,
  ALERT_RED_STYLE,
  ALERT_YELLOW_STYLE,
  BACKEND_PENDING_STYLE,
  CAPACITY_MAINTENANCE_OPERATIONS,
  CURRENT_PHONE_HEADERS,
  CURRENT_ROUTE_HEADERS,
  DEVICE_MODELS,
  EXPECTED_HEADERS,
  FILE_PREFIX,
  INVENTORY_BASE_STYLE,
  LEGACY_EIGHT_ROUTE_HEADERS,
  LEGACY_PHONE_HEADERS,
  LEGACY_ROUTE_HEADERS,
  PHONE_CAPACITY,
  PHONE_BASE_STYLE,
  PHONE_COLUMN_COUNT,
  PHONE_NOTE_COLUMN_INDEX,
  PHONE_REGION_COLUMN_INDEX,
  RED_STYLE,
  ROUTE_BASE_STYLE,
  ROUTE_COLUMN_COUNT,
  ROUTE_HEADER_FALLBACK_COLORS,
  ROUTE_NAME_LIMIT,
  ROUTE_NOTE_COLUMN_INDEX,
  ROUTE_OPERATION_NOTE_ROW_HEIGHT,
  ROUTER_NUMBERS,
  SHEETS,
  TARGETED_VERIFICATION_OPERATIONS,
} from "./lib/config.mjs";
import {
  businessSheetForPhone,
  countBlankPhoneRows,
  ensurePhoneCapacity,
  findBlankPhoneRow,
  isXhsBusinessSheet,
} from "./lib/rules.mjs";
import {
  exportBundle,
  loadBundle as loadWorkbookBundle,
} from "./lib/workbook-io.mjs";
import {
  buildWriteReport,
  OPERATION_LABELS,
  WRITE_OPERATIONS,
} from "./lib/reporting.mjs";
import {
  activeBackendTasks,
  backendInstruction,
  backendTaskTimeline,
  buildBackendTaskLine,
  compactInventoryStateNote,
  hasBackendTaskHistory,
  partitionBackendRows,
  removeClosedTaskHistory,
} from "./lib/backend-tasks.mjs";

const ROUTE_BASELINES = new WeakMap();
const LEDGER_INDEX_CACHE = new WeakMap();
const ROUTE_SETTLEMENT_OPERATIONS = new Set([
  "complete-backend-task",
  "cancel-add-task",
  "confirm-route-change",
]);
const ROUTE_STATUS_STYLES = {
  使用中: {
    fill: "#DCFCE7",
    font: { color: "#15803D", bold: false },
  },
  关闭: {
    fill: "#FEE2E2",
    font: { color: "#B91C1C", bold: true },
  },
  空闲: {
    fill: "#F1F5F9",
    font: { color: "#64748B", bold: true },
  },
};

async function loadBundle(source, { captureRouteBaseline = true } = {}) {
  const bundle = await loadWorkbookBundle(source);
  if (captureRouteBaseline) {
    ROUTE_BASELINES.set(bundle, snapshotRouteRows(bundle.routes));
  }
  return bundle;
}

function text(value) {
  return value === null || value === undefined ? "" : String(value).trim();
}

function canonicalPhone(value) {
  return text(value).replace(/\s+/g, "").toUpperCase();
}

function isName(value) {
  const match = text(value).match(/^Name([1-9]\d*)$/);
  return Boolean(
    match
    && Number(match[1]) >= 1
    && Number(match[1]) <= ROUTE_NAME_LIMIT,
  );
}

function requireSupportedRouter(value) {
  const router = Number(value);
  if (!ROUTER_NUMBERS.includes(router)) {
    throw new Error(`--router必须是${ROUTER_NUMBERS.join("、")}`);
  }
  return router;
}

function isRealProxy(value) {
  const proxy = text(value);
  return proxy !== "" && proxy !== "1.1.1.1";
}

function looksLikeInventoryProxy(value) {
  const proxy = text(value);
  return proxy !== "" && proxy !== "IP/域名" && proxy.includes(".");
}

function appendNote(existing, addition) {
  const current = text(existing);
  if (!current) return addition;
  if (current.includes(addition)) return current;
  return `${current}\n${addition}`;
}

function noteLines(note) {
  return text(note)
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter(Boolean);
}

function parseOperationNote(line, lineIndex = 0) {
  const raw = text(line);
  const parts = raw.split("｜").map((part) => part.trim()).filter(Boolean);
  const fields = {};
  for (const part of parts) {
    const separator = part.indexOf("：");
    if (separator < 0) continue;
    fields[part.slice(0, separator)] = part.slice(separator + 1);
  }

  const legacy = Boolean(fields["操作"] || fields["警示ID"] || fields["警示状态"]);
  if (legacy) {
    return {
      line: raw,
      lineIndex,
      compact: false,
      timestamp: parts[0] || "",
      operation: fields["操作"] || "",
      phone: fields["手机"] || "",
      platform: fields["平台"] || "",
      route: fields["软路由"] || "",
      proxy: fields["IP"] || "",
      ipAction: fields["IP处理"] || "",
      shared: fields["共用"] || "",
      result: fields["结果"] || "",
      alertId: fields["警示ID"] || "",
      level: fields["级别"] || "",
      alertState: fields["警示状态"] || "",
      count: null,
    };
  }

  const operation = parts[1] || "";
  const countMatch = raw.match(/累计(\d+)次/);
  const phoneMatch = operation.match(/^([A-Za-z0-9]+)(?:加号|封禁下号|掉线下号)/i);
  const level = raw.includes("红待换") || raw.includes("解除红")
    ? "红"
    : (raw.includes("黄可用") || raw.includes("解除黄") ? "黄" : "");
  const alertState = raw.includes("红待换") || raw.includes("黄可用")
    ? "待处理"
    : (raw.includes("解除红") || raw.includes("解除黄") ? "已处理" : "");
  const result = parts.at(-1) || "";
  const alertId = level && alertState === "待处理"
    ? `SHORT-${safeIdPart(parts[0])}-${safeIdPart(phoneMatch?.[1] || operation)}-${level}-${lineIndex + 1}`
    : "";
  return {
    line: raw,
    lineIndex,
    compact: true,
    timestamp: parts[0] || "",
    operation,
    phone: phoneMatch?.[1] || "",
    platform: "",
    route: "",
    proxy: "",
    ipAction: result,
    shared: "",
    result,
    alertId,
    level,
    alertState,
    count: countMatch ? Number(countMatch[1]) : null,
  };
}

function operationNotes(note) {
  return noteLines(note).map((line, index) => parseOperationNote(line, index));
}

function appendOperationNote(existing, addition) {
  const parsed = parseOperationNote(addition);
  if (parsed.alertId && parsed.alertId !== "无" && parsed.operation) {
    const duplicate = operationNotes(existing).some((entry) =>
      entry.alertId === parsed.alertId && entry.operation === parsed.operation,
    );
    if (duplicate) return text(existing);
  }
  return appendNote(existing, addition);
}

function alertTimeline(note) {
  const legacyLatest = new Map();
  const compactHistory = [];
  for (const entry of operationNotes(note)) {
    if (!["红", "黄"].includes(entry.level)) continue;
    if (entry.compact) {
      if (entry.alertState === "待处理") {
        compactHistory.push({ ...entry });
      } else if (entry.alertState === "已处理") {
        for (const item of compactHistory) {
          if (item.level === entry.level && item.alertState === "待处理") {
            item.alertState = "已处理";
          }
        }
        for (const [id, item] of legacyLatest.entries()) {
          if (item.level === entry.level && item.alertState === "待处理") {
            legacyLatest.set(id, { ...item, alertState: "已处理" });
          }
        }
      }
      continue;
    }
    if (
      entry.alertId
      && entry.alertId !== "无"
      && ["待处理", "已处理"].includes(entry.alertState)
    ) {
      legacyLatest.set(entry.alertId, entry);
    }
  }
  return [...legacyLatest.values(), ...compactHistory];
}

function activeAlertsInNote(note) {
  return alertTimeline(note).filter((entry) => entry.alertState === "待处理");
}

function alertLevelRank(level) {
  if (level === "红") return 2;
  if (level === "黄") return 1;
  return 0;
}

function highestAlertLevel(alerts) {
  return alerts.reduce(
    (level, alert) => (alertLevelRank(alert.level) > alertLevelRank(level) ? alert.level : level),
    "",
  );
}

function normalizeAlertLevel(value) {
  const v = text(value).toLowerCase();
  if (["红", "red", "replace", "换ip", "换"].includes(v)) return "红";
  if (["黄", "yellow", "observe", "观察", "继续使用"].includes(v)) return "黄";
  return "";
}

function timestampLabel(timestamp) {
  return `${timestamp.slice(0, 4)}-${timestamp.slice(4, 6)}-${timestamp.slice(6, 8)} `
    + `${timestamp.slice(9, 11)}:${timestamp.slice(11, 13)}`;
}

function compactTimestampLabel(timestamp) {
  return `${timestamp.slice(4, 6)}-${timestamp.slice(6, 8)} `
    + `${timestamp.slice(9, 11)}:${timestamp.slice(11, 13)}`;
}

function safeIdPart(value) {
  return text(value).replace(/[^0-9A-Za-z\u4e00-\u9fff]+/g, "-").replace(/^-+|-+$/g, "") || "NA";
}

function makeAlertId(timestamp, subject, platformOrLevel) {
  return `ALERT-${timestamp}-${safeIdPart(subject)}-${safeIdPart(platformOrLevel)}`;
}

function compactOperationName(operation, phone, route, level, alertState) {
  if (operation === "账号封禁") return `${phone}封禁下号`;
  if (operation === "账号掉线") return `${phone}掉线下号`;
  if (operation === "确认处理完成") return "警示已处理";
  if (operation.includes("后台同步库存缺失")) return "后台库存缺失";
  if (operation.includes("后台同步更换IP")) return "后台换IP";
  if (operation.includes("后台同步配置冲突")) return "后台配置冲突";
  if (operation.includes("更换IP移出")) {
    const name = text(route).match(/Name\d+/)?.[0] || "Name";
    return `${name}换IP`;
  }
  if (operation.includes("更换IP接入")) {
    const name = text(route).match(/Name\d+/)?.[0] || "Name";
    return `${name}接入`;
  }
  if (operation === "IP风险标记") return level === "红" ? "IP标红" : "IP标黄";
  if (operation === "关联IP风险") return `${phone || "手机"}关联IP风险`;
  if (alertState === "已处理") return "警示已处理";
  return operation.replace(/[（）]/g, "").slice(0, 24) || "台账更新";
}

function buildOperationNote({
  timestamp,
  operation,
  phone = "无",
  route = "无",
  ipAction = "无",
  result,
  level = "",
  alertState = "",
  count = null,
}) {
  const parts = [
    compactTimestampLabel(timestamp),
    compactOperationName(operation, phone, route, level, alertState),
  ];
  if (Number.isInteger(count) && count >= 0) parts.push(`累计${count}次`);
  if (level && alertState === "待处理") {
    parts.push(level === "红" ? "红待换" : "黄可用");
  } else if (level && alertState === "已处理") {
    parts.push(level === "红" ? "解除红" : "解除黄");
  } else {
    parts.push(text(result) || text(ipAction) || "已更新");
  }
  return parts.join("｜");
}

function normalizePlatform(value) {
  const v = text(value).toLowerCase();
  if (["小红书", "xhs", "red"].includes(v)) return "小红书";
  if (["抖音", "douyin", "dy"].includes(v)) return "抖音";
  return "";
}

function localTimestamp(date = new Date()) {
  const parts = new Intl.DateTimeFormat("zh-CN", {
    timeZone: "Asia/Shanghai",
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
    hour: "2-digit",
    minute: "2-digit",
    hourCycle: "h23",
  }).formatToParts(date);
  const get = (type) => parts.find((part) => part.type === type)?.value ?? "";
  return `${get("year")}${get("month")}${get("day")}_${get("hour")}${get("minute")}`;
}

function addMinutes(timestamp, amount) {
  const date = new Date(Date.UTC(
    Number(timestamp.slice(0, 4)),
    Number(timestamp.slice(4, 6)) - 1,
    Number(timestamp.slice(6, 8)),
    Number(timestamp.slice(9, 11)),
    Number(timestamp.slice(11, 13)),
  ));
  date.setUTCMinutes(date.getUTCMinutes() + amount);
  const pad = (n) => String(n).padStart(2, "0");
  return `${date.getUTCFullYear()}${pad(date.getUTCMonth() + 1)}${pad(date.getUTCDate())}_${pad(date.getUTCHours())}${pad(date.getUTCMinutes())}`;
}

function cityFromRegion(rawValue) {
  const raw = text(rawValue);
  if (!raw || raw === "0" || /^-+$/.test(raw)) return "";
  const value = raw.split("-")[0].trim();
  const municipality = value.match(/^(北京|上海|天津|重庆)市?/);
  if (municipality) return municipality[1];
  const provinceCity = value.match(/(?:省|自治区)([^省市区县]+?)市/);
  if (provinceCity) return provinceCity[1];
  const firstCity = value.match(/^([^省市区县]+?)市/);
  if (firstCity) return firstCity[1];
  return value.replace(/省|市|自治区/g, "").trim();
}

function regionPartition(rawValue) {
  const value = text(rawValue);
  if (/南京|江苏/.test(value)) return "南京";
  if (/上海/.test(value)) return "上海";
  if (/杭州|浙江/.test(value)) return "杭州及浙江";
  if (/武汉|湖北/.test(value)) return "武汉及湖北";
  if (/广东|广州|佛山/.test(value)) return "广东及佛山";
  return "待核验";
}

function parseArgs(argv) {
  const positionals = [];
  const options = {};
  for (let index = 0; index < argv.length; index += 1) {
    const token = argv[index];
    if (!token.startsWith("--")) {
      positionals.push(token);
      continue;
    }
    const key = token.slice(2);
    const next = argv[index + 1];
    if (!next || next.startsWith("--")) {
      options[key] = true;
    } else {
      options[key] = next;
      index += 1;
    }
  }
  return { positionals, options };
}

function requireOption(options, key) {
  const value = options[key];
  if (value === undefined || value === true || text(value) === "") {
    throw new Error(`缺少参数 --${key}`);
  }
  return text(value);
}

function parsePhoneList(value) {
  const entries = text(value)
    .split(/[\s,，、;；]+/)
    .map((phone) => phone.trim())
    .filter(Boolean);
  const unique = new Map(entries.map((phone) => [canonicalPhone(phone), phone]));
  if (!unique.size) throw new Error("至少提供一个手机编号");
  return [...unique.entries()].map(([canonical, phone]) => ({ canonical, phone }));
}

function parseExpiryInput(value, lineNumber) {
  const raw = text(value);
  const match = raw.match(
    /^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2})(?::(\d{2}))?)?$/,
  );
  if (!match) {
    throw new Error(`第${lineNumber}行到期时间格式错误，应为YYYY-MM-DD或YYYY-MM-DD HH:mm:ss`);
  }
  const [, year, month, day, hour = "00", minute = "00", second = "00"] = match;
  const parsed = new Date(`${year}-${month}-${day}T${hour}:${minute}:${second}+08:00`);
  if (Number.isNaN(parsed.getTime())) throw new Error(`第${lineNumber}行到期时间无效：${raw}`);
  return parsed;
}

function parseInventoryEntries(raw, defaultRegion = "") {
  const lines = String(raw ?? "").replace(/^\uFEFF/, "")
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter(Boolean);
  if (!lines.length) throw new Error("没有可处理的IP条目");
  const entries = lines.map((line, index) => {
    const parts = line.split("|").map((part) => part.trim());
    if (parts.length < 5 || parts.length > 6) {
      throw new Error(
        `第${index + 1}行格式错误，应为IP|端口|用户名|密码|到期时间[|地区]`,
      );
    }
    const [proxy, port, username, password, expiryText, entryRegion] = parts;
    if (!looksLikeInventoryProxy(proxy)) throw new Error(`第${index + 1}行IP/域名无效：${proxy}`);
    if (![port, username, password, expiryText].every((value) => text(value))) {
      throw new Error(`第${index + 1}行端口、用户名、密码和到期时间均不能为空`);
    }
    const region = text(entryRegion) || text(defaultRegion) || "待核验";
    return {
      proxy: text(proxy),
      port: text(port),
      username: text(username),
      password: text(password),
      expiry: parseExpiryInput(expiryText, index + 1),
      expiryText: text(expiryText),
      region,
      partition: regionPartition(region),
    };
  });
  const duplicate = groupBy(entries, (entry) => entry.proxy.toLowerCase());
  const repeated = [...duplicate.entries()]
    .filter(([, rows]) => rows.length > 1)
    .map(([, rows]) => rows[0].proxy);
  if (repeated.length) throw new Error(`输入中存在重复IP/域名：${repeated.join("、")}`);
  return entries;
}

async function readInventoryEntries(options) {
  const inline = options.entries;
  const filePath = options["entries-file"];
  if (inline && filePath) throw new Error("--entries和--entries-file只能提供一个");
  if (!inline && !filePath) throw new Error("必须提供--entries或--entries-file");
  const raw = filePath
    ? await fs.readFile(path.resolve(text(filePath)), "utf8")
    : String(inline);
  return parseInventoryEntries(raw, text(options.region));
}

function parseRouteTargets(value) {
  if (!text(value)) return [];
  const targets = text(value).split(/[,，、;；\s]+/).filter(Boolean).map((entry) => {
    const match = entry.match(/^(?:软路由)?([123])[-:：](Name(?:60|[1-5][0-9]|[1-9]))$/i);
    if (!match) throw new Error(`目标格式错误：${entry}，应为软路由1-Name1或1:Name1`);
    return { router: Number(match[1]), name: `Name${nameNumber(match[2])}` };
  });
  const unique = new Set(targets.map(({ router, name }) => routeKey(router, name)));
  if (unique.size !== targets.length) throw new Error("目标Name不能重复");
  return targets;
}

async function exists(filePath) {
  try {
    await fs.access(filePath);
    return true;
  } catch {
    return false;
  }
}

function bundlePaths(directory, timestamp) {
  return Object.fromEntries(
    Object.entries(FILE_PREFIX).map(([key, prefix]) => [
      key,
      path.join(directory, `${prefix}_${timestamp}.xlsx`),
    ]),
  );
}

async function resolveSource(root, requested = "latest") {
  const versionPattern = /^\d{8}_\d{4}$/;
  if (requested !== "latest") {
    if (!versionPattern.test(requested)) throw new Error(`来源版本格式错误：${requested}`);
    const directory = path.join(root, requested);
    const paths = bundlePaths(directory, requested);
    for (const filePath of Object.values(paths)) {
      if (!(await exists(filePath))) throw new Error(`来源版本不完整：${filePath}`);
    }
    return { timestamp: requested, directory, paths };
  }

  const entries = await fs.readdir(root, { withFileTypes: true });
  const versions = entries
    .filter((entry) => entry.isDirectory() && versionPattern.test(entry.name))
    .map((entry) => entry.name)
    .sort()
    .reverse();
  for (const version of versions) {
    const directory = path.join(root, version);
    const paths = bundlePaths(directory, version);
    const checks = await Promise.all(Object.values(paths).map(exists));
    if (checks.every(Boolean)) return { timestamp: version, directory, paths };
  }
  throw new Error(`找不到包含三份完整台账的版本目录：${root}`);
}

async function chooseOutputTimestamp(root, requested) {
  const entries = await fs.readdir(root, { withFileTypes: true });
  const existingVersions = entries
    .filter((entry) => entry.isDirectory() && /^\d{8}_\d{4}$/.test(entry.name))
    .map((entry) => entry.name)
    .sort();
  const latestExisting = existingVersions.at(-1) || "";
  if (requested) {
    if (!/^\d{8}_\d{4}$/.test(requested)) throw new Error("时间戳必须为 YYYYMMDD_HHmm");
    if (await exists(path.join(root, requested))) throw new Error(`输出版本已存在：${requested}`);
    if (latestExisting && requested <= latestExisting) {
      throw new Error(`输出时间戳必须晚于最新版本${latestExisting}`);
    }
    return requested;
  }
  let candidate = localTimestamp();
  if (latestExisting && candidate <= latestExisting) candidate = addMinutes(latestExisting, 1);
  for (let offset = 0; offset < 120; offset += 1) {
    if (!(await exists(path.join(root, candidate)))) return candidate;
    candidate = addMinutes(candidate, 1);
  }
  throw new Error("无法在两小时窗口内找到可用版本时间戳");
}

function getValues(sheet) {
  return sheet.getUsedRange(true).values;
}

function exactHeaderIndex(values, expected) {
  return values.findIndex((row) =>
    expected.every((header, index) => text(row[index]) === header),
  );
}

function routeHeaderInfo(values) {
  const currentIndex = exactHeaderIndex(values, CURRENT_ROUTE_HEADERS);
  if (currentIndex >= 0) {
    return {
      headerIndex: currentIndex,
      columnCount: ROUTE_COLUMN_COUNT,
      legacy: false,
      renameHeader: false,
    };
  }
  const legacyEightIndex = exactHeaderIndex(values, LEGACY_EIGHT_ROUTE_HEADERS);
  if (legacyEightIndex >= 0) {
    return {
      headerIndex: legacyEightIndex,
      columnCount: ROUTE_COLUMN_COUNT,
      legacy: false,
      renameHeader: true,
    };
  }
  const legacyIndex = exactHeaderIndex(values, LEGACY_ROUTE_HEADERS);
  if (legacyIndex >= 0) {
    return {
      headerIndex: legacyIndex,
      columnCount: LEGACY_ROUTE_HEADERS.length,
      legacy: true,
      renameHeader: true,
    };
  }
  return null;
}

function phoneHeaderInfo(values) {
  const currentIndex = exactHeaderIndex(values, CURRENT_PHONE_HEADERS);
  if (currentIndex >= 0) {
    return {
      headerIndex: currentIndex,
      columnCount: PHONE_COLUMN_COUNT,
      legacy: false,
      columns: {
        phone: 0,
        model: 1,
        region: PHONE_REGION_COLUMN_INDEX,
        xhsAccount: 3,
        xhsStatus: 4,
        douyinAccount: 5,
        douyinStatus: 6,
        note: PHONE_NOTE_COLUMN_INDEX,
      },
    };
  }
  const legacyIndex = exactHeaderIndex(values, LEGACY_PHONE_HEADERS);
  if (legacyIndex >= 0) {
    return {
      headerIndex: legacyIndex,
      columnCount: LEGACY_PHONE_HEADERS.length,
      legacy: true,
      columns: {
        phone: 0,
        model: 1,
        region: null,
        xhsAccount: 2,
        xhsStatus: 3,
        douyinAccount: 4,
        douyinStatus: 5,
        note: 6,
      },
    };
  }
  return null;
}

function routeRecords(workbook) {
  const records = [];
  for (let sheetIndex = 0; sheetIndex < SHEETS.routes.length; sheetIndex += 1) {
    const sheetName = SHEETS.routes[sheetIndex];
    const sheet = workbook.worksheets.getItem(sheetName);
    const values = getValues(sheet);
    const headerInfo = routeHeaderInfo(values);
    if (!headerInfo) throw new Error(`${sheetName}表头不符合约定`);
    const { headerIndex } = headerInfo;
    const sheetRecords = [];
    for (let rowIndex = headerIndex + 1; rowIndex < values.length; rowIndex += 1) {
      if (!isName(values[rowIndex][0])) continue;
      const row = values[rowIndex];
      sheetRecords.push({
        sheet,
        sheetName,
        router: sheetIndex + 1,
        rowIndex,
        name: text(row[0]),
        proxy: text(row[1]),
        region: text(row[2]),
        phones: row.slice(3, 6).map(text).filter(Boolean),
        status: text(row[6]),
        operationNote: text(row[ROUTE_NOTE_COLUMN_INDEX]),
        offboardNote: text(row[ROUTE_NOTE_COLUMN_INDEX]),
        legacySchema: headerInfo.legacy,
      });
    }
    if (sheetRecords.length !== ROUTE_NAME_LIMIT) {
      throw new Error(`${sheetName}应有${ROUTE_NAME_LIMIT}个Name，实际${sheetRecords.length}个`);
    }
    const names = new Set(sheetRecords.map((row) => row.name));
    for (let number = 1; number <= ROUTE_NAME_LIMIT; number += 1) {
      if (!names.has(`Name${number}`)) {
        throw new Error(`${sheetName}缺少Name${number}或存在重复Name`);
      }
    }
    records.push(...sheetRecords);
  }
  return records;
}

function ensureRouteNoteColumns(workbook) {
  const changes = [];
  for (const sheetName of SHEETS.routes) {
    const sheet = workbook.worksheets.getItem(sheetName);
    const values = getValues(sheet);
    const headerInfo = routeHeaderInfo(values);
    if (!headerInfo) throw new Error(`${sheetName}表头不符合约定`);
    const headerIndex = headerInfo.headerIndex;
    const firstDataRow = headerIndex + 1;
    const dataRowCount = ROUTE_NAME_LIMIT;

    if (headerInfo.legacy) {
      const headerSource = sheet.getRangeByIndexes(headerIndex, 6, 1, 1);
      const headerTarget = sheet.getRangeByIndexes(headerIndex, ROUTE_NOTE_COLUMN_INDEX, 1, 1);
      headerTarget.copyFrom(headerSource, "all");
      headerTarget.values = [["操作备注"]];

      const bodySource = sheet.getRangeByIndexes(firstDataRow, 5, dataRowCount, 1);
      const bodyTarget = sheet.getRangeByIndexes(
        firstDataRow,
        ROUTE_NOTE_COLUMN_INDEX,
        dataRowCount,
        1,
      );
      const existingNotes = bodyTarget.values;
      bodyTarget.copyFrom(bodySource, "all");
      bodyTarget.clear({ applyTo: "contents" });
      if (existingNotes.some((row) => text(row?.[0]) !== "")) {
        bodyTarget.values = existingNotes;
      }
      for (let offset = 0; offset < dataRowCount; offset += 1) {
        const sourceCell = sheet.getRangeByIndexes(firstDataRow + offset, 5, 1, 1);
        const targetCell = sheet.getRangeByIndexes(
          firstDataRow + offset,
          ROUTE_NOTE_COLUMN_INDEX,
          1,
          1,
        );
        targetCell.format = {
          fill: colorHex(sourceCell.format.fill.color) || ROUTE_BASE_STYLE.fill,
          font: {
            color: colorHex(sourceCell.format.font.color) || ROUTE_BASE_STYLE.font.color,
            bold: Boolean(sourceCell.format.font.bold),
          },
          borders: { preset: "all", style: "thin", color: "#CBD5E1" },
          horizontalAlignment: "left",
          verticalAlignment: "center",
          wrapText: true,
        };
      }

      sheet.unmergeCells("A1:G1");
      sheet.mergeCells("A1:H1");
      sheet.unmergeCells("A2:G2");
      sheet.mergeCells("A2:H2");

      changes.push({
        workbook: "routes",
        sheet: sheetName,
        beforeColumns: LEGACY_ROUTE_HEADERS.length,
        afterColumns: ROUTE_COLUMN_COUNT,
        addedHeader: "操作备注",
      });
    } else if (headerInfo.renameHeader) {
      changes.push({
        workbook: "routes",
        sheet: sheetName,
        beforeColumns: ROUTE_COLUMN_COUNT,
        afterColumns: ROUTE_COLUMN_COUNT,
        renamedHeader: "下号备注→操作备注",
      });
    }

    const noteHeader = sheet.getRangeByIndexes(
      headerIndex,
      ROUTE_NOTE_COLUMN_INDEX,
      1,
      1,
    );
    noteHeader.values = [["操作备注"]];
    const sourceHeader = sheet.getRangeByIndexes(headerIndex, 6, 1, 1);
    noteHeader.format = {
      fill: colorHex(sourceHeader.format.fill.color)
        || ROUTE_HEADER_FALLBACK_COLORS[SHEETS.routes.indexOf(sheetName) + 1],
      font: {
        color: colorHex(sourceHeader.format.font.color) || "#FFFFFF",
        bold: true,
      },
      borders: { preset: "all", style: "thin", color: "#CBD5E1" },
      horizontalAlignment: "center",
      verticalAlignment: "center",
      wrapText: false,
    };

    const noteBody = sheet.getRangeByIndexes(
      firstDataRow,
      ROUTE_NOTE_COLUMN_INDEX,
      dataRowCount,
      1,
    );
    noteBody.format.wrapText = true;
    noteBody.format.horizontalAlignment = "left";
    noteBody.format.verticalAlignment = "center";
    noteBody.format.columnWidth = 48;
    for (let offset = 0; offset < dataRowCount; offset += 1) {
      const noteCell = sheet.getRangeByIndexes(
        firstDataRow + offset,
        ROUTE_NOTE_COLUMN_INDEX,
        1,
        1,
      );
      if (text(noteCell.values?.[0]?.[0])) {
        sheet
          .getRangeByIndexes(firstDataRow + offset, 0, 1, ROUTE_COLUMN_COUNT)
          .format.rowHeight = ROUTE_OPERATION_NOTE_ROW_HEIGHT;
      }
    }
  }
  return changes;
}

function inventoryRecords(workbook) {
  const records = [];
  for (const sheetName of SHEETS.inventory) {
    const sheet = workbook.worksheets.getItem(sheetName);
    const values = getValues(sheet);
    const headerIndex = exactHeaderIndex(values, EXPECTED_HEADERS.inventory);
    if (headerIndex < 0) throw new Error(`${sheetName}表头不符合约定`);
    for (let rowIndex = 0; rowIndex < values.length; rowIndex += 1) {
      const row = values[rowIndex];
      if (!looksLikeInventoryProxy(row[0])) continue;
      records.push({
        sheet,
        sheetName,
        rowIndex,
        proxy: text(row[0]),
        port: text(row[1]),
        username: text(row[2]),
        password: text(row[3]),
        region: text(row[4]),
        partition: text(row[5]),
        expiry: row[6],
        status: text(row[7]),
        note: text(row[8]),
      });
    }
  }
  return records;
}

function appendInventoryRows(workbook, sheetName, entries) {
  if (!entries.length) return [];
  if (!SHEETS.inventory.includes(sheetName)) {
    throw new Error(`未知库存分页：${sheetName}`);
  }
  const sheet = workbook.worksheets.getItem(sheetName);
  const values = getValues(sheet);
  const headerIndex = exactHeaderIndex(values, EXPECTED_HEADERS.inventory);
  if (headerIndex < 0) throw new Error(`${sheetName}表头不符合约定`);
  const records = inventoryRecords(workbook).filter((record) => record.sheetName === sheetName);
  const templateRow = records.at(-1)?.rowIndex;
  if (!Number.isInteger(templateRow)) throw new Error(`${sheetName}没有可复用格式的库存数据行`);

  let rowIndex = templateRow + 1;
  const additions = [];
  for (const entry of entries) {
    while (
      rowIndex < values.length
      && (values[rowIndex] ?? []).slice(0, 9).some((value) => text(value) !== "")
    ) {
      rowIndex += 1;
    }
    const target = sheet.getRangeByIndexes(rowIndex, 0, 1, 9);
    const formatSource = sheet.getRangeByIndexes(templateRow, 0, 1, 9);
    target.copyFrom(formatSource, "all");
    target.clear({ applyTo: "contents" });
    target.values = [[
      entry.proxy,
      entry.port,
      entry.username,
      entry.password,
      entry.region,
      entry.partition,
      entry.expiry,
      "备用",
      "",
    ]];
    target.format = INVENTORY_BASE_STYLE;
    sheet.getRangeByIndexes(rowIndex, 6, 1, 1).format.numberFormat = "yyyy-mm-dd hh:mm:ss";
    additions.push({
      proxy: entry.proxy,
      sheet: sheetName,
      row: rowIndex + 1,
      region: entry.region,
      partition: entry.partition,
      expiry: entry.expiryText,
      status: "备用",
      color: "无",
    });
    rowIndex += 1;
  }
  return additions;
}

function phoneRecords(workbook) {
  const records = [];
  for (const sheetName of SHEETS.phones) {
    const sheet = workbook.worksheets.getItem(sheetName);
    const values = sheet.getUsedRange(false).values;
    const headerInfo = phoneHeaderInfo(values);
    if (!headerInfo) throw new Error(`${sheetName}表头不符合约定`);
    const { headerIndex, columns } = headerInfo;
    for (let rowIndex = headerIndex + 1; rowIndex < values.length; rowIndex += 1) {
      const phone = text(values[rowIndex][columns.phone]);
      if (!phone) continue;
      records.push({
        sheet,
        sheetName,
        rowIndex,
        phone,
        canonical: canonicalPhone(phone),
        model: text(values[rowIndex][columns.model]),
        region: columns.region === null ? "" : text(values[rowIndex][columns.region]),
        xhsAccount: text(values[rowIndex][columns.xhsAccount]),
        xhsStatus: text(values[rowIndex][columns.xhsStatus]),
        douyinAccount: text(values[rowIndex][columns.douyinAccount]),
        douyinStatus: text(values[rowIndex][columns.douyinStatus]),
        note: text(values[rowIndex][columns.note]),
        columns,
        legacySchema: headerInfo.legacy,
      });
    }
  }
  return records;
}

function ensurePhoneRegionColumns(workbook) {
  const changes = [];
  for (const sheetName of SHEETS.phones) {
    const sheet = workbook.worksheets.getItem(sheetName);
    const values = sheet.getUsedRange(false).values;
    const headerInfo = phoneHeaderInfo(values);
    if (!headerInfo) throw new Error(`${sheetName}表头不符合约定`);
    if (!headerInfo.legacy) continue;

    const headerRow = headerInfo.headerIndex + 1;
    const lastRow = Math.max(values.length, headerRow);
    for (let sourceColumn = 6; sourceColumn >= 2; sourceColumn -= 1) {
      const source = sheet.getRangeByIndexes(
        headerInfo.headerIndex,
        sourceColumn,
        lastRow - headerInfo.headerIndex,
        1,
      );
      const target = sheet.getRangeByIndexes(
        headerInfo.headerIndex,
        sourceColumn + 1,
        lastRow - headerInfo.headerIndex,
        1,
      );
      target.copyFrom(source, "all");
    }

    const regionRange = sheet.getRangeByIndexes(
      headerInfo.headerIndex,
      PHONE_REGION_COLUMN_INDEX,
      lastRow - headerInfo.headerIndex,
      1,
    );
    const styleSource = sheet.getRangeByIndexes(
      headerInfo.headerIndex,
      0,
      lastRow - headerInfo.headerIndex,
      1,
    );
    regionRange.copyFrom(styleSource, "all");
    regionRange.clear({ applyTo: "contents" });
    sheet.getRangeByIndexes(
      headerInfo.headerIndex,
      PHONE_REGION_COLUMN_INDEX,
      1,
      1,
    ).values = [["地区"]];
    regionRange.format.columnWidth = 14;
    regionRange.format.horizontalAlignment = "center";
    regionRange.format.verticalAlignment = "center";

    const topRight = sheet.getRange("H1:H6");
    topRight.copyFrom(sheet.getRange("G1:G6"), "all");
    topRight.clear({ applyTo: "contents" });
    try {
      sheet.unmergeCells("A1:G1");
      sheet.unmergeCells("A2:G2");
    } catch {
      // 旧版若已取消合并，继续按新版范围统一。
    }
    sheet.mergeCells("A1:H1");
    sheet.mergeCells("A2:H2");
    sheet.getRange(`H${headerRow}:H${lastRow}`).format.columnWidth = 38;
    sheet.getRange(`H${headerRow + 1}:H${lastRow}`).format.wrapText = true;
    changes.push({
      workbook: "phones",
      sheet: sheetName,
      beforeColumns: LEGACY_PHONE_HEADERS.length,
      afterColumns: PHONE_COLUMN_COUNT,
      addedHeader: "地区",
    });
  }
  return changes;
}

function phoneWorkbookNeedsRebuild(workbook) {
  for (const sheetName of SHEETS.phones) {
    const sheet = workbook.worksheets.getItem(sheetName);
    const values = sheet.getUsedRange(false).values;
    const headerInfo = phoneHeaderInfo(values);
    if (!headerInfo || headerInfo.legacy) return true;
    const firstDataRowIndex = headerInfo.headerIndex + 1;
    if (
      sheet.getRangeByIndexes(firstDataRowIndex, 3, 1, 1).dataValidation.rule
      || sheet.getRangeByIndexes(firstDataRowIndex, 5, 1, 1).dataValidation.rule
    ) return true;
  }
  return false;
}

function rebuildPhoneWorkbook(workbook) {
  const rebuilt = Workbook.create();
  const changes = [];
  const accents = {
    家居: "#2F6FED",
    抖音调查: "#E67800",
    小红书调查: "#C8103D",
  };

  for (const sheetName of SHEETS.phones) {
    const sourceSheet = workbook.worksheets.getItem(sheetName);
    const sourceValues = sourceSheet.getUsedRange(false).values;
    const headerInfo = phoneHeaderInfo(sourceValues);
    if (!headerInfo) throw new Error(`${sheetName}表头不符合约定`);
    const headerIndex = headerInfo.headerIndex;
    const rowCount = Math.max(sourceValues.length, headerIndex + 2);
    const rows = Array.from(
      { length: rowCount },
      () => Array.from({ length: PHONE_COLUMN_COUNT }, () => ""),
    );
    const legacyBluePhones = new Set();

    for (let rowIndex = 0; rowIndex < rowCount; rowIndex += 1) {
      const sourceRow = sourceValues[rowIndex] ?? [];
      if (rowIndex < headerIndex) {
        for (let columnIndex = 0; columnIndex < Math.min(sourceRow.length, PHONE_COLUMN_COUNT); columnIndex += 1) {
          rows[rowIndex][columnIndex] = sourceRow[columnIndex] ?? "";
        }
        continue;
      }
      if (rowIndex === headerIndex) {
        rows[rowIndex] = [...CURRENT_PHONE_HEADERS];
        continue;
      }
      if (headerInfo.legacy) {
        rows[rowIndex] = [
          sourceRow[0] ?? "",
          sourceRow[1] ?? "",
          "",
          sourceRow[2] ?? "",
          sourceRow[3] ?? "",
          sourceRow[4] ?? "",
          sourceRow[5] ?? "",
          sourceRow[6] ?? "",
        ];
      } else {
        for (let columnIndex = 0; columnIndex < PHONE_COLUMN_COUNT; columnIndex += 1) {
          rows[rowIndex][columnIndex] = sourceRow[columnIndex] ?? "";
        }
      }
      const phone = canonicalPhone(rows[rowIndex][0]);
      if (phone) {
        const sourceWidth = headerInfo.legacy
          ? LEGACY_PHONE_HEADERS.length
          : PHONE_COLUMN_COUNT;
        if (
          rowStyleKind(
            sourceSheet.getRangeByIndexes(rowIndex, 0, 1, sourceWidth),
          ) === "浅蓝"
        ) {
          legacyBluePhones.add(phone);
        }
      }
    }

    const sheet = rebuilt.worksheets.add(sheetName);
    sheet.showGridLines = false;
    sheet.getRangeByIndexes(0, 0, rowCount, PHONE_COLUMN_COUNT).values = rows;
    sheet.mergeCells("A1:H1");
    sheet.mergeCells("A2:H2");

    sheet.getRange("A1:H1").format = {
      fill: "#183B59",
      font: { color: "#FFFFFF", bold: true, size: 18 },
      horizontalAlignment: "center",
      verticalAlignment: "center",
      rowHeight: 34,
    };
    sheet.getRange("A2:H2").format = {
      fill: "#EAF2F8",
      font: { color: "#64748B", bold: false, size: 10 },
      horizontalAlignment: "left",
      verticalAlignment: "center",
      rowHeight: 24,
    };

    const summary = sheet.getRange("A4:H4");
    summary.format = {
      fill: "#F1F5F9",
      font: { color: "#334155", bold: true },
      borders: {
        preset: "all",
        style: "thin",
        color: PHONE_CAPACITY.borderColor,
      },
      horizontalAlignment: "center",
      verticalAlignment: "center",
      rowHeight: 22,
    };
    sheet.getRange("A4").format = {
      fill: "#183B59",
      font: { color: "#FFFFFF", bold: true },
      borders: { preset: "all", style: "thin", color: PHONE_CAPACITY.borderColor },
      horizontalAlignment: "center",
      verticalAlignment: "center",
    };
    sheet.getRange("C4").format = {
      fill: accents[sheetName],
      font: { color: "#FFFFFF", bold: true },
      borders: { preset: "all", style: "thin", color: PHONE_CAPACITY.borderColor },
      horizontalAlignment: "center",
      verticalAlignment: "center",
    };
    sheet.getRange("E4").format = {
      fill: "#64748B",
      font: { color: "#FFFFFF", bold: true },
      borders: { preset: "all", style: "thin", color: PHONE_CAPACITY.borderColor },
      horizontalAlignment: "center",
      verticalAlignment: "center",
    };
    sheet.getRange("A5:H5").format = {
      fill: "#FFFFFF",
      borders: { preset: "all", style: "thin", color: PHONE_CAPACITY.borderColor },
      rowHeight: 18,
    };

    sheet.getRangeByIndexes(headerIndex, 0, 1, PHONE_COLUMN_COUNT).format = {
      fill: accents[sheetName],
      font: { color: "#FFFFFF", bold: true, size: 11 },
      borders: {
        preset: "all",
        style: "thin",
        color: PHONE_CAPACITY.borderColor,
      },
      horizontalAlignment: "center",
      verticalAlignment: "center",
      rowHeight: 26,
    };
    const firstDataRow = headerIndex + 2;
    const lastDataRow = rowCount;
    const body = sheet.getRange(`A${firstDataRow}:H${lastDataRow}`);
    body.format = {
      fill: PHONE_CAPACITY.bodyFill,
      font: { color: PHONE_CAPACITY.bodyFont, bold: false },
      borders: {
        preset: "all",
        style: "thin",
        color: PHONE_CAPACITY.borderColor,
      },
      horizontalAlignment: "center",
      verticalAlignment: "center",
      wrapText: false,
      rowHeight: PHONE_CAPACITY.rowHeight,
    };
    sheet.getRange(`H${firstDataRow}:H${lastDataRow}`).format = {
      fill: PHONE_CAPACITY.bodyFill,
      font: { color: PHONE_CAPACITY.bodyFont, bold: false },
      borders: {
        preset: "all",
        style: "thin",
        color: PHONE_CAPACITY.borderColor,
      },
      horizontalAlignment: "left",
      verticalAlignment: "center",
      wrapText: true,
    };
    sheet.getRange(`A${firstDataRow}:A${lastDataRow}`).format.numberFormat = "@";
    sheet.getRange(`D${firstDataRow}:D${lastDataRow}`).format.numberFormat = "@";
    sheet.getRange(`F${firstDataRow}:F${lastDataRow}`).format.numberFormat = "@";
    sheet.getRange(`B${firstDataRow}:B${lastDataRow}`).dataValidation = {
      rule: { type: "list", values: DEVICE_MODELS },
    };
    sheet.getRange(`E${firstDataRow}:E${lastDataRow}`).dataValidation = {
      rule: { type: "list", values: ACCOUNT_STATUSES },
    };
    sheet.getRange(`G${firstDataRow}:G${lastDataRow}`).dataValidation = {
      rule: { type: "list", values: ACCOUNT_STATUSES },
    };

    const widths = [14, 12, 12, 21, 13, 21, 13, 38];
    for (let columnIndex = 0; columnIndex < widths.length; columnIndex += 1) {
      sheet.getRangeByIndexes(0, columnIndex, rowCount, 1).format.columnWidth = widths[columnIndex];
    }
    for (let rowIndex = headerIndex + 1; rowIndex < rowCount; rowIndex += 1) {
      if (legacyBluePhones.has(canonicalPhone(rows[rowIndex][0]))) {
        sheet.getRangeByIndexes(rowIndex, 0, 1, PHONE_COLUMN_COUNT).format = BACKEND_PENDING_STYLE;
      }
    }
    changes.push({
      workbook: "phones",
      sheet: sheetName,
      beforeColumns: headerInfo.columnCount,
      afterColumns: PHONE_COLUMN_COUNT,
      rebuiltLayout: true,
      addedHeader: headerInfo.legacy ? "地区" : null,
    });
  }
  return { workbook: rebuilt, changes };
}

function normalizePhoneSheetLayout(workbook) {
  for (const sheetName of SHEETS.phones) {
    const sheet = workbook.worksheets.getItem(sheetName);
    const values = sheet.getUsedRange(false).values;
    const headerInfo = phoneHeaderInfo(values);
    if (!headerInfo || headerInfo.legacy) {
      throw new Error(`${sheetName}未完成8列手机表迁移`);
    }
    const headerRowIndex = headerInfo.headerIndex;
    const firstDataRowIndex = headerRowIndex + 1;
    const lastRowIndex = Math.max(values.length - 1, firstDataRowIndex);
    const rowCount = lastRowIndex - firstDataRowIndex + 1;

    const noteHeader = sheet.getRangeByIndexes(
      headerRowIndex,
      PHONE_NOTE_COLUMN_INDEX,
      1,
      1,
    );
    const headerStyleSource = sheet.getRangeByIndexes(headerRowIndex, 0, 1, 1);
    noteHeader.values = [["备注"]];
    noteHeader.format = {
      fill: colorHex(headerStyleSource.format.fill.color) || "#1D4ED8",
      font: {
        color: colorHex(headerStyleSource.format.font.color) || "#FFFFFF",
        bold: true,
      },
      borders: {
        preset: "all",
        style: "thin",
        color: PHONE_CAPACITY.borderColor,
      },
      horizontalAlignment: "center",
      verticalAlignment: "center",
      wrapText: false,
    };

    const noteBody = sheet.getRangeByIndexes(
      firstDataRowIndex,
      PHONE_NOTE_COLUMN_INDEX,
      rowCount,
      1,
    );
    noteBody.format = {
      fill: PHONE_CAPACITY.bodyFill,
      font: { color: PHONE_CAPACITY.bodyFont, bold: false },
      borders: {
        preset: "all",
        style: "thin",
        color: PHONE_CAPACITY.borderColor,
      },
      horizontalAlignment: "left",
      verticalAlignment: "center",
      wrapText: true,
      rowHeight: PHONE_CAPACITY.rowHeight,
      columnWidth: 38,
    };

    for (const columnIndex of [
      PHONE_REGION_COLUMN_INDEX,
      3,
      5,
      PHONE_NOTE_COLUMN_INDEX,
    ]) {
      sheet.getRangeByIndexes(firstDataRowIndex, columnIndex, rowCount, 1)
        .dataValidation.clear();
    }
    sheet.getRangeByIndexes(firstDataRowIndex, 1, rowCount, 1).dataValidation = {
      rule: { type: "list", values: DEVICE_MODELS },
    };
    sheet.getRangeByIndexes(firstDataRowIndex, 4, rowCount, 1).dataValidation = {
      rule: { type: "list", values: ACCOUNT_STATUSES },
    };
    sheet.getRangeByIndexes(firstDataRowIndex, 6, rowCount, 1).dataValidation = {
      rule: { type: "list", values: ACCOUNT_STATUSES },
    };
  }
}

function phoneRegionBindingMap(routes) {
  return groupBy(
    routes.flatMap((route) =>
      route.phones.map((phone) => ({
        canonical: canonicalPhone(phone),
        phone,
        router: route.router,
        name: route.name,
        region: route.region,
        proxy: route.proxy,
      }))
    ),
    (row) => row.canonical,
  );
}

function resolvedPhoneRegion(binding, inventoryByProxy) {
  if (!binding) return { region: "", source: "未绑定", inventoryMatches: 0 };
  const inventoryMatches = inventoryByProxy.get(binding.proxy) ?? [];
  return {
    region: inventoryMatches[0]?.region || binding.region || "",
    source: inventoryMatches[0]?.region ? "IP库存表" : "软路由台账",
    inventoryMatches: inventoryMatches.length,
  };
}

function syncPhoneRegions(bundle) {
  const routes = routeRecords(bundle.routes);
  const inventoryByProxy = groupBy(
    inventoryRecords(bundle.inventory),
    (row) => row.proxy,
  );
  const phones = phoneRecords(bundle.phones);
  const bindings = phoneRegionBindingMap(routes);
  const changes = [];
  const conflicts = [];
  for (const phone of phones) {
    const matches = bindings.get(phone.canonical) ?? [];
    if (matches.length > 1) {
      conflicts.push({
        phone: phone.phone,
        bindings: matches.map((row) => ({
          router: row.router,
          name: row.name,
          proxy: row.proxy,
          region: row.region,
        })),
      });
      continue;
    }
    const resolved = resolvedPhoneRegion(matches[0], inventoryByProxy);
    if (resolved.inventoryMatches > 1) {
      conflicts.push({
        phone: phone.phone,
        issue: "IP库存存在重复记录",
        proxy: matches[0]?.proxy ?? "",
        inventoryMatches: resolved.inventoryMatches,
      });
      continue;
    }
    const nextRegion = resolved.region;
    if (phone.region === nextRegion) continue;
    phone.sheet
      .getRangeByIndexes(phone.rowIndex, PHONE_REGION_COLUMN_INDEX, 1, 1)
      .values = [[nextRegion]];
    changes.push({
      phone: phone.phone,
      business: phone.sheetName,
      row: phone.rowIndex + 1,
      regionBefore: phone.region,
      regionAfter: nextRegion,
      router: matches[0]?.router ?? null,
      name: matches[0]?.name ?? "",
      proxy: matches[0]?.proxy ?? "",
      regionSource: resolved.source,
    });
  }
  if (conflicts.length) {
    throw new Error(`手机存在多个软路由绑定，无法唯一回填地区：${JSON.stringify(conflicts)}`);
  }
  return changes;
}

function phoneBusinessMap(phones) {
  return new Map(phones.map((record) => [record.canonical, record.sheetName]));
}

function phoneBusiness(phone, businessMap) {
  return businessMap.get(canonicalPhone(phone)) || businessSheetForPhone(phone);
}

function routeBusinessCounts(route, businessMap) {
  const counts = { xhs: 0, douyin: 0 };
  for (const phone of route.phones) {
    if (isXhsBusinessSheet(phoneBusiness(phone, businessMap))) counts.xhs += 1;
    else counts.douyin += 1;
  }
  return counts;
}

function proxyXhsCount(routes, proxy, businessMap) {
  return routes
    .filter((route) => route.proxy === proxy)
    .reduce((sum, route) => sum + routeBusinessCounts(route, businessMap).xhs, 0);
}

function latestIpCount(note, currentCount) {
  let count = null;
  let historicalPending = false;
  for (const line of noteLines(note)) {
    const match = line.match(/累计(\d+)次/);
    if (match) count = Number(match[1]);
    if (line.includes("历史待核验")) historicalPending = true;
    if (line.includes("次数核准")) historicalPending = false;
  }
  return {
    count: count === null ? currentCount : count,
    hasStoredCount: count !== null,
    historicalPending: count === null ? true : historicalPending,
  };
}

function compactLedgerNote(timestamp, action, count, result) {
  const parts = [compactTimestampLabel(timestamp), action];
  if (Number.isInteger(count) && count >= 0) parts.push(`累计${count}次`);
  if (result) parts.push(result);
  return parts.join("｜");
}

function ensureIpCountSeed(record, timestamp, currentCount) {
  const info = latestIpCount(cellText(record, 8), currentCount);
  if (info.hasStoredCount) return { ...info, noteAdded: "" };
  const line = `累计${currentCount}次｜历史待核验`;
  appendInventoryNote(record, line);
  return {
    count: currentCount,
    hasStoredCount: true,
    historicalPending: true,
    noteAdded: line,
  };
}

function routeDuplicateProxySet(routes) {
  return new Set(
    [...groupBy(
      routes.filter((row) => isRealProxy(row.proxy)),
      (row) => row.proxy,
    ).entries()]
      .filter(([, rows]) => rows.length > 1)
      .map(([proxy]) => proxy),
  );
}

function activeLevelForInventory(record) {
  return highestAlertLevel(activeAlertsInNote(cellText(record, 8)));
}

function nameNumber(name) {
  return Number(text(name).replace(/^Name/, "")) || 0;
}

function removePhoneFromRoute(route, phone) {
  const canonical = canonicalPhone(phone);
  const range = route.sheet.getRangeByIndexes(route.rowIndex, 3, 1, 3);
  const row = range.values?.[0] ?? [];
  const matches = row
    .map((value, index) => ({ value, index }))
    .filter(({ value }) => canonicalPhone(value) === canonical);
  if (matches.length !== 1) {
    throw new Error(`软路由${route.router}-${route.name}应找到唯一手机编号，实际${matches.length}个：${phone}`);
  }
  route.sheet.getRangeByIndexes(route.rowIndex, 3 + matches[0].index, 1, 1)
    .clear({ applyTo: "contents" });
  return 3 + matches[0].index;
}

function addPhoneToRoute(route, phone) {
  const range = route.sheet.getRangeByIndexes(route.rowIndex, 3, 1, 3);
  const row = range.values?.[0] ?? [];
  const emptyIndex = row.findIndex((value) => text(value) === "");
  if (emptyIndex < 0) throw new Error(`软路由${route.router}-${route.name}没有空手机栏`);
  route.sheet.getRangeByIndexes(route.rowIndex, 3 + emptyIndex, 1, 1).values = [[phone]];
  return 3 + emptyIndex;
}

function cellText(record, columnIndex) {
  return text(record.sheet.getRangeByIndexes(record.rowIndex, columnIndex, 1, 1).values?.[0]?.[0]);
}

function writeNoteCell(record, columnIndex, note) {
  const range = record.sheet.getRangeByIndexes(record.rowIndex, columnIndex, 1, 1);
  range.values = [[note]];
  range.format.wrapText = true;
  record.sheet.getRangeByIndexes(record.rowIndex, 0, 1, columnIndex + 1).format.autofitRows();
}

function appendInventoryNote(record, addition) {
  const before = cellText(record, 8);
  const after = appendOperationNote(before, addition);
  if (after !== before) writeNoteCell(record, 8, after);
  return { before, after, added: after !== before };
}

function appendRouteOffboardNote(route, addition) {
  const before = cellText(route, ROUTE_NOTE_COLUMN_INDEX);
  const after = appendNote(before, addition);
  if (after !== before) writeNoteCell(route, ROUTE_NOTE_COLUMN_INDEX, after);
  return { before, after, added: after !== before };
}

function appendRouteOperationNote(route, addition) {
  const change = appendRouteOffboardNote(route, addition);
  if (change.added) {
    route.sheet
      .getRangeByIndexes(route.rowIndex, 0, 1, ROUTE_COLUMN_COUNT)
      .format.rowHeight = ROUTE_OPERATION_NOTE_ROW_HEIGHT;
  }
  return change;
}

function appendPhoneNote(record, addition) {
  const noteColumn = record.columns?.note ?? PHONE_NOTE_COLUMN_INDEX;
  const before = cellText(record, noteColumn);
  const after = appendOperationNote(before, addition);
  if (after !== before) writeNoteCell(record, noteColumn, after);
  return { before, after, added: after !== before };
}

function removeTaskNoteLines(record, columnIndex, task, lines) {
  const before = cellText(record, columnIndex);
  const after = removeClosedTaskHistory(before, task, lines);
  const removed = Math.max(0, noteLines(before).length - noteLines(after).length);
  if (after !== before) writeNoteCell(record, columnIndex, after);
  return { before, after, removed };
}

function compactInventoryRecordState(record, currentCount) {
  const before = cellText(record, 8);
  const countInfo = latestIpCount(before, currentCount);
  const activeLines = activeAlertsInNote(before).map((alert) => alert.line);
  const after = compactInventoryStateNote(before, {
    count: countInfo.count,
    historicalPending: countInfo.historicalPending,
    activeLines,
  });
  const removed = Math.max(0, noteLines(before).length - noteLines(after).length);
  if (after !== before) writeNoteCell(record, 8, after);
  return { before, after, removed, count: countInfo.count };
}

function settleTaskRemarks(route, task, closingLine, phoneRecord = null) {
  const routeNote = cellText(route, ROUTE_NOTE_COLUMN_INDEX);
  const stillActive = activeBackendTasks(routeNote, {
    router: route.router,
    name: route.name,
  }).some((item) => item.key === task.key);
  if (stillActive) {
    throw new Error(`待办完成事件未能闭环，停止清理备注：软路由${route.router}-${route.name}`);
  }
  const routeChange = removeTaskNoteLines(
    route,
    ROUTE_NOTE_COLUMN_INDEX,
    task,
    [task.raw, closingLine],
  );
  const phoneChange = phoneRecord
    ? removeTaskNoteLines(
      phoneRecord,
      phoneRecord.columns?.note ?? PHONE_NOTE_COLUMN_INDEX,
      task,
      [task.raw, closingLine],
    )
    : { removed: 0 };
  return {
    routeRemoved: routeChange.removed,
    phoneRemoved: phoneChange.removed,
  };
}

function colorHex(color) {
  try {
    return text(color?.hex || color?.value).toUpperCase();
  } catch {
    return "";
  }
}

function rowStyleKind(range) {
  const fill = colorHex(range.format.fill.color);
  const font = colorHex(range.format.font.color);
  const bold = Boolean(range.format.font.bold);
  if (
    fill === ALERT_RED_STYLE.fill
    && font === ALERT_RED_STYLE.font.color
    && bold
  ) return "红";
  if (
    fill === ALERT_YELLOW_STYLE.fill
    && font === ALERT_YELLOW_STYLE.font.color
    && bold
  ) return "黄";
  if (
    fill === BACKEND_PENDING_STYLE.fill
    && font === BACKEND_PENDING_STYLE.font.color
    && bold
  ) return "浅蓝";
  if (fill === RED_STYLE.fill && font === RED_STYLE.font.color && bold) return "结构红";
  return "";
}

function applyManagedStyle(range, level, baseStyle, backendPending = false) {
  const before = rowStyleKind(range);
  if (before === "结构红") return { before, after: before, changed: false };
  if (level === "红") range.format = ALERT_RED_STYLE;
  else if (level === "黄") range.format = ALERT_YELLOW_STYLE;
  else if (backendPending) range.format = BACKEND_PENDING_STYLE;
  else if (["红", "黄", "浅蓝"].includes(before)) range.format = baseStyle;
  const after = rowStyleKind(range);
  return { before, after, changed: before !== after };
}

function prepareRouteStatusStyles(workbook) {
  for (const sheetName of SHEETS.routes) {
    const sheet = workbook.worksheets.getItem(sheetName);
    const values = getValues(sheet);
    const headerInfo = routeHeaderInfo(values);
    if (!headerInfo) throw new Error(`${sheetName}表头不符合约定`);
    const firstRow = headerInfo.headerIndex + 2;
    const lastRow = firstRow + ROUTE_NAME_LIMIT - 1;
    sheet.getRange(`G${firstRow}:G${lastRow}`).conditionalFormats.deleteAll();
  }
}

function applyStaticRouteStatusStyle(route) {
  const style = ROUTE_STATUS_STYLES[route.status];
  if (!style) return;
  route.sheet.getRangeByIndexes(route.rowIndex, 6, 1, 1).format = style;
}

function isBackendPendingPhone(record) {
  return rowStyleKind(
    record.sheet.getRangeByIndexes(
      record.rowIndex,
      0,
      1,
      record.legacySchema ? LEGACY_PHONE_HEADERS.length : PHONE_COLUMN_COUNT,
    ),
  ) === "浅蓝";
}

function activeInventoryAlerts(inventory) {
  const rows = [];
  for (const record of inventory) {
    for (const alert of activeAlertsInNote(cellText(record, 8))) {
      rows.push({ ...alert, inventoryRecord: record });
    }
  }
  return rows;
}

function alertStateHistory(inventory) {
  const rows = [];
  for (const record of inventory) {
    for (const alert of alertTimeline(cellText(record, 8))) {
      rows.push({ ...alert, inventoryRecord: record });
    }
  }
  return rows;
}

function routeRefs(routes) {
  return routes.map((row) => `软路由${row.router}-${row.name}`);
}

function uniquePhonesFromRoutes(routes) {
  return [...new Map(
    routes.flatMap((row) => row.phones)
      .map((phone) => [canonicalPhone(phone), phone]),
  ).values()].filter(Boolean);
}

function proxyContext(routes, proxy) {
  const linkedRoutes = routes.filter((row) => row.proxy === proxy);
  return {
    routes: linkedRoutes,
    routeText: routeRefs(linkedRoutes).join("、") || "无",
    phones: uniquePhonesFromRoutes(linkedRoutes),
  };
}

function routeKey(router, name) {
  return `${Number(router)}:${text(name)}`;
}

function snapshotValue(value) {
  if (value instanceof Date) return value.toISOString();
  return value === null || value === undefined ? "" : String(value);
}

function snapshotRouteRows(workbook) {
  return new Map(routeRecords(workbook).map((route) => {
    const range = route.sheet.getRangeByIndexes(
      route.rowIndex,
      0,
      1,
      ROUTE_COLUMN_COUNT,
    );
    return [routeKey(route.router, route.name), {
      router: route.router,
      name: route.name,
      values: (range.values?.[0] ?? []).map(snapshotValue),
      style: rowStyleKind(range),
    }];
  }));
}

function changedRouteFields(before, after) {
  const fields = [];
  for (let index = 0; index < ROUTE_COLUMN_COUNT; index += 1) {
    if ((before?.values?.[index] ?? "") !== (after.values[index] ?? "")) {
      fields.push(CURRENT_ROUTE_HEADERS[index]);
    }
  }
  if ((before?.style ?? "") !== after.style) fields.push("行颜色");
  return fields;
}

function ensureRouteModificationTasks(bundle, operation, timestamp) {
  const baseline = ROUTE_BASELINES.get(bundle);
  if (!baseline || ROUTE_SETTLEMENT_OPERATIONS.has(operation)) return [];

  const current = snapshotRouteRows(bundle.routes);
  const index = buildLedgerIndex(bundle);
  const taskState = collectBackendTaskState(bundle, index);
  const alertsByProxy = groupBy(
    activeInventoryAlerts(index.inventory),
    (entry) => entry.inventoryRecord.proxy,
  );
  const additions = [];

  for (const [key, after] of current.entries()) {
    const before = baseline.get(key);
    const fields = changedRouteFields(before, after);
    if (!fields.length) continue;
    const route = index.routesByKey.get(key);
    if (!route) continue;
    const routeTasks = taskState.byRoute.get(key) ?? [];
    const riskLevel = highestAlertLevel(alertsByProxy.get(route.proxy) ?? []);
    if (routeTasks.length || riskLevel || after.style === "结构红") continue;

    const taskLine = buildBackendTaskLine({
      timestamp: compactTimestampLabel(timestamp),
      color: "蓝",
      state: "pending",
      pendingType: "confirmation",
      subject: route.name,
      action: "台账修改",
      router: route.router,
      name: route.name,
      currentIp: before?.values?.[1] ?? "",
      targetIp: after.values[1] ?? "",
      result: `变更 ${fields.join("、")}`,
    });
    appendRouteOperationNote(route, taskLine);
    additions.push({
      router: route.router,
      name: route.name,
      fields,
      taskLine,
    });
  }
  return additions;
}

function buildLedgerIndex(bundle) {
  const cached = LEDGER_INDEX_CACHE.get(bundle);
  if (cached) return cached;
  const routes = routeRecords(bundle.routes);
  const inventory = inventoryRecords(bundle.inventory);
  const phones = phoneRecords(bundle.phones);
  const index = {
    routes,
    inventory,
    phones,
    routesByKey: new Map(routes.map((row) => [routeKey(row.router, row.name), row])),
    routesByProxy: groupBy(routes.filter((row) => isRealProxy(row.proxy)), (row) => row.proxy),
    inventoryByProxy: groupBy(inventory, (row) => row.proxy),
    phonesByCanonical: groupBy(phones, (row) => row.canonical),
    businessMap: phoneBusinessMap(phones),
  };
  LEDGER_INDEX_CACHE.set(bundle, index);
  return index;
}

function invalidateLedgerIndex(bundle) {
  LEDGER_INDEX_CACHE.delete(bundle);
}

function collectBackendTaskState(bundle, index = buildLedgerIndex(bundle)) {
  const all = index.routes.flatMap((route) =>
    backendTaskTimeline(route.operationNote, {
      router: route.router,
      name: route.name,
    }).map((task) => ({ ...task, routeRecord: route }))
  );
  const active = all.filter((task) => task.state === "pending");
  const activeBluePhones = new Set(
    active.filter((task) => task.color === "蓝" && task.phone)
      .map((task) => canonicalPhone(task.phone)),
  );
  const historyPhones = new Set(
    all.filter((task) => task.color === "蓝" && task.phone)
      .map((task) => canonicalPhone(task.phone)),
  );
  const legacyBluePhones = new Set(
    index.phones
      .filter((phone) =>
        rowStyleKind(phone.sheet.getRangeByIndexes(
          phone.rowIndex,
          0,
          1,
          phone.legacySchema ? LEGACY_PHONE_HEADERS.length : PHONE_COLUMN_COUNT,
        )) === "浅蓝"
        && !historyPhones.has(phone.canonical)
        && !hasBackendTaskHistory(phone.note)
      )
      .map((phone) => phone.canonical),
  );
  for (const canonical of legacyBluePhones) activeBluePhones.add(canonical);
  return {
    all,
    active,
    activeBluePhones,
    legacyBluePhones,
    byRoute: groupBy(active, (task) => routeKey(task.router, task.name)),
    reservedIps: new Set(
      active.map((task) => task.targetIp).filter((ip) => isRealProxy(ip)),
    ),
  };
}

function highestTaskColor(tasks) {
  if (tasks.some((task) => task.color === "红")) return "红";
  if (tasks.some((task) => task.color === "黄")) return "黄";
  if (tasks.some((task) => task.color === "蓝")) return "浅蓝";
  return "";
}

function reconcileAlertStyles(bundle) {
  prepareRouteStatusStyles(bundle.routes);
  const index = buildLedgerIndex(bundle);
  const { routes, inventory, phones } = index;
  const taskState = collectBackendTaskState(bundle, index);
  const pendingPhones = taskState.activeBluePhones;
  const active = activeInventoryAlerts(inventory);
  const alertsByProxy = groupBy(active, (row) => row.inventoryRecord.proxy);
  const changes = [];

  for (const record of inventory) {
    const level = highestAlertLevel(alertsByProxy.get(record.proxy) ?? []);
    const range = record.sheet.getRangeByIndexes(record.rowIndex, 0, 1, 9);
    const style = applyManagedStyle(range, level, INVENTORY_BASE_STYLE);
    if (style.changed) {
      changes.push({
        workbook: "inventory",
        sheet: record.sheetName,
        row: record.rowIndex + 1,
        proxy: record.proxy,
        before: style.before || "正常",
        after: style.after || "正常",
      });
    }
  }

  for (const route of routes) {
    const inventoryLevel = highestAlertLevel(alertsByProxy.get(route.proxy) ?? []);
    const routeTaskColor = highestTaskColor(
      taskState.byRoute.get(routeKey(route.router, route.name)) ?? [],
    );
    const level = inventoryLevel === "红" || routeTaskColor === "红"
      ? "红"
      : (inventoryLevel === "黄" || routeTaskColor === "黄" ? "黄" : "");
    const backendPending = route.phones
      .some((phone) => pendingPhones.has(canonicalPhone(phone)))
      || routeTaskColor === "浅蓝";
    const range = route.sheet.getRangeByIndexes(route.rowIndex, 0, 1, ROUTE_COLUMN_COUNT);
    const style = applyManagedStyle(range, level, ROUTE_BASE_STYLE, backendPending);
    if (!style.after) applyStaticRouteStatusStyle(route);
    if (style.changed) {
      changes.push({
        workbook: "routes",
        sheet: route.sheetName,
        row: route.rowIndex + 1,
        router: route.router,
        name: route.name,
        proxy: route.proxy,
        backendPending,
        before: style.before || "正常",
        after: style.after || "正常",
      });
    }
  }
  for (const phone of phones) {
    const backendPending = pendingPhones.has(phone.canonical);
    const range = phone.sheet.getRangeByIndexes(
      phone.rowIndex,
      0,
      1,
      phone.legacySchema ? LEGACY_PHONE_HEADERS.length : PHONE_COLUMN_COUNT,
    );
    const style = applyManagedStyle(range, "", PHONE_BASE_STYLE, backendPending);
    if (style.changed) {
      changes.push({
        workbook: "phones",
        sheet: phone.sheetName,
        row: phone.rowIndex + 1,
        phone: phone.phone,
        before: style.before || "正常",
        after: style.after || "正常",
      });
    }
  }
  return changes;
}

function alertStyleAudit(bundle) {
  const index = buildLedgerIndex(bundle);
  const { routes, inventory, phones } = index;
  const taskState = collectBackendTaskState(bundle, index);
  const pendingPhones = taskState.activeBluePhones;
  const active = activeInventoryAlerts(inventory);
  const alertsByProxy = groupBy(active, (row) => row.inventoryRecord.proxy);
  const mismatches = [];

  for (const record of inventory) {
    const expected = highestAlertLevel(alertsByProxy.get(record.proxy) ?? []);
    const actual = rowStyleKind(record.sheet.getRangeByIndexes(record.rowIndex, 0, 1, 9));
    const accepted = expected
      ? actual === expected || actual === "结构红"
      : ["", "结构红"].includes(actual);
    if (!accepted) {
      mismatches.push({
        workbook: "inventory",
        sheet: record.sheetName,
        row: record.rowIndex + 1,
        proxy: record.proxy,
        expected: expected || "正常",
        actual: actual || "正常",
      });
    }
  }

  for (const route of routes) {
    const inventoryLevel = highestAlertLevel(alertsByProxy.get(route.proxy) ?? []);
    const routeTaskColor = highestTaskColor(
      taskState.byRoute.get(routeKey(route.router, route.name)) ?? [],
    );
    const level = inventoryLevel === "红" || routeTaskColor === "红"
      ? "红"
      : (inventoryLevel === "黄" || routeTaskColor === "黄" ? "黄" : "");
    const backendPending = route.phones
      .some((phone) => pendingPhones.has(canonicalPhone(phone)))
      || routeTaskColor === "浅蓝";
    const expected = level || (backendPending ? "浅蓝" : "");
    const actual = rowStyleKind(
      route.sheet.getRangeByIndexes(route.rowIndex, 0, 1, ROUTE_COLUMN_COUNT),
    );
    const accepted = expected
      ? actual === expected || actual === "结构红"
      : ["", "结构红"].includes(actual);
    if (!accepted) {
      mismatches.push({
        workbook: "routes",
        sheet: route.sheetName,
        row: route.rowIndex + 1,
        router: route.router,
        name: route.name,
        proxy: route.proxy,
        expected: expected || "正常",
        actual: actual || "正常",
      });
    }
  }

  for (const phone of phones) {
    const actual = rowStyleKind(phone.sheet.getRangeByIndexes(
      phone.rowIndex,
      0,
      1,
      phone.legacySchema ? LEGACY_PHONE_HEADERS.length : PHONE_COLUMN_COUNT,
    ));
    const expectedBlue = pendingPhones.has(phone.canonical);
    if (expectedBlue && actual !== "浅蓝") {
      mismatches.push({
        workbook: "phones",
        sheet: phone.sheetName,
        row: phone.rowIndex + 1,
        phone: phone.phone,
        expected: "浅蓝",
        actual: actual || "正常",
      });
      continue;
    }
    if (
      !expectedBlue
      && actual === "浅蓝"
      && hasBackendTaskHistory(phone.note)
    ) {
      mismatches.push({
        workbook: "phones",
        sheet: phone.sheetName,
        row: phone.rowIndex + 1,
        phone: phone.phone,
        expected: "正常",
        actual: "浅蓝",
      });
      continue;
    }
    if (["红", "黄"].includes(actual)) {
      mismatches.push({
        workbook: "phones",
        sheet: phone.sheetName,
        row: phone.rowIndex + 1,
        phone: phone.phone,
        expected: "不标色",
        actual,
      });
    }
  }
  return mismatches;
}

function groupBy(items, keyFn) {
  const map = new Map();
  for (const item of items) {
    const key = keyFn(item);
    if (!map.has(key)) map.set(key, []);
    map.get(key).push(item);
  }
  return map;
}

function duplicateSummary(map, formatFn) {
  return [...map.entries()]
    .filter(([, values]) => values.length > 1)
    .map(([key, values]) => ({ key, refs: values.map(formatFn) }));
}

function serialToDate(serial) {
  return new Date(Date.UTC(1899, 11, 30) + Number(serial) * 86400000);
}

function dateToSerial(date) {
  return (date.getTime() - Date.UTC(1899, 11, 30)) / 86400000;
}

function addCalendarMonthsToDate(date, months) {
  const result = new Date(date.getTime());
  const originalDay = result.getUTCDate();
  result.setUTCDate(1);
  result.setUTCMonth(result.getUTCMonth() + months);
  const lastDay = new Date(Date.UTC(
    result.getUTCFullYear(),
    result.getUTCMonth() + 1,
    0,
  )).getUTCDate();
  result.setUTCDate(Math.min(originalDay, lastDay));
  return result;
}

function shiftExpiry(value, months) {
  if (typeof value === "number" && Number.isFinite(value)) {
    return dateToSerial(addCalendarMonthsToDate(serialToDate(value), months));
  }
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return addCalendarMonthsToDate(value, months);
  }
  const parsed = new Date(text(value));
  if (!Number.isNaN(parsed.getTime())) {
    return addCalendarMonthsToDate(parsed, months);
  }
  throw new Error(`无法识别到期日：${text(value) || "(空白)"}`);
}

function redactInventory(record) {
  return {
    sheet: record.sheetName,
    proxy: record.proxy,
    region: record.region,
    partition: record.partition,
    expiry: record.expiry,
    status: record.status,
    note: record.note,
  };
}

async function importBackendCsv(filePath) {
  const csvText = (await fs.readFile(filePath, "utf8")).replace(/^\uFEFF/, "");
  const workbook = await Workbook.fromCSV(csvText, { sheetName: "后台" });
  const values = workbook.worksheets.getItem("后台").getUsedRange(true).values;
  const headers = values[0].map(text);
  const required = ["ID", "代理IP", "端口", "账号", "密码", "地区", "延迟"];
  const indexes = new Map(headers.map((header, index) => [header, index]));
  for (const header of required) {
    if (!indexes.has(header)) throw new Error(`${path.basename(filePath)}缺少字段：${header}`);
  }
  const rows = values.slice(1)
    .filter((row) => text(row[indexes.get("ID")]))
    .map((row) => ({
      id: text(row[indexes.get("ID")]),
      proxy: text(row[indexes.get("代理IP")]),
      port: text(row[indexes.get("端口")]),
      username: text(row[indexes.get("账号")]),
      password: text(row[indexes.get("密码")]),
      regionRaw: text(row[indexes.get("地区")]),
      region: cityFromRegion(row[indexes.get("地区")]),
      latency: Number(row[indexes.get("延迟")]) || 0,
    }));
  return {
    ...partitionBackendRows(rows, path.basename(filePath)),
    filePath,
    totalRows: rows.length,
  };
}

function backendPathEntries(options) {
  return ROUTER_NUMBERS.flatMap((router) => {
    const value = text(options[`backend-route${router}`]);
    return value ? [[router, path.resolve(value)]] : [];
  });
}

async function loadBackendExports(options, { required = false } = {}) {
  const entries = backendPathEntries(options);
  if (!entries.length) {
    if (required) {
      throw new Error(
        `必须显式提供至少一个后台文件：${ROUTER_NUMBERS
          .map((router) => `--backend-route${router} <path>`)
          .join("、")}`,
      );
    }
    return null;
  }
  const imported = await Promise.all(
    entries.map(async ([router, filePath]) => [
      router,
      await importBackendCsv(filePath),
    ]),
  );
  const results = new Map(imported);
  return {
    paths: Object.fromEntries(entries),
    byRouter: new Map(
      imported.map(([router, result]) => [
        router,
        new Map(result.rows.map((row) => [row.id, row])),
      ]),
    ),
    all: imported.flatMap(([router, result]) =>
      result.rows.map((row) => ({ ...row, router }))
    ),
    ignoredBackendRows: imported.flatMap(([router, result]) =>
      result.ignoredBackendRows.map((name) => ({ router, name }))
    ),
    outOfScopeConfiguredNames: imported.flatMap(([router, result]) =>
      result.outOfScopeConfiguredNames.map((row) => ({ ...row, router }))
    ),
    totalRows: Object.fromEntries(
      imported.map(([router, result]) => [router, result.totalRows]),
    ),
  };
}

async function optionalBackendAudit(routes, options) {
  const backend = await loadBackendExports(options);
  if (!backend) return null;
  const mismatches = [];
  for (const row of routes.filter((route) => backend.byRouter.has(route.router))) {
    const current = isRealProxy(row.proxy) ? row.proxy : "";
    const backendProxy = text(backend.byRouter.get(row.router).get(row.name)?.proxy);
    const expected = isRealProxy(backendProxy) ? backendProxy : "";
    if (current !== expected) {
      mismatches.push({
        router: row.router,
        name: row.name,
        ledgerProxy: current,
        backendProxy: expected,
      });
    }
  }
  return {
    files: backend.paths,
    mismatches,
    comparedRouters: [...backend.byRouter.keys()],
    ignoredBackendRows: backend.ignoredBackendRows,
    outOfScopeConfiguredNames: backend.outOfScopeConfiguredNames,
    totalRows: backend.totalRows,
  };
}

function workbookShapes(bundle) {
  const result = {};
  for (const [key, names] of Object.entries(SHEETS)) {
    result[key] = Object.fromEntries(names.map((name) => {
      const values = bundle[key].worksheets.getItem(name).getUsedRange(false).values;
      return [name, [values.length, Math.max(...values.map((row) => row.length))]];
    }));
  }
  return result;
}

function validateWorkbookContract(bundle) {
  const index = buildLedgerIndex(bundle);
  for (const [key, names] of Object.entries(SHEETS)) {
    const actual = (awaitableItems(bundle[key].worksheets)).map((sheet) => sheet.name);
    for (const name of names) {
      if (!actual.includes(name)) throw new Error(`${FILE_PREFIX[key]}缺少工作表：${name}`);
    }
    if (actual.length !== names.length) {
      throw new Error(`${FILE_PREFIX[key]}工作表数量应为${names.length}，实际${actual.length}`);
    }
  }
  return index;
}

function awaitableItems(collection) {
  return collection.items ?? [];
}

function updateVersionLabels(bundle, timestamp) {
  for (const [key, names] of Object.entries(SHEETS)) {
    for (const sheetName of names) {
      const sheet = bundle[key].worksheets.getItem(sheetName);
      const current = text(sheet.getRange("A2").values?.[0]?.[0]);
      const next = /版本：\s*\d{8}_\d{4}/.test(current)
        ? current.replace(/版本：\s*\d{8}_\d{4}/, `版本：${timestamp}`)
        : `版本：${timestamp}${current ? `｜${current}` : ""}`;
      const width = Math.max(...getValues(sheet).map((row) => row.length));
      sheet.getRangeByIndexes(1, 0, 1, width).values = [
        Array.from({ length: width }, () => next),
      ];
    }
  }
}

async function scanFormulaErrors(workbook) {
  const pattern = /#REF!|#DIV\/0!|#VALUE!|#NAME\?|#N\/A/;
  const errors = [];
  for (const sheet of awaitableItems(workbook.worksheets)) {
    const values = getValues(sheet);
    for (let rowIndex = 0; rowIndex < values.length; rowIndex += 1) {
      for (let columnIndex = 0; columnIndex < values[rowIndex].length; columnIndex += 1) {
        const value = text(values[rowIndex][columnIndex]);
        if (pattern.test(value)) {
          errors.push({
            sheet: sheet.name,
            row: rowIndex + 1,
            column: columnIndex + 1,
            value,
          });
        }
      }
    }
  }
  return errors;
}

function allRenderTargets() {
  return Object.entries(SHEETS).flatMap(([key, names]) =>
    names.map((sheetName, index) => ({ key, sheetName, index })),
  );
}

function fullVerificationProfile() {
  const targets = allRenderTargets();
  return { mode: `完整${targets.length}页`, targets };
}

function targetedVerificationProfile(operation, changes, structuralChange) {
  if (structuralChange) {
    return fullVerificationProfile();
  }
  if (Array.isArray(changes.verificationTargets) && changes.verificationTargets.length) {
    const targets = changes.verificationTargets
      .filter(({ key, sheetName }) => SHEETS[key]?.includes(sheetName))
      .map(({ key, sheetName }) => ({
        key,
        sheetName,
        index: SHEETS[key].indexOf(sheetName),
      }));
    const unique = new Map(targets.map((target) => [
      `${target.key}:${target.sheetName}`,
      target,
    ]));
    if (unique.size) {
      return {
        mode: `定向${unique.size}页`,
        targets: [...unique.values()],
      };
    }
  }
  if (!TARGETED_VERIFICATION_OPERATIONS.has(operation)) {
    return fullVerificationProfile();
  }
  const targets = [
    { key: "routes", sheetName: `软路由${changes.router}` },
    { key: "inventory", sheetName: changes.inventorySheet },
    { key: "phones", sheetName: changes.business },
  ];
  if (targets.some(({ key, sheetName }) => !SHEETS[key]?.includes(sheetName))) {
    return fullVerificationProfile();
  }
  const unique = new Map(
    targets.map((target) => [`${target.key}:${target.sheetName}`, {
      ...target,
      index: SHEETS[target.key].indexOf(target.sheetName),
    }]),
  );
  return { mode: "定向三页", targets: [...unique.values()] };
}

async function renderSelected(bundle, previewDir, targets = allRenderTargets()) {
  await fs.mkdir(previewDir, { recursive: true });
  return Promise.all(targets.map(async ({ key, sheetName, index }) => {
    const blob = await bundle[key].render({
      sheetName,
      autoCrop: "all",
      scale: 1,
      format: "png",
    });
    const filePath = path.join(
      previewDir,
      `${key}_${String(index + 1).padStart(2, "0")}_${sheetName}.png`,
    );
    await fs.writeFile(filePath, new Uint8Array(await blob.arrayBuffer()));
    return filePath;
  }));
}

async function renderAll(bundle, previewDir) {
  return renderSelected(bundle, previewDir);
}

async function verifyExportedBundle({
  sourceShapes,
  bundle,
  timestamp,
  previewDir,
  profile,
  requirePhoneCapacity,
}) {
  validateWorkbookContract(bundle);
  const outputShapes = workbookShapes(bundle);
  const structureErrors = [];
  for (const key of Object.keys(sourceShapes)) {
    for (const sheetName of Object.keys(sourceShapes[key])) {
      if (JSON.stringify(sourceShapes[key][sheetName]) !== JSON.stringify(outputShapes[key][sheetName])) {
        structureErrors.push({
          workbook: key,
          sheet: sheetName,
          before: sourceShapes[key][sheetName],
          after: outputShapes[key][sheetName],
        });
      }
    }
  }
  const versionErrors = [];
  for (const [key, names] of Object.entries(SHEETS)) {
    for (const sheetName of names) {
      const value = text(bundle[key].worksheets.getItem(sheetName).getRange("A2").values?.[0]?.[0]);
      if (!value.includes(timestamp)) versionErrors.push({ workbook: key, sheet: sheetName, value });
    }
  }
  const formulaErrors = {};
  for (const key of Object.keys(bundle)) {
    formulaErrors[key] = await scanFormulaErrors(bundle[key]);
  }
  const formulaPass = Object.values(formulaErrors)
    .every((value) => value.length === 0);
  const capacityErrors = requirePhoneCapacity
    ? SHEETS.phones.flatMap((sheetName) => {
      const blankRows = countBlankPhoneRows(bundle.phones, sheetName);
      return blankRows < PHONE_CAPACITY.minimumBlankRows
        ? [{ sheet: sheetName, blankRows }]
        : [];
    })
    : [];
  if (structureErrors.length || versionErrors.length || !formulaPass || capacityErrors.length) {
    throw new Error(
      `导出验收失败：${JSON.stringify({
        structureErrors,
        versionErrors,
        formulaErrors,
        capacityErrors,
      })}`,
    );
  }
  const previews = await renderSelected(bundle, previewDir, profile.targets);
  return {
    structureErrors,
    versionErrors,
    formulaErrors,
    capacityErrors,
    previews,
  };
}

async function commitBundle({ root, source, bundle, requestedTimestamp, dryRun, operation, changes }) {
  const commitStartedAt = Date.now();
  const timestamp = dryRun
    ? (text(requestedTimestamp) || localTimestamp())
    : await chooseOutputTimestamp(root, requestedTimestamp);
  const prepareStartedAt = Date.now();
  const routeSchemaChanges = ensureRouteNoteColumns(bundle.routes);
  let phoneSchemaChanges = [];
  if (phoneWorkbookNeedsRebuild(bundle.phones)) {
    const rebuiltPhones = rebuildPhoneWorkbook(bundle.phones);
    bundle.phones = rebuiltPhones.workbook;
    phoneSchemaChanges = rebuiltPhones.changes;
  }
  normalizePhoneSheetLayout(bundle.phones);
  invalidateLedgerIndex(bundle);
  const phoneRegionChanges = syncPhoneRegions(bundle);
  const previousCapacityChanges = changes.phoneCapacityChanges ?? [];
  const automaticCapacityChanges = CAPACITY_MAINTENANCE_OPERATIONS.has(operation)
    ? ensurePhoneCapacity(bundle.phones)
    : [];
  const phoneCapacityChanges = [
    ...previousCapacityChanges,
    ...automaticCapacityChanges,
  ];
  invalidateLedgerIndex(bundle);
  const routeModificationTasks = ensureRouteModificationTasks(bundle, operation, timestamp);
  const includeAutomaticRouteTargets = Array.isArray(changes.verificationTargets)
    || TARGETED_VERIFICATION_OPERATIONS.has(operation);
  const verificationTargets = includeAutomaticRouteTargets
    ? [
      ...(changes.verificationTargets ?? []),
      ...routeModificationTasks.map(({ router }) => ({
        key: "routes",
        sheetName: `软路由${router}`,
      })),
    ]
    : [];
  invalidateLedgerIndex(bundle);
  const alertStyleChanges = reconcileAlertStyles(bundle);
  const prepareMs = Date.now() - prepareStartedAt;
  const committedChanges = {
    ...changes,
    verificationTargets,
    routeSchemaChanges,
    phoneSchemaChanges,
    phoneRegionChanges,
    phoneCapacityChanges,
    routeModificationTasks,
    alertStyleChanges,
  };
  const structuralChange = routeSchemaChanges.length > 0
    || phoneSchemaChanges.length > 0
    || phoneCapacityChanges.length > 0;
  const verificationProfile = targetedVerificationProfile(
    operation,
    committedChanges,
    structuralChange,
  );
  if (dryRun) {
    return {
      ok: true,
      dryRun: true,
      operation,
      sourceVersion: source.timestamp,
      changes: committedChanges,
      timing: {
        prepareMs,
        commitMs: Date.now() - commitStartedAt,
      },
      verification: {
        mode: verificationProfile.mode,
        reimported: false,
        previews: [],
      },
    };
  }
  const finalDir = path.join(root, timestamp);
  const stagingDir = await fs.mkdtemp(path.join(os.tmpdir(), "manage-soft-router-ledgers-"));
  const stagingPaths = bundlePaths(stagingDir, timestamp);
  const finalPaths = bundlePaths(finalDir, timestamp);
  const sourceShapes = workbookShapes(bundle);
  updateVersionLabels(bundle, timestamp);
  const exportStartedAt = Date.now();
  await exportBundle(bundle, stagingPaths);
  const exportMs = Date.now() - exportStartedAt;
  const verifyStartedAt = Date.now();
  const stagedBundle = await loadBundle(
    {
      timestamp,
      directory: stagingDir,
      paths: stagingPaths,
    },
    { captureRouteBaseline: false },
  );
  const verification = await verifyExportedBundle({
    sourceShapes,
    bundle: stagedBundle,
    timestamp,
    previewDir: path.join(stagingDir, "previews"),
    profile: verificationProfile,
    requirePhoneCapacity: CAPACITY_MAINTENANCE_OPERATIONS.has(operation),
  });
  const verifyRenderMs = Date.now() - verifyStartedAt;
  const publishStartedAt = Date.now();
  await fs.mkdir(finalDir, { recursive: false });
  await Promise.all(Object.keys(finalPaths).map((key) => fs.copyFile(stagingPaths[key], finalPaths[key])));
  const publishMs = Date.now() - publishStartedAt;
  const previewNames = verification.previews.map((filePath) => path.basename(filePath));
  const tempRoot = path.resolve(os.tmpdir());
  const resolvedStaging = path.resolve(stagingDir);
  let stagingCleaned = false;
  if (
    path.dirname(resolvedStaging) === tempRoot
    && path.basename(resolvedStaging).startsWith("manage-soft-router-ledgers-")
  ) {
    await fs.rm(resolvedStaging, { recursive: true, force: true });
    stagingCleaned = true;
  }
  return {
    ok: true,
    dryRun: false,
    operation,
    sourceVersion: source.timestamp,
    outputVersion: timestamp,
    outputDir: finalDir,
    outputPaths: finalPaths,
    changes: committedChanges,
    timing: {
      prepareMs,
      verifyRenderMs,
      exportMs,
      publishMs,
      commitMs: Date.now() - commitStartedAt,
    },
    verification: {
      mode: verificationProfile.mode,
      reimported: true,
      structureErrors: verification.structureErrors,
      versionErrors: verification.versionErrors,
      formulaErrors: verification.formulaErrors,
      capacityErrors: verification.capacityErrors,
      previews: [],
      previewNames,
      stagingCleaned,
    },
  };
}

async function audit(root, source, render, options = {}) {
  const bundle = await loadBundle(source, { captureRouteBaseline: false });
  const index = validateWorkbookContract(bundle);
  const { routes, inventory, phones } = index;
  const inventoryByProxy = groupBy(inventory, (row) => row.proxy);
  const routeByProxy = groupBy(routes.filter((row) => isRealProxy(row.proxy)), (row) => row.proxy);
  const phoneByCanonical = groupBy(phones, (row) => row.canonical);
  const phoneRegionBindings = phoneRegionBindingMap(routes);
  const businessMap = phoneBusinessMap(phones);
  const routePhoneCanonicals = new Set(routes.flatMap((row) => row.phones.map(canonicalPhone)));
  const phoneCanonicals = new Set(phones.map((row) => row.canonical));
  const missingInventory = routes
    .filter((row) => isRealProxy(row.proxy) && !inventoryByProxy.has(row.proxy))
    .map((row) => ({
      router: row.router,
      name: row.name,
      proxy: row.proxy,
      status: row.status,
    }));
  const alerts = activeInventoryAlerts(inventory).map((alert) => {
    const context = proxyContext(routes, alert.inventoryRecord.proxy);
    return {
      alertId: alert.alertId,
      level: alert.level,
      state: alert.alertState,
      operation: alert.operation,
      phone: alert.phone,
      platform: alert.platform,
      proxy: alert.inventoryRecord.proxy,
      region: alert.inventoryRecord.region,
      inventoryStatus: alert.inventoryRecord.status,
      routes: routeRefs(context.routes),
      phones: context.phones,
      pendingAction: alert.ipAction,
      note: alert.line,
    };
  });
  const styleMismatches = alertStyleAudit(bundle);
  const xhsCapacity = routes.map((row) => {
    const counts = routeBusinessCounts(row, businessMap);
    return {
      router: row.router,
      name: row.name,
      proxy: row.proxy,
      xhsAccounts: counts.xhs,
      douyinAccounts: counts.douyin,
      grandfathered: counts.xhs >= 3,
    };
  });
  const ipCountIssues = inventory.flatMap((record) => {
    const current = proxyXhsCount(routes, record.proxy, businessMap);
    const info = latestIpCount(cellText(record, 8), current);
    if (info.hasStoredCount && info.count < current) {
      return [{
        proxy: record.proxy,
        storedCount: info.count,
        currentXhsAccounts: current,
        issue: "累计次数小于当前在用号数",
      }];
    }
    return [];
  });
  const backendTaskState = collectBackendTaskState(bundle);
  const backendTasks = backendTaskState.active.map((task) => ({
    color: task.color,
    phone: task.phone,
    router: task.router,
    name: task.name,
    currentIp: task.currentIp,
    targetIp: task.targetIp,
    instruction: backendInstruction(task),
  }));
  const backendPending = backendTasks.filter((task) => task.color === "蓝");
  const pendingChecks = [
    ...alerts.map((alert) => ({
      color: alert.level,
      meaning: alert.level === "红"
        ? "高风险或结构异常待检验"
        : "仍可使用但质量待检验",
      phone: alert.phone,
      proxy: alert.proxy,
      routes: alert.routes,
      pendingAction: alert.pendingAction,
    })),
    ...backendTasks.map((item) => ({
      color: item.color,
      meaning: item.color === "蓝"
        ? "加号已写台账、等待人工后台"
        : (item.color === "红" ? "高风险待人工更换后台IP" : "待人工检查或更换后台IP"),
      phone: item.phone,
      proxy: item.targetIp || item.currentIp,
      routes: [`软路由${item.router}-${item.name}`],
      pendingAction: item.instruction.instruction,
    })),
  ];
  const backend = await optionalBackendAudit(routes, options);
  const phoneRegionMismatches = phones.flatMap((phone) => {
    const matches = phoneRegionBindings.get(phone.canonical) ?? [];
    if (matches.length > 1) {
      return [{
        phone: phone.phone,
        business: phone.sheetName,
        actualRegion: phone.region,
        issue: "手机存在多个软路由绑定",
        bindings: matches.map((row) => `软路由${row.router}-${row.name}`),
      }];
    }
    const resolved = resolvedPhoneRegion(matches[0], inventoryByProxy);
    if (resolved.inventoryMatches > 1) {
      return [{
        phone: phone.phone,
        business: phone.sheetName,
        actualRegion: phone.region,
        issue: "IP库存存在重复记录",
        proxy: matches[0]?.proxy ?? "",
        inventoryMatches: resolved.inventoryMatches,
      }];
    }
    const expectedRegion = resolved.region;
    return phone.region === expectedRegion
      ? []
      : [{
        phone: phone.phone,
        business: phone.sheetName,
        actualRegion: phone.region,
        expectedRegion,
        binding: matches[0]
          ? `软路由${matches[0].router}-${matches[0].name}`
          : "未绑定",
        regionSource: resolved.source,
      }];
  });
  let previews = [];
  let previewDir = null;
  if (render) {
    previewDir = await fs.mkdtemp(path.join(os.tmpdir(), "manage-soft-router-ledgers-audit-"));
    previews = await renderAll(bundle, previewDir);
  }
  return {
    ok: true,
    operation: "audit",
    sourceVersion: source.timestamp,
    paths: source.paths,
    counts: {
      routePositions: routes.length,
      configuredRoutePositions: routes.filter((row) => isRealProxy(row.proxy)).length,
      uniqueConfiguredProxies: routeByProxy.size,
      inventory: inventory.length,
      phones: phones.length,
      phonesWithRegion: phones.filter((row) => row.region).length,
      backendPendingPhones: backendPending.length,
    },
    inventoryDuplicates: duplicateSummary(
      inventoryByProxy,
      (row) => `${row.sheetName}!${row.rowIndex + 1}`,
    ),
    routeDuplicateProxies: duplicateSummary(
      routeByProxy,
      (row) => `软路由${row.router}-${row.name}`,
    ),
    phoneDuplicates: duplicateSummary(
      phoneByCanonical,
      (row) => `${row.sheetName}!${row.rowIndex + 1}:${row.phone}`,
    ),
    ipOneNameConflicts: duplicateSummary(
      routeByProxy,
      (row) => `软路由${row.router}-${row.name}`,
    ),
    grandfatheredThreeAccountNames: xhsCapacity.filter((row) => row.grandfathered),
    mixedBusinessNames: xhsCapacity.filter((row) =>
      row.xhsAccounts > 0 && row.douyinAccounts > 0,
    ),
    ipCountIssues,
    phoneRegionMismatches,
    missingInventory,
    routePhonesMissingFromPhoneLedger: [...routePhoneCanonicals]
      .filter((phone) => !phoneCanonicals.has(phone))
      .sort(),
    backendMismatches: backend?.mismatches ?? null,
    backendComparedRouters: backend?.comparedRouters ?? [],
    ignoredBackendRows: backend?.ignoredBackendRows ?? [],
    outOfScopeConfiguredNames: backend?.outOfScopeConfiguredNames ?? [],
    backendPending,
    backendTasks,
    legacyBluePhones: [...backendTaskState.legacyBluePhones],
    pendingChecks,
    activeAlerts: alerts,
    alertStyleMismatches: styleMismatches,
    previews,
    previewDir,
  };
}

async function listAlerts(root, source, includeAll = false) {
  const bundle = await loadBundle(source, { captureRouteBaseline: false });
  const index = validateWorkbookContract(bundle);
  const { routes, inventory, phones } = index;
  const inventoryByProxy = groupBy(inventory, (row) => row.proxy);
  const alerts = (includeAll ? alertStateHistory(inventory) : activeInventoryAlerts(inventory))
    .map((alert) => {
      const record = alert.inventoryRecord;
      const context = proxyContext(routes, record.proxy);
      return {
        alertId: alert.alertId,
        level: alert.level,
        state: alert.alertState,
        operation: alert.operation,
        phone: alert.phone,
        platform: alert.platform,
        proxy: record.proxy,
        region: record.region,
        inventorySheet: record.sheetName,
        inventoryStatus: cellText(record, 7),
        routes: routeRefs(context.routes),
        phones: context.phones,
        pendingAction: alert.ipAction,
        result: alert.result,
        note: alert.line,
      };
    });
  const structural = routes
    .filter((row) => isRealProxy(row.proxy) && !inventoryByProxy.has(row.proxy))
    .map((row) => ({
      alertId: `STRUCT-R${row.router}-${row.name}-${safeIdPart(row.proxy)}`,
      level: "红",
      state: "待处理",
      operation: "后台IP缺失库存",
      phone: row.phones.join("、") || "无",
      platform: "无",
      proxy: row.proxy,
      region: row.region,
      inventorySheet: "不存在",
      inventoryStatus: "不存在",
      routes: [`软路由${row.router}-${row.name}`],
      phones: row.phones,
      pendingAction: "补库存或更换后台IP",
      result: "结构警示",
      note: "",
    }));
  const backendPending = phones
    .filter(isBackendPendingPhone)
    .map((phone) => {
      const bindings = routes.filter((route) =>
        route.phones.some((value) => canonicalPhone(value) === phone.canonical)
      );
      return {
        color: "浅蓝",
        state: "待检验",
        meaning: "台账已记录、后台待检验",
        phone: phone.phone,
        business: phone.sheetName,
        routes: routeRefs(bindings),
        proxies: [...new Set(bindings.map((route) => route.proxy).filter(Boolean))],
        pendingAction: "核对后台Name/IP后清除浅蓝",
      };
    });
  return {
    ok: true,
    operation: "list-alerts",
    sourceVersion: source.timestamp,
    includeAll,
    alerts,
    structuralAlerts: structural,
    backendPending,
    counts: {
      activeOrSelected: alerts.length,
      red: alerts.filter((row) => row.level === "红").length,
      yellow: alerts.filter((row) => row.level === "黄").length,
      blue: backendPending.length,
      structural: structural.length,
    },
    styleMismatches: alertStyleAudit(bundle),
  };
}

async function listBackendTasks(root, source, includeAll = false) {
  const bundle = await loadBundle(source, { captureRouteBaseline: false });
  const index = validateWorkbookContract(bundle);
  const taskState = collectBackendTaskState(bundle, index);
  const selected = includeAll ? taskState.all : taskState.active;
  const tasks = selected.map((task) => ({
    color: task.color,
    state: task.state,
    type: task.taskType,
    pendingType: task.pendingType === "confirmation"
      ? "待确认"
      : (task.color === "黄" ? "待处理" : "待后台"),
    router: task.router,
    name: task.name,
    phone: task.phone,
    currentIp: task.currentIp,
    targetIp: task.targetIp,
    instruction: backendInstruction(task).instruction,
    completionCondition: backendInstruction(task).completionCondition,
    note: task.raw,
  }));
  const inventoryAlerts = activeInventoryAlerts(index.inventory).map((alert) => ({
    color: alert.level,
    proxy: alert.inventoryRecord.proxy,
    operation: alert.operation,
    pendingAction: alert.ipAction,
  }));
  return {
    ok: true,
    operation: "list-backend-tasks",
    sourceVersion: source.timestamp,
    includeAll,
    tasks,
    legacyBluePhones: [...taskState.legacyBluePhones],
    inventoryAlerts,
    counts: {
      active: tasks.filter((task) => task.state === "pending").length,
      blue: tasks.filter((task) => task.color === "蓝" && task.state === "pending").length,
      red: tasks.filter((task) => task.color === "红" && task.state === "pending").length,
      yellow: tasks.filter((task) => task.color === "黄" && task.state === "pending").length,
      legacyBlue: taskState.legacyBluePhones.size,
    },
    styleMismatches: alertStyleAudit(bundle),
  };
}

async function queryPhone(root, source, requestedPhone) {
  const bundle = await loadBundle(source, { captureRouteBaseline: false });
  const index = validateWorkbookContract(bundle);
  const canonical = canonicalPhone(requestedPhone);
  const phones = index.phones.filter((row) => row.canonical === canonical);
  const routes = index.routes
    .filter((row) => row.phones.some((phone) => canonicalPhone(phone) === canonical));
  const inventory = index.inventory;
  const inventoryByProxy = index.inventoryByProxy;
  const taskState = collectBackendTaskState(bundle, index);
  const backendTasks = taskState.active.filter((task) =>
    canonicalPhone(task.phone) === canonical
    || routes.some((route) => route.router === task.router && route.name === task.name)
  );
  const backendPending = backendTasks.some((task) => task.color === "蓝")
    || taskState.legacyBluePhones.has(canonical);
  const bindingProxies = new Set(routes.map((row) => row.proxy));
  const alerts = activeInventoryAlerts(inventory)
    .filter((alert) =>
      bindingProxies.has(alert.inventoryRecord.proxy)
      || canonicalPhone(alert.phone) === canonical,
    )
    .map((alert) => ({
      alertId: alert.alertId,
      level: alert.level,
      state: alert.alertState,
      operation: alert.operation,
      proxy: alert.inventoryRecord.proxy,
      pendingAction: alert.ipAction,
      result: alert.result,
    }));
  const pendingChecks = [
    ...alerts.map((alert) => ({
      color: alert.level,
      state: "待检验",
      meaning: alert.level === "红"
        ? "高风险待换检验"
        : "可继续使用但待观察检验",
      proxy: alert.proxy,
      pendingAction: alert.pendingAction,
    })),
    ...backendTasks.map((task) => ({
      color: task.color,
      state: "待检验",
      meaning: task.color === "蓝"
        ? "加号已写台账、等待人工后台"
        : (task.color === "红" ? "待人工更换后台IP" : "待人工检查或更换IP"),
      proxy: task.targetIp || task.currentIp,
      pendingAction: backendInstruction(task).instruction,
    })),
  ];
  return {
    ok: true,
    operation: "query-phone",
    sourceVersion: source.timestamp,
    requestedPhone,
    phoneRecords: phones.map((row) => ({
      business: row.sheetName,
      phone: row.phone,
      model: row.model,
      region: row.region,
      xhsAccount: row.xhsAccount,
      xhsStatus: row.xhsStatus,
      douyinAccount: row.douyinAccount,
      douyinStatus: row.douyinStatus,
      note: row.note,
      backendStatus: backendPending ? "待后台（蓝）" : "已完成或未标记",
    })),
    bindings: routes.map((row) => ({
      router: row.router,
      name: row.name,
      phones: row.phones,
      routeStatus: row.status,
      operationNote: row.operationNote,
      offboardNote: row.offboardNote,
      proxy: row.proxy,
      routeRegion: row.region,
      routeStyle: rowStyleKind(
        row.sheet.getRangeByIndexes(row.rowIndex, 0, 1, ROUTE_COLUMN_COUNT),
      ) || "正常",
      inventory: (inventoryByProxy.get(row.proxy) ?? []).map(redactInventory),
    })),
    conflicts: {
      duplicatePhoneRows: phones.length > 1,
      multipleBindings: routes.length > 1,
    },
    backendStatus: backendPending ? "待后台（蓝）" : "已完成或未标记",
    backendTasks: backendTasks.map((task) => ({
      color: task.color,
      router: task.router,
      name: task.name,
      currentIp: task.currentIp,
      targetIp: task.targetIp,
      instruction: backendInstruction(task),
    })),
    activeAlerts: alerts,
    pendingChecks,
  };
}

async function syncBackend(root, source, options) {
  const acceptBackend = options["accept-backend"] === true
    || text(options["accept-backend"]).toLowerCase() === "true";
  const [bundle, backendInput] = await Promise.all([
    loadBundle(source, { captureRouteBaseline: acceptBackend }),
    loadBackendExports(options, { required: true }),
  ]);
  const index = validateWorkbookContract(bundle);
  const backendPaths = backendInput.paths;
  const backendByRouter = backendInput.byRouter;
  const backendAll = backendInput.all;
  const { routes: routesBefore, inventory, phones } = index;
  const selectedRoutes = routesBefore.filter((route) => backendByRouter.has(route.router));
  const inventoryByProxy = groupBy(inventory, (row) => row.proxy);
  const configuredBackend = backendAll.filter((row) => isRealProxy(row.proxy));
  const backendByProxy = groupBy(configuredBackend, (row) => row.proxy);
  const duplicateBackend = duplicateSummary(
    backendByProxy,
    (row) => `软路由${row.router}-${row.id}`,
  );
  const backendMismatches = selectedRoutes.flatMap((route) => {
    const backend = backendByRouter.get(route.router).get(route.name);
    const actual = isRealProxy(backend?.proxy) ? backend.proxy : "";
    const target = isRealProxy(route.proxy) ? route.proxy : "";
    return actual === target ? [] : [{
      router: route.router,
      name: route.name,
      ledgerTargetIp: target,
      backendIp: actual,
      phones: route.phones,
      instruction: `软路由${route.router}-${route.name}后台应为${target || "空配置"}`,
    }];
  });
  const missingInventoryCheck = configuredBackend
    .filter((row) => !(inventoryByProxy.get(row.proxy)?.length))
    .map((row) => ({
      router: row.router,
      name: row.id,
      proxy: row.proxy,
      region: row.region,
    }));
  if (!acceptBackend) {
    return {
      ok: true,
      operation: "sync-backend-check",
      sourceVersion: source.timestamp,
      backendPaths,
      backendMismatches,
      duplicateBackend,
      missingInventory: missingInventoryCheck,
      comparedRouters: [...backendByRouter.keys()],
      ignoredBackendRows: backendInput.ignoredBackendRows,
      outOfScopeConfiguredNames: backendInput.outOfScopeConfiguredNames,
      ledgerChanged: false,
      instruction: "默认只核验后台，不覆盖台账；确需以后台为准时使用--accept-backend --confirm",
    };
  }
  if (backendInput.outOfScopeConfiguredNames.length) {
    throw new Error(
      `后台存在Name61以后的已配置记录，停止覆盖：${JSON.stringify(
        backendInput.outOfScopeConfiguredNames.map((row) => ({
          router: row.router,
          name: row.id,
          proxy: row.proxy,
        })),
      )}`,
    );
  }
  const confirmed = options.confirm === true || text(options.confirm).toLowerCase() === "true";
  if (!confirmed) throw new Error("以后台覆盖台账必须同时添加--accept-backend和--confirm");
  const timestamp = await chooseOutputTimestamp(root, text(options.timestamp) || undefined);
  const phoneByCanonical = groupBy(phones, (row) => row.canonical);
  const inventoryDuplicates = duplicateSummary(
    inventoryByProxy,
    (row) => `${row.sheetName}!${row.rowIndex + 1}`,
  );
  if (inventoryDuplicates.length) {
    throw new Error(`库存IP重复，停止写入：${JSON.stringify(inventoryDuplicates)}`);
  }

  const configuredSet = new Set(configuredBackend.map((row) => row.proxy));
  const routeChanges = [];
  const missingInventory = [];
  for (const route of selectedRoutes) {
    const backend = backendByRouter.get(route.router).get(route.name);
    const proxy = isRealProxy(backend.proxy) ? backend.proxy : "";
    const inventoryRecord = proxy ? inventoryByProxy.get(proxy)?.[0] : null;
    const region = proxy
      ? (inventoryRecord?.region || backend.region || (route.proxy === proxy ? route.region : "") || "待核验")
      : "";
    if (route.proxy !== proxy || route.region !== region) {
      routeChanges.push({
        router: route.router,
        name: route.name,
        before: { proxy: route.proxy, region: route.region },
        after: { proxy, region },
        statusPreserved: route.status,
      });
    }
    route.sheet.getRangeByIndexes(route.rowIndex, 1, 1, 2).values = [[proxy, region]];
    if (proxy && !inventoryRecord) {
      route.sheet.getRangeByIndexes(
        route.rowIndex,
        0,
        1,
        ROUTE_COLUMN_COUNT,
      ).format = RED_STYLE;
      const missing = {
        router: route.router,
        name: route.name,
        proxy,
        region,
        status: route.status,
      };
      missingInventory.push(missing);
      const shared = route.phones.join("、") || "无";
      const alertId = `STRUCT-R${route.router}-${route.name}-${safeIdPart(proxy)}`;
      for (const routePhone of route.phones) {
        for (const phone of phoneByCanonical.get(canonicalPhone(routePhone)) ?? []) {
          appendPhoneNote(phone, buildOperationNote({
            timestamp,
            operation: "后台同步库存缺失",
            phone: phone.phone,
            platform: "无",
            route: `软路由${route.router}-${route.name}`,
            proxy,
            ipAction: "结构红色待补库存或更换IP",
            shared,
            result: "待处理",
            alertId,
          }));
        }
      }
    }
  }

  const inventoryChanges = [];
  const oldRouteByProxy = groupBy(
    selectedRoutes.filter((row) => isRealProxy(row.proxy)),
    (row) => row.proxy,
  );
  for (const record of inventory) {
    const backendRecords = backendByProxy.get(record.proxy) ?? [];
    if (!backendRecords.length && !oldRouteByProxy.has(record.proxy)) continue;
    let nextStatus = record.status;
    let nextNote = record.note;
    let nextPort = record.port;
    let nextUsername = record.username;
    let nextPassword = record.password;
    let nextRegion = record.region;
    let nextPartition = record.partition;
    if (backendRecords.length) {
      const backend = backendRecords[0];
      nextStatus = "使用中";
      if (backend.port) nextPort = backend.port;
      if (backend.username) nextUsername = backend.username;
      if (backend.password) nextPassword = backend.password;
      if (!nextRegion && backend.region) {
        nextRegion = backend.region;
        nextPartition = regionPartition(backend.regionRaw || backend.region);
      }
    } else if (oldRouteByProxy.has(record.proxy) && !configuredSet.has(record.proxy)) {
      nextStatus = "待核验";
      const refs = oldRouteByProxy.get(record.proxy)
        .map((row) => `软路由${row.router}-${row.name}`)
        .join("、");
      const changedPhones = uniquePhonesFromRoutes(oldRouteByProxy.get(record.proxy));
      nextNote = appendOperationNote(nextNote, buildOperationNote({
        timestamp,
        operation: "后台同步更换IP",
        phone: changedPhones.join("、") || "无",
        platform: "无",
        route: refs,
        proxy: record.proxy,
        ipAction: "旧IP移出后台",
        shared: "无",
        result: "待核验",
      }));
    }
    if (backendRecords.length > 1) {
      const refs = backendRecords.map((row) => `软路由${row.router}-${row.id}`).join("、");
      const linkedRoutes = routesBefore.filter((row) => row.proxy === record.proxy);
      const linkedPhones = uniquePhonesFromRoutes(linkedRoutes);
      const alertId = `STRUCT-SHARED-${safeIdPart(record.proxy)}-${safeIdPart(refs)}`;
      nextNote = appendOperationNote(nextNote, buildOperationNote({
        timestamp,
        operation: "后台同步配置冲突",
        phone: linkedPhones.join("、") || "无",
        platform: "无",
        route: refs,
        proxy: record.proxy,
        ipAction: "保持使用中并核对共用关系",
        shared: linkedPhones.join("、") || "无",
        result: "待确认",
        alertId,
      }));
    }
    if (
      nextStatus !== record.status
      || nextNote !== record.note
      || nextPort !== record.port
      || nextUsername !== record.username
      || nextPassword !== record.password
      || nextRegion !== record.region
      || nextPartition !== record.partition
    ) {
      inventoryChanges.push({
        proxy: record.proxy,
        sheet: record.sheetName,
        statusBefore: record.status,
        statusAfter: nextStatus,
        noteBefore: record.note,
        noteAfter: nextNote,
        credentialsUpdated:
          nextPort !== record.port
          || nextUsername !== record.username
          || nextPassword !== record.password,
        regionBefore: record.region,
        regionAfter: nextRegion,
      });
    }
    record.sheet.getRangeByIndexes(record.rowIndex, 1, 1, 5).values = [[
      nextPort,
      nextUsername,
      nextPassword,
      nextRegion,
      nextPartition,
    ]];
    record.sheet.getRangeByIndexes(record.rowIndex, 7, 1, 2).values = [[
      nextStatus,
      nextNote,
    ]];
    if (nextNote !== record.note) {
      record.sheet.getRangeByIndexes(record.rowIndex, 8, 1, 1).format.wrapText = true;
      record.sheet.getRangeByIndexes(record.rowIndex, 0, 1, 9).format.autofitRows();
    }
  }

  const backendPendingCleared = [];
  return commitBundle({
    root,
    source,
    bundle,
    requestedTimestamp: timestamp,
    dryRun: Boolean(options["dry-run"]),
    operation: "sync-backend",
    changes: {
      backendPaths,
      comparedRouters: [...backendByRouter.keys()],
      ignoredBackendRows: backendInput.ignoredBackendRows,
      outOfScopeConfiguredNames: backendInput.outOfScopeConfiguredNames,
      routeChanges,
      inventoryChanges,
      missingInventory,
      duplicateBackend,
      backendPendingCleared,
      latencyZero: [...new Set(
        configuredBackend.filter((row) => row.latency === 0).map((row) => row.proxy),
      )].sort(),
      addedInventoryRows: 0,
    },
  });
}

async function extendExpiry(root, source, options) {
  const months = Number(requireOption(options, "months"));
  if (!Number.isInteger(months) || months === 0) {
    throw new Error("--months必须是非零整数");
  }
  const bundle = await loadBundle(source);
  validateWorkbookContract(bundle);
  const inventory = inventoryRecords(bundle.inventory);
  const invalid = inventory.filter((row) => {
    try {
      shiftExpiry(row.expiry, months);
      return false;
    } catch {
      return true;
    }
  });
  if (invalid.length) {
    throw new Error(`存在无法识别的到期日：${JSON.stringify(invalid.map(redactInventory))}`);
  }
  const changes = inventory.map((record) => {
    const next = shiftExpiry(record.expiry, months);
    record.sheet.getRangeByIndexes(record.rowIndex, 6, 1, 1).values = [[next]];
    return { proxy: record.proxy, before: record.expiry, after: next };
  });
  return commitBundle({
    root,
    source,
    bundle,
    requestedTimestamp: options.timestamp,
    dryRun: Boolean(options["dry-run"]),
    operation: "extend-expiry",
    changes: { months, count: changes.length, rows: changes },
  });
}

async function markRouteRow(root, source, options) {
  const router = requireSupportedRouter(requireOption(options, "router"));
  const name = requireOption(options, "name");
  const bundle = await loadBundle(source);
  validateWorkbookContract(bundle);
  const matches = routeRecords(bundle.routes)
    .filter((row) => row.router === router && row.name === name);
  if (matches.length !== 1) throw new Error(`找不到唯一目标：软路由${router}-${name}`);
  const row = matches[0];
  row.sheet.getRangeByIndexes(
    row.rowIndex,
    0,
    1,
    ROUTE_COLUMN_COUNT,
  ).format = RED_STYLE;
  return commitBundle({
    root,
    source,
    bundle,
    requestedTimestamp: options.timestamp,
    dryRun: Boolean(options["dry-run"]),
    operation: "mark-route-row",
    changes: {
      router,
      name,
      proxy: row.proxy,
      region: row.region,
      phones: row.phones,
      row: row.rowIndex + 1,
      style: RED_STYLE,
    },
  });
}

async function setBackendStatus(root, source, options) {
  const confirmed = options.confirm === true || text(options.confirm).toLowerCase() === "true";
  if (!confirmed) throw new Error("设置后台核验状态必须添加--confirm");
  const rawStatus = requireOption(options, "status").toLowerCase();
  const status = ["pending", "待核验", "未核验"].includes(rawStatus)
    ? "pending"
    : (["verified", "已核验", "已确认"].includes(rawStatus) ? "verified" : "");
  if (!status) throw new Error("--status必须为pending或verified");
  const requested = parsePhoneList(options.phones ?? options.phone);
  if (status === "pending") {
    throw new Error("蓝色待办只能由实际台账操作产生；不再手工设置pending");
  }
  if (requested.length !== 1) {
    throw new Error("旧版set-backend-status一次只兼容完成一个手机；请逐个使用complete-backend-task");
  }
  return completeBackendTask(root, source, {
    ...options,
    phone: requested[0].phone,
    confirm: true,
  });
}

async function addIpsToInventory(root, source, options) {
  const confirmed = options.confirm === true || text(options.confirm).toLowerCase() === "true";
  if (!confirmed) throw new Error("批量新增IP必须添加--confirm");
  const entries = await readInventoryEntries(options);
  const sheetName = text(options["inventory-sheet"]) || "小红书专用";
  if (!SHEETS.inventory.includes(sheetName)) {
    throw new Error("--inventory-sheet必须是小红书专用或抖音专用");
  }
  const bundle = await loadBundle(source);
  validateWorkbookContract(bundle);
  const index = buildLedgerIndex(bundle);
  const conflicts = entries.flatMap((entry) => {
    const inventoryMatches = index.inventoryByProxy.get(entry.proxy) ?? [];
    const routeMatches = index.routesByProxy.get(entry.proxy) ?? [];
    return inventoryMatches.length || routeMatches.length
      ? [{
        proxy: entry.proxy,
        inventoryRows: inventoryMatches.map((row) => `${row.sheetName}!${row.rowIndex + 1}`),
        routes: routeRefs(routeMatches),
      }]
      : [];
  });
  if (conflicts.length) {
    throw new Error(`IP已存在于库存或软路由台账，停止写入：${JSON.stringify(conflicts)}`);
  }
  const added = appendInventoryRows(bundle.inventory, sheetName, entries);
  return commitBundle({
    root,
    source,
    bundle,
    requestedTimestamp: options.timestamp,
    dryRun: Boolean(options["dry-run"]),
    operation: "add-ips-to-inventory",
    changes: {
      count: added.length,
      added,
      inventorySheet: sheetName,
      inventoryColor: "无",
      verificationTargets: [{ key: "inventory", sheetName }],
    },
  });
}

function validateStageInventoryEntry(entry, record) {
  if (record.sheetName !== "小红书专用") {
    throw new Error(`空Name只能配置小红书专用IP：${entry.proxy}`);
  }
  if (record.status !== "备用") {
    throw new Error(`待配置IP必须处于备用状态，${entry.proxy}当前为${record.status || "空"}`);
  }
  const mismatches = [
    ["端口", record.port, entry.port],
    ["用户名", record.username, entry.username],
    ["密码", record.password, entry.password],
  ].filter(([, current, incoming]) => text(current) !== text(incoming));
  if (mismatches.length) {
    throw new Error(
      `${entry.proxy}已在库存且资料不一致：`
      + mismatches.map(([field]) => field).join("、"),
    );
  }
}

async function stageIpsToEmptyNames(root, source, options) {
  const confirmed = options.confirm === true || text(options.confirm).toLowerCase() === "true";
  if (!confirmed) throw new Error("批量配置空Name必须添加--confirm");
  const entries = await readInventoryEntries(options);
  const bundle = await loadBundle(source);
  validateWorkbookContract(bundle);
  let index = buildLedgerIndex(bundle);
  const taskState = collectBackendTaskState(bundle, index);
  const requestedTargets = parseRouteTargets(options.targets);
  const availableTargets = index.routes
    .filter((route) =>
      !isRealProxy(route.proxy)
      && route.phones.length === 0
      && route.status !== "关闭"
      && !(taskState.byRoute.get(routeKey(route.router, route.name)) ?? []).length
    )
    .sort((left, right) =>
      left.router - right.router || nameNumber(left.name) - nameNumber(right.name)
    );
  const targets = requestedTargets.length
    ? requestedTargets.map(({ router, name }) => {
      const route = index.routesByKey.get(routeKey(router, name));
      if (
        !route
        || isRealProxy(route.proxy)
        || route.phones.length
        || route.status === "关闭"
        || (taskState.byRoute.get(routeKey(router, name)) ?? []).length
      ) {
        throw new Error(`目标不是可用空Name：软路由${router}-${name}`);
      }
      return route;
    })
    : availableTargets.slice(0, entries.length);
  if (targets.length !== entries.length) {
    throw new Error(`可用空Name不足：需要${entries.length}个，实际${targets.length}个`);
  }

  const yellowConfirmed = options["confirm-yellow"] === true
    || text(options["confirm-yellow"]).toLowerCase() === "true";
  const missingEntries = [];
  for (const entry of entries) {
    const routeConflicts = index.routesByProxy.get(entry.proxy) ?? [];
    if (routeConflicts.length) {
      throw new Error(`IP已被其他Name使用：${entry.proxy}（${routeRefs(routeConflicts).join("、")}）`);
    }
    const matches = index.inventoryByProxy.get(entry.proxy) ?? [];
    if (matches.length > 1) throw new Error(`库存IP重复：${entry.proxy}`);
    if (!matches.length) {
      missingEntries.push(entry);
      continue;
    }
    validateStageInventoryEntry(entry, matches[0]);
    const level = activeLevelForInventory(matches[0]);
    if (level === "红") throw new Error(`红色IP不能配置到空Name：${entry.proxy}`);
    if (level === "黄" && !yellowConfirmed) {
      throw new Error(`黄色IP需要添加--confirm-yellow：${entry.proxy}`);
    }
  }

  const addedInventory = appendInventoryRows(
    bundle.inventory,
    "小红书专用",
    missingEntries,
  );
  invalidateLedgerIndex(bundle);
  index = buildLedgerIndex(bundle);
  const timestamp = await chooseOutputTimestamp(root, text(options.timestamp) || undefined);
  const assignments = [];
  const backendInstructions = [];
  for (let offset = 0; offset < entries.length; offset += 1) {
    const entry = entries[offset];
    const target = index.routesByKey.get(
      routeKey(targets[offset].router, targets[offset].name),
    );
    const inventoryRecord = index.inventoryByProxy.get(entry.proxy)?.[0];
    if (!target || !inventoryRecord) throw new Error("批量配置预检后数据发生变化");
    target.sheet.getRangeByIndexes(target.rowIndex, 1, 1, 2).values = [[
      entry.proxy,
      inventoryRecord.region || "待核验",
    ]];
    const taskLine = buildBackendTaskLine({
      timestamp: compactTimestampLabel(timestamp),
      color: "蓝",
      state: "pending",
      subject: target.name,
      action: "配置IP",
      router: target.router,
      name: target.name,
      currentIp: isRealProxy(target.proxy) ? target.proxy : "",
      targetIp: entry.proxy,
      originalInventoryStatus: inventoryRecord.status,
    });
    appendRouteOperationNote(target, taskLine);
    const task = activeBackendTasks(taskLine, {
      router: target.router,
      name: target.name,
    })[0];
    if (!task) throw new Error(`无法建立Name配置待办：软路由${target.router}-${target.name}`);
    assignments.push({
      router: target.router,
      name: target.name,
      ip: entry.proxy,
      region: inventoryRecord.region || "待核验",
      inventorySheet: inventoryRecord.sheetName,
      inventoryStatus: inventoryRecord.status,
      routeColor: "蓝",
      pendingType: "待后台",
      taskLine,
    });
    backendInstructions.push(backendInstruction(task));
  }

  return commitBundle({
    root,
    source,
    bundle,
    requestedTimestamp: timestamp,
    dryRun: Boolean(options["dry-run"]),
    operation: "stage-ips-to-empty-names",
    changes: {
      count: assignments.length,
      assignments,
      addedInventory,
      addedInventoryRows: addedInventory.length,
      inventoryColor: "无",
      backendInstructions,
      verificationTargets: [
        ...new Set(assignments.map((row) => `软路由${row.router}`)),
      ].map((sheetName) => ({ key: "routes", sheetName })).concat(
        [...new Set(addedInventory.map((row) => row.sheet))]
          .map((sheetName) => ({ key: "inventory", sheetName })),
      ),
    },
  });
}

function computeAddAccountCandidates(bundle, requestedPhone) {
  const routes = routeRecords(bundle.routes);
  const inventory = inventoryRecords(bundle.inventory);
  const phones = phoneRecords(bundle.phones);
  const canonical = canonicalPhone(requestedPhone);
  const phoneRows = phones.filter((row) => row.canonical === canonical);
  if (phoneRows.length > 1) {
    throw new Error(`手机账号表编号重复：${requestedPhone}`);
  }
  const businessSheet = businessSheetForPhone(requestedPhone, phoneRows[0]);
  if (!isXhsBusinessSheet(businessSheet)) {
    throw new Error(`本次加号规则仅适用于家居和小红书调查：${requestedPhone}`);
  }

  const inventoryByProxy = groupBy(inventory, (row) => row.proxy);
  const routeByProxy = groupBy(
    routes.filter((row) => isRealProxy(row.proxy)),
    (row) => row.proxy,
  );
  const duplicateProxies = routeDuplicateProxySet(routes);
  const businessMap = phoneBusinessMap(phones);
  const candidates = [];
  const excluded = [];
  const grandfathered = [];

  for (const route of routes) {
    const counts = routeBusinessCounts(route, businessMap);
    if (counts.xhs >= 3) {
      grandfathered.push({
        router: route.router,
        name: route.name,
        ip: route.proxy,
        currentXhsAccounts: counts.xhs,
        phones: route.phones,
      });
    }
    const reasons = [];
    if (!isRealProxy(route.proxy)) reasons.push("Name没有IP");
    if (route.status === "关闭") reasons.push("Name已关闭");
    if (duplicateProxies.has(route.proxy)) reasons.push("IP配置到多个Name");
    if (counts.douyin > 0) reasons.push("混有抖音调查手机");
    if (counts.xhs >= 2) reasons.push(counts.xhs >= 3 ? "历史3号配置" : "已满2号");
    const inventoryRows = inventoryByProxy.get(route.proxy) ?? [];
    if (isRealProxy(route.proxy) && inventoryRows.length !== 1) reasons.push("库存记录不唯一或缺失");
    const inventoryRecord = inventoryRows[0];
    if (inventoryRecord && inventoryRecord.sheetName !== "小红书专用") {
      reasons.push("不是小红书专用IP");
    }
    if (inventoryRecord && inventoryRecord.status !== "使用中") {
      reasons.push(`库存状态为${inventoryRecord.status || "空白"}`);
    }
    const level = inventoryRecord ? activeLevelForInventory(inventoryRecord) : "";
    if (level === "红") reasons.push("红色待换");

    if (reasons.length) {
      excluded.push({
        router: route.router,
        name: route.name,
        ip: route.proxy,
        currentXhsAccounts: counts.xhs,
        reasons,
      });
      continue;
    }
    const countInfo = latestIpCount(cellText(inventoryRecord, 8), counts.xhs);
    candidates.push({
      priority: level === "黄" ? 2 : counts.xhs,
      category: level === "黄" ? "黄色可用" : (counts.xhs === 0 ? "正常0号" : "正常1号"),
      router: route.router,
      name: route.name,
      ip: route.proxy,
      region: inventoryRecord.region,
      partition: inventoryRecord.partition,
      currentXhsAccounts: counts.xhs,
      cumulativeUses: countInfo.count,
      historicalPending: countInfo.historicalPending,
      inventoryStatus: inventoryRecord.status,
      alertLevel: level || "正常",
      phones: route.phones,
    });
  }

  candidates.sort((a, b) =>
    a.priority - b.priority
    || a.router - b.router
    || nameNumber(a.name) - nameNumber(b.name),
  );

  const spareIps = inventory
    .filter((record) =>
      record.sheetName === "小红书专用"
      && record.status === "备用"
      && !(routeByProxy.get(record.proxy)?.length)
      && activeLevelForInventory(record) !== "红",
    )
    .map((record) => ({
      ip: record.proxy,
      region: record.region,
      partition: record.partition,
      status: record.status,
      cumulativeUses: latestIpCount(cellText(record, 8), 0).count,
    }));
  const emptyNames = routes
    .filter((route) =>
      !isRealProxy(route.proxy)
      && route.status !== "关闭"
      && route.phones.length === 0,
    )
    .map((route) => ({ router: route.router, name: route.name, status: route.status }));

  return {
    phone: requestedPhone,
    businessSheet,
    phoneRecord: phoneRows[0] ?? null,
    candidates,
    requiresBackend: { spareIps, emptyNames },
    grandfathered,
    excluded,
  };
}

async function recommendAddAccount(root, source, options) {
  const requestedPhone = requireOption(options, "phone");
  const bundle = await loadBundle(source, { captureRouteBaseline: false });
  validateWorkbookContract(bundle);
  const canonical = canonicalPhone(requestedPhone);
  const bindings = routeRecords(bundle.routes)
    .filter((row) => row.phones.some((phone) => canonicalPhone(phone) === canonical));
  const result = computeAddAccountCandidates(bundle, requestedPhone);
  const blankRow = result.phoneRecord
    ? null
    : findBlankPhoneRow(bundle.phones, result.businessSheet);
  return {
    ok: true,
    operation: "recommend-add-account",
    sourceVersion: source.timestamp,
    phone: requestedPhone,
    businessSheet: result.businessSheet,
    alreadyBound: bindings.map((row) => ({
      router: row.router,
      name: row.name,
      ip: row.proxy,
    })),
    phoneRowAction: result.phoneRecord
      ? "复用现有手机行"
      : (
        blankRow
          ? `复用${result.businessSheet}空白行${blankRow.rowIndex + 1}`
          : `确认加号时自动为${result.businessSheet}补足空白格式行`
      ),
    candidates: bindings.length ? [] : result.candidates,
    requiresBackend: result.requiresBackend,
    grandfathered: result.grandfathered,
    excludedCount: result.excluded.length,
  };
}

async function addAccount(root, source, options) {
  const requestedPhone = requireOption(options, "phone");
  const confirmed = options.confirm === true || text(options.confirm).toLowerCase() === "true";
  if (!confirmed) throw new Error("加号前必须确认候选IP和Name，并添加--confirm");
  const router = requireSupportedRouter(requireOption(options, "router"));
  const name = requireOption(options, "name");
  const ip = requireOption(options, "ip");
  const bundle = await loadBundle(source);
  validateWorkbookContract(bundle);
  const index = buildLedgerIndex(bundle);
  const canonical = canonicalPhone(requestedPhone);
  const existingBindings = index.routes
    .filter((row) => row.phones.some((phone) => canonicalPhone(phone) === canonical));
  if (existingBindings.length > 1) {
    throw new Error(`手机已重复绑定多个Name：${JSON.stringify(existingBindings.map((row) => ({
      router: row.router,
      name: row.name,
      ip: row.proxy,
    })))}`);
  }
  if (existingBindings.length === 1) {
    return {
      ok: true,
      operation: "add-account",
      sourceVersion: source.timestamp,
      noChange: true,
      reason: "手机已经绑定，累计次数不增加，也不生成新版本",
      phone: requestedPhone,
      existing: {
        router: existingBindings[0].router,
        name: existingBindings[0].name,
        ip: existingBindings[0].proxy,
      },
    };
  }

  const recommendation = computeAddAccountCandidates(bundle, requestedPhone);
  let candidate = recommendation.candidates.find((row) =>
    row.router === router && row.name === name && row.ip === ip,
  );
  const target = index.routesByKey.get(routeKey(router, name));
  const inventoryMatches = index.inventoryByProxy.get(ip) ?? [];
  let stagedBackend = false;
  if (!candidate) {
    if (!target) throw new Error(`找不到唯一目标：软路由${router}-${name}`);
    if (isRealProxy(target.proxy) || target.phones.length) {
      throw new Error(`所选IP和Name不在可用候选中：软路由${router}-${name}-${ip}`);
    }
    if (target.status === "关闭") throw new Error(`目标Name已关闭：软路由${router}-${name}`);
    if (inventoryMatches.length !== 1) {
      throw new Error(`目标IP在库存中应有唯一记录，实际${inventoryMatches.length}条：${ip}`);
    }
    const spare = inventoryMatches[0];
    if (spare.sheetName !== "小红书专用" || spare.status !== "备用") {
      throw new Error(`空Name只能预登记“小红书专用”的备用IP：${ip}`);
    }
    const conflicts = index.routes.filter((row) => isRealProxy(row.proxy) && row.proxy === ip);
    if (conflicts.length) throw new Error(`备用IP已经被其他Name使用：${ip}`);
    const level = activeLevelForInventory(spare);
    if (level === "红") throw new Error(`红色IP不能用于加号：${ip}`);
    candidate = {
      router,
      name,
      ip,
      alertLevel: level || "正常",
      currentXhsAccounts: 0,
      category: "备用IP＋空Name（台账先行）",
    };
    stagedBackend = true;
  }
  if (!candidate) {
    throw new Error(`所选IP和Name不在可用候选中：软路由${router}-${name}-${ip}`);
  }
  if (candidate.alertLevel === "黄") {
    const yellowConfirmed = options["confirm-yellow"] === true
      || text(options["confirm-yellow"]).toLowerCase() === "true";
    if (!yellowConfirmed) throw new Error("黄色IP只能在明确确认后使用，请添加--confirm-yellow");
  }

  if (!target || inventoryMatches.length !== 1) {
    throw new Error("候选位置在写入前发生变化，请重新运行recommend-add-account");
  }
  const inventoryRecord = inventoryMatches[0];
  const phones = index.phones;
  const phoneRows = phones.filter((row) => row.canonical === canonical);
  if (phoneRows.length > 1) throw new Error(`手机账号表编号重复：${requestedPhone}`);
  let phoneRow = phoneRows[0] ?? null;
  let phoneCapacityChanges = [];
  if (!phoneRow) {
    const businessSheet = businessSheetForPhone(requestedPhone);
    phoneRow = findBlankPhoneRow(bundle.phones, businessSheet);
    if (!phoneRow) {
      phoneCapacityChanges = ensurePhoneCapacity(bundle.phones);
      phoneRow = findBlankPhoneRow(bundle.phones, businessSheet);
    }
    if (!phoneRow) {
      throw new Error(`${businessSheet}自动补充空白格式行失败`);
    }
  }

  const timestamp = await chooseOutputTimestamp(root, text(options.timestamp) || undefined);
  const currentBefore = proxyXhsCount(index.routes, ip, index.businessMap);
  const countInfo = ensureIpCountSeed(inventoryRecord, timestamp, currentBefore);
  const originalIp = target.proxy;
  const originalRegion = target.region;
  const originalInventoryStatus = inventoryRecord.status;
  if (stagedBackend) {
    target.sheet.getRangeByIndexes(target.rowIndex, 1, 1, 2).values = [[
      ip,
      inventoryRecord.region || "待核验",
    ]];
  }
  const routeColumn = addPhoneToRoute(target, requestedPhone);
  if (!phoneRows[0]) {
    const phoneWidth = phoneRow.columns?.note !== undefined
      ? phoneRow.columns.note + 1
      : (phoneRow.legacySchema ? LEGACY_PHONE_HEADERS.length : PHONE_COLUMN_COUNT);
    phoneRow.sheet.getRangeByIndexes(phoneRow.rowIndex, 0, 1, phoneWidth)
      .clear({ applyTo: "contents" });
    phoneRow.sheet.getRangeByIndexes(phoneRow.rowIndex, 0, 1, 1).values = [[requestedPhone]];
  }
  const currentAfter = currentBefore + 1;
  const taskLine = buildBackendTaskLine({
    timestamp: compactTimestampLabel(timestamp),
    color: "蓝",
    state: "pending",
    subject: requestedPhone,
    action: "加号",
    router,
    name,
    phone: requestedPhone,
    currentIp: originalIp,
    targetIp: ip,
    originalInventoryStatus,
  });
  appendRouteOperationNote(target, taskLine);
  appendPhoneNote(phoneRow, taskLine);
  const task = activeBackendTasks(taskLine, { router, name })[0];
  const instruction = backendInstruction(task);
  const business = businessSheetForPhone(requestedPhone, phoneRows[0]);

  return commitBundle({
    root,
    source,
    bundle,
    requestedTimestamp: timestamp,
    dryRun: Boolean(options["dry-run"]),
    operation: "add-account",
    changes: {
      phone: requestedPhone,
      business: businessSheetForPhone(requestedPhone, phoneRows[0]),
      router,
      name,
      ip,
      region: inventoryRecord.region,
      originalIp,
      originalRegion,
      stagedBackend,
      routePhoneColumn: routeColumn + 1,
      phoneRow: phoneRow.rowIndex + 1,
      phoneRowReused: !phoneRows[0],
      backendPending: true,
      phoneCapacityChanges,
      inventorySheet: inventoryRecord.sheetName,
      currentBefore,
      currentAfter,
      cumulativeBefore: countInfo.count,
      cumulativeAfter: countInfo.count,
      cumulativePendingIncrement: 1,
      historicalPending: countInfo.historicalPending,
      countSeedNoteAdded: countInfo.noteAdded,
      inventoryNoteAdded: "",
      routeTaskNoteAdded: taskLine,
      phoneTaskNoteAdded: taskLine,
      backendInstructions: [instruction],
      verificationTargets: [
        { key: "routes", sheetName: `软路由${router}` },
        { key: "inventory", sheetName: inventoryRecord.sheetName },
        { key: "phones", sheetName: business },
      ],
    },
  });
}

function normalizeOffboardReason(value) {
  const reason = text(value).toLowerCase();
  if (["封禁", "ban", "banned"].includes(reason)) return "封禁";
  if (["掉线", "logout", "offline"].includes(reason)) return "掉线";
  return "";
}

async function offboardAccount(root, source, options, forcedReason = "") {
  const requestedPhone = requireOption(options, "phone");
  const reason = normalizeOffboardReason(forcedReason || requireOption(options, "reason"));
  if (!reason) throw new Error("--reason必须为封禁或掉线");
  const bundle = await loadBundle(source);
  validateWorkbookContract(bundle);
  const canonical = canonicalPhone(requestedPhone);
  const phones = phoneRecords(bundle.phones);
  const phoneRows = phones.filter((row) => row.canonical === canonical);
  if (phoneRows.length > 1) throw new Error(`手机账号表编号重复：${requestedPhone}`);
  let bindings = routeRecords(bundle.routes)
    .filter((row) => row.phones.some((phone) => canonicalPhone(phone) === canonical));
  if (options.router) {
    const requestedRouter = requireSupportedRouter(options.router);
    bindings = bindings.filter((row) => row.router === requestedRouter);
  }
  if (options.name) bindings = bindings.filter((row) => row.name === text(options.name));
  if (bindings.length !== 1) {
    throw new Error(`手机绑定不唯一，请指定--router和--name：${JSON.stringify(
      bindings.map((row) => ({
        router: row.router,
        name: row.name,
        ip: row.proxy,
        phones: row.phones,
      })),
    )}`);
  }
  const binding = bindings[0];
  if (!isRealProxy(binding.proxy)) throw new Error("目标Name没有有效IP");
  const inventory = inventoryRecords(bundle.inventory);
  const inventoryMatches = inventory.filter((row) => row.proxy === binding.proxy);
  if (inventoryMatches.length !== 1) {
    throw new Error(`当前IP在库存中应有唯一记录，实际${inventoryMatches.length}条：${binding.proxy}`);
  }
  const inventoryRecord = inventoryMatches[0];
  const timestamp = await chooseOutputTimestamp(root, text(options.timestamp) || undefined);
  const routesBefore = routeRecords(bundle.routes);
  const businessMap = phoneBusinessMap(phones);
  const currentBefore = proxyXhsCount(routesBefore, binding.proxy, businessMap);
  const countInfo = ensureIpCountSeed(inventoryRecord, timestamp, currentBefore);
  const routeColumn = removePhoneFromRoute(binding, requestedPhone);
  if (phoneRows[0]) {
    const phoneRange = phoneRows[0].sheet.getRangeByIndexes(
      phoneRows[0].rowIndex,
      0,
      1,
      phoneRows[0].legacySchema ? LEGACY_PHONE_HEADERS.length : PHONE_COLUMN_COUNT,
    );
    phoneRange.clear({ applyTo: "contents" });
    applyManagedStyle(phoneRange, "", PHONE_BASE_STYLE, false);
  }
  inventoryRecord.sheet.getRangeByIndexes(inventoryRecord.rowIndex, 7, 1, 1)
    .values = [["使用中"]];

  const level = reason === "封禁" ? "红" : "黄";
  const note = compactLedgerNote(
    timestamp,
    `${requestedPhone}${reason}下号`,
    countInfo.count,
    level === "红" ? "红待换" : "黄可用",
  );
  appendInventoryNote(inventoryRecord, note);
  const routesAfter = routeRecords(bundle.routes);
  const remainingBinding = routesAfter.find((row) =>
    row.router === binding.router && row.name === binding.name
  );
  const remainingPhones = remainingBinding?.phones ?? [];
  const routeOffboardNote = [
    compactTimestampLabel(timestamp),
    `${requestedPhone}${reason}下号`,
    `IP ${binding.proxy}`,
    `剩余${remainingPhones.join("、") || "无"}`,
  ].join("｜");
  const routeOffboardNoteChange = appendRouteOffboardNote(binding, routeOffboardNote);
  const backendTaskLine = buildBackendTaskLine({
    timestamp: compactTimestampLabel(timestamp),
    color: level,
    state: "pending",
    subject: binding.name,
    action: level === "红" ? "换IP" : "观察IP",
    router: binding.router,
    name: binding.name,
    phone: requestedPhone,
    currentIp: binding.proxy,
    targetIp: binding.proxy,
  });
  appendRouteOperationNote(binding, backendTaskLine);
  const backendTask = activeBackendTasks(backendTaskLine, {
    router: binding.router,
    name: binding.name,
  })[0];
  const finalAlertLevel = activeLevelForInventory(inventoryRecord) || level;

  return commitBundle({
    root,
    source,
    bundle,
    requestedTimestamp: timestamp,
    dryRun: Boolean(options["dry-run"]),
    operation: forcedReason === "封禁"
      ? "ban-account"
      : (forcedReason === "掉线" ? "logout-account" : "offboard-account"),
    changes: {
      phone: requestedPhone,
      business: businessSheetForPhone(requestedPhone, phoneRows[0]),
      reason,
      level,
      finalAlertLevel,
      router: binding.router,
      name: binding.name,
      ip: binding.proxy,
      inventorySheet: inventoryRecord.sheetName,
      region: inventoryRecord.region,
      routePhoneColumnCleared: routeColumn + 1,
      phoneRowCleared: phoneRows[0] ? phoneRows[0].rowIndex + 1 : null,
      currentBefore,
      currentAfter: Math.max(0, currentBefore - (
        isXhsBusinessSheet(phoneBusiness(requestedPhone, businessMap)) ? 1 : 0
      )),
      cumulativeUses: countInfo.count,
      historicalPending: countInfo.historicalPending,
      countSeedNoteAdded: countInfo.noteAdded,
      inventoryNoteAdded: note,
      routeOffboardNoteAdded: routeOffboardNote,
      routeOffboardNoteChanged: routeOffboardNoteChange.added,
      routeTaskNoteAdded: backendTaskLine,
      remainingPhones,
      backendInstructions: [backendInstruction(backendTask)],
      verificationTargets: [
        { key: "routes", sheetName: `软路由${binding.router}` },
        { key: "inventory", sheetName: inventoryRecord.sheetName },
        {
          key: "phones",
          sheetName: businessSheetForPhone(requestedPhone, phoneRows[0]),
        },
      ],
    },
  });
}

async function setIpCount(root, source, options) {
  const proxy = requireOption(options, "ip");
  const count = Number(requireOption(options, "count"));
  const confirmed = options.confirm === true || text(options.confirm).toLowerCase() === "true";
  if (!confirmed) throw new Error("核准IP上号次数必须添加--confirm");
  if (!Number.isInteger(count) || count < 0) throw new Error("--count必须是非负整数");
  const bundle = await loadBundle(source);
  validateWorkbookContract(bundle);
  const matches = inventoryRecords(bundle.inventory).filter((row) => row.proxy === proxy);
  if (matches.length !== 1) {
    throw new Error(`目标IP在库存中应有唯一记录，实际${matches.length}条：${proxy}`);
  }
  const record = matches[0];
  const timestamp = await chooseOutputTimestamp(root, text(options.timestamp) || undefined);
  const routes = routeRecords(bundle.routes);
  const businessMap = phoneBusinessMap(phoneRecords(bundle.phones));
  const currentCount = proxyXhsCount(routes, proxy, businessMap);
  if (count < currentCount) {
    throw new Error(`核准次数不能小于当前在用小红书号数${currentCount}`);
  }
  const before = latestIpCount(cellText(record, 8), currentCount);
  const note = compactLedgerNote(timestamp, "次数核准", count, "已核准");
  appendInventoryNote(record, note);
  const inventoryCleanup = compactInventoryRecordState(record, currentCount);
  return commitBundle({
    root,
    source,
    bundle,
    requestedTimestamp: timestamp,
    dryRun: Boolean(options["dry-run"]),
    operation: "set-ip-count",
    changes: {
      ip: proxy,
      countBefore: before.count,
      countAfter: count,
      currentXhsAccounts: currentCount,
      historicalPendingBefore: before.historicalPending,
      historicalPendingAfter: false,
      inventoryNoteAdded: note,
      inventoryHistoryRemoved: inventoryCleanup.removed,
    },
  });
}

async function banAccount(root, source, options) {
  return offboardAccount(root, source, options, "封禁");
}

async function logoutAccount(root, source, options) {
  return offboardAccount(root, source, options, "掉线");
}

async function replaceIp(root, source, options) {
  const router = requireSupportedRouter(requireOption(options, "router"));
  const name = requireOption(options, "name");
  const newIp = requireOption(options, "new-ip");
  const bundle = await loadBundle(source);
  validateWorkbookContract(bundle);
  const index = buildLedgerIndex(bundle);
  const target = index.routesByKey.get(routeKey(router, name));
  if (!target) throw new Error(`找不到唯一目标：软路由${router}-${name}`);
  if (target.proxy === newIp) throw new Error(`新IP与当前IP相同：${newIp}`);
  if (target.phones.length > 1 && !options["confirm-group"]) {
    throw new Error(`同一Name有多部手机，确认整组更换后添加--confirm-group：${JSON.stringify(target.phones)}`);
  }
  const taskState = collectBackendTaskState(bundle, index);
  const routeTasks = taskState.byRoute.get(routeKey(router, name)) ?? [];
  if (routeTasks.some((task) => task.color === "蓝")) {
    throw new Error("目标Name仍有蓝色加号待后台任务，请先完成或取消加号");
  }
  const conflicts = index.routes.filter((row) =>
    row.proxy === newIp && !(row.router === router && row.name === name),
  );
  if (conflicts.length) {
    throw new Error(`新IP已被其他Name使用：${JSON.stringify(
      conflicts.map((row) => ({
        router: row.router,
        name: row.name,
        phones: row.phones,
      })),
    )}`);
  }
  const newRecords = index.inventoryByProxy.get(newIp) ?? [];
  if (newRecords.length !== 1) {
    throw new Error(`新IP在库存中应有唯一记录，实际${newRecords.length}条；缺失时先确认资料并入库：${newIp}`);
  }
  const newRecord = newRecords[0];
  const newLevel = activeLevelForInventory(newRecord);
  if (newLevel === "红") throw new Error(`新IP处于红色待换状态：${newIp}`);
  if (newLevel === "黄") {
    const yellowConfirmed = options["confirm-yellow"] === true
      || text(options["confirm-yellow"]).toLowerCase() === "true";
    if (!yellowConfirmed) throw new Error("黄色IP只能在明确确认后使用，请添加--confirm-yellow");
  }
  const oldRecords = index.inventoryByProxy.get(target.proxy) ?? [];
  if (isRealProxy(target.proxy) && oldRecords.length > 1) {
    throw new Error(`旧IP在库存中存在重复记录，实际${oldRecords.length}条：${target.proxy}`);
  }
  const alertId = text(options["alert-id"]) || "无";
  if (alertId !== "无") {
    const activeMatches = oldRecords.flatMap((record) =>
      activeAlertsInNote(cellText(record, 8)).filter((alert) => alert.alertId === alertId),
    );
    if (activeMatches.length !== 1) {
      throw new Error(`--alert-id必须是旧IP唯一的待处理警示，实际${activeMatches.length}条：${alertId}`);
    }
  }
  const timestamp = await chooseOutputTimestamp(root, text(options.timestamp) || undefined);
  const movingXhsCount = routeBusinessCounts(target, index.businessMap).xhs;
  const oldCurrentCount = isRealProxy(target.proxy)
    ? proxyXhsCount(index.routes, target.proxy, index.businessMap)
    : 0;
  const newCurrentBefore = proxyXhsCount(index.routes, newIp, index.businessMap);
  const newCountInfo = ensureIpCountSeed(newRecord, timestamp, newCurrentBefore);
  const taskLevel = routeTasks.find((task) => ["红", "黄"].includes(task.color))?.color;
  const oldRecord = oldRecords[0] ?? null;
  const level = normalizeAlertLevel(options.level)
    || taskLevel
    || (oldRecord ? activeLevelForInventory(oldRecord) : "")
    || "黄";
  let oldCountInfo = null;
  let oldPendingNote = "";
  if (oldRecord) {
    oldCountInfo = ensureIpCountSeed(oldRecord, timestamp, oldCurrentCount);
    if (activeLevelForInventory(oldRecord) !== level) {
      oldPendingNote = compactLedgerNote(
        timestamp,
        `${name}换IP预登记`,
        oldCountInfo.count,
        level === "红" ? "红待换" : "黄可用",
      );
      appendInventoryNote(oldRecord, oldPendingNote);
    }
  }
  const oldIp = target.proxy;
  const oldRegion = target.region;
  target.sheet.getRangeByIndexes(target.rowIndex, 1, 1, 2).values = [[
    newIp,
    newRecord.region || "待核验",
  ]];
  const taskLine = buildBackendTaskLine({
    timestamp: compactTimestampLabel(timestamp),
    color: level,
    state: "pending",
    subject: name,
    action: "换IP",
    router,
    name,
    currentIp: oldIp,
    targetIp: newIp,
    originalInventoryStatus: newRecord.status,
  });
  appendRouteOperationNote(target, taskLine);
  const task = activeBackendTasks(taskLine, { router, name })[0];

  return commitBundle({
    root,
    source,
    bundle,
    requestedTimestamp: timestamp,
    dryRun: Boolean(options["dry-run"]),
    operation: "replace-ip",
    changes: {
      router,
      name,
      phones: target.phones,
      level,
      oldIp,
      oldRegion,
      newIp,
      newRegion: newRecord.region,
      newIpStatusBefore: newRecord.status,
      newIpStatusAfter: newRecord.status,
      oldIpChange: oldRecord ? {
        proxy: oldRecord.proxy,
        statusBefore: oldRecord.status,
        statusAfter: oldRecord.status,
        noteAdded: oldPendingNote,
        cumulativeUses: oldCountInfo.count,
        countSeedNoteAdded: oldCountInfo.noteAdded,
        otherUsers: [],
      } : null,
      alertId,
      newIpNoteAdded: "",
      newIpCountSeedNoteAdded: newCountInfo.noteAdded,
      movingXhsCount,
      newIpCumulativeBefore: newCountInfo.count,
      newIpCumulativeAfter: newCountInfo.count,
      cumulativePendingIncrement: movingXhsCount,
      routeTaskNoteAdded: taskLine,
      backendInstructions: [backendInstruction(task)],
      verificationTargets: [
        { key: "routes", sheetName: `软路由${router}` },
        ...(oldRecord ? [{ key: "inventory", sheetName: oldRecord.sheetName }] : []),
        { key: "inventory", sheetName: newRecord.sheetName },
      ],
    },
  });
}

function selectBackendTask(taskState, options) {
  const requestedPhone = text(options.phone);
  const requestedRouter = options.router ? requireSupportedRouter(options.router) : null;
  const requestedName = text(options.name);
  const requestedLevel = normalizeAlertLevel(options.level)
    || (text(options.level) === "蓝" ? "蓝" : "");
  let matches = taskState.active.filter((task) => task.taskType !== "ledger-change");
  if (requestedPhone) {
    const canonical = canonicalPhone(requestedPhone);
    matches = matches.filter((task) =>
      task.color === "蓝" && canonicalPhone(task.phone) === canonical
    );
  } else if (requestedRouter && requestedName) {
    matches = matches.filter((task) =>
      task.router === requestedRouter && task.name === requestedName
    );
    if (requestedLevel) matches = matches.filter((task) => task.color === requestedLevel);
  } else {
    throw new Error("必须提供--phone，或同时提供--router和--name");
  }
  if (matches.length > 1) {
    throw new Error(`找到多个后台待办，请补充--level：${JSON.stringify(
      matches.map((task) => ({
        color: task.color,
        phone: task.phone,
        router: task.router,
        name: task.name,
        currentIp: task.currentIp,
        targetIp: task.targetIp,
      })),
    )}`);
  }
  return matches[0] ?? null;
}

async function completeBackendTask(root, source, options) {
  const confirmed = options.confirm === true || text(options.confirm).toLowerCase() === "true";
  if (!confirmed) throw new Error("完成后台待办必须由用户明确回告，并添加--confirm");
  const bundle = await loadBundle(source);
  validateWorkbookContract(bundle);
  const index = buildLedgerIndex(bundle);
  const taskState = collectBackendTaskState(bundle, index);
  const task = selectBackendTask(taskState, options);
  if (!task) {
    return {
      ok: true,
      operation: "complete-backend-task",
      sourceVersion: source.timestamp,
      noChange: true,
      reason: "没有找到对应的未完成后台待办",
    };
  }
  const route = index.routesByKey.get(routeKey(task.router, task.name));
  if (!route) throw new Error(`找不到待办对应Name：软路由${task.router}-${task.name}`);
  const timestamp = await chooseOutputTimestamp(root, text(options.timestamp) || undefined);
  const inventorySummary = [];
  const inventoryRecordsToCompact = new Set();
  const verificationTargets = [
    { key: "routes", sheetName: `软路由${task.router}` },
  ];
  let phoneRecord = null;

  if (task.color === "蓝") {
    if (task.phone) {
      const canonical = canonicalPhone(task.phone);
      const phoneMatches = index.phonesByCanonical.get(canonical) ?? [];
      if (phoneMatches.length !== 1) {
        throw new Error(`蓝色待办手机在账号表中应有唯一记录，实际${phoneMatches.length}条：${task.phone}`);
      }
      if (!route.phones.some((phone) => canonicalPhone(phone) === canonical)) {
        throw new Error(`蓝色待办手机已不在目标Name：${task.phone}`);
      }
      const inventoryMatches = index.inventoryByProxy.get(task.targetIp || route.proxy) ?? [];
      if (inventoryMatches.length !== 1) {
        throw new Error(`蓝色待办IP在库存中应有唯一记录，实际${inventoryMatches.length}条`);
      }
      const inventoryRecord = inventoryMatches[0];
      inventoryRecordsToCompact.add(inventoryRecord);
      const currentCount = proxyXhsCount(index.routes, inventoryRecord.proxy, index.businessMap);
      const countInfo = latestIpCount(cellText(inventoryRecord, 8), Math.max(0, currentCount - 1));
      const nextCount = countInfo.count + 1;
      const note = compactLedgerNote(
        timestamp,
        `${task.phone}加号`,
        nextCount,
        `当前${currentCount}号`,
      );
      appendInventoryNote(inventoryRecord, note);
      inventoryRecord.sheet.getRangeByIndexes(inventoryRecord.rowIndex, 7, 1, 1)
        .values = [["使用中"]];
      inventorySummary.push(
        `${inventoryRecord.proxy}累计${countInfo.count}次→${nextCount}次，状态为使用中`,
      );
      verificationTargets.push(
        { key: "inventory", sheetName: inventoryRecord.sheetName },
        { key: "phones", sheetName: phoneMatches[0].sheetName },
      );
      phoneRecord = phoneMatches[0];
    } else {
      if (task.taskType !== "route-config") {
        throw new Error("该蓝色待办不是后台配置任务，请使用confirm-route-change");
      }
      if (route.proxy !== task.targetIp) {
        throw new Error(`台账目标IP与待办不一致：台账${route.proxy}，待办${task.targetIp}`);
      }
      const inventoryMatches = index.inventoryByProxy.get(task.targetIp || route.proxy) ?? [];
      if (inventoryMatches.length !== 1) {
        throw new Error(`Name配置待办IP在库存中应有唯一记录，实际${inventoryMatches.length}条`);
      }
      const inventoryRecord = inventoryMatches[0];
      inventoryRecordsToCompact.add(inventoryRecord);
      const statusBefore = inventoryRecord.status;
      inventoryRecord.sheet.getRangeByIndexes(inventoryRecord.rowIndex, 7, 1, 1)
        .values = [["使用中"]];
      appendInventoryNote(
        inventoryRecord,
        `${compactTimestampLabel(timestamp)}｜${task.name}配置IP｜后台已完成`,
      );
      inventorySummary.push(
        `${inventoryRecord.proxy}状态${statusBefore || "空"}→使用中，上号次数不增加`,
      );
      verificationTargets.push(
        { key: "inventory", sheetName: inventoryRecord.sheetName },
      );
    }
  } else {
    const keepYellow = task.color === "黄"
      && (options["keep-ip"] === true || text(options["keep-ip"]).toLowerCase() === "true");
    const isMove = isRealProxy(task.targetIp) && task.targetIp !== task.currentIp;
    if (task.color === "红" && !isMove) {
      throw new Error("红色待办还没有登记目标新IP，请先执行replace-ip");
    }
    if (task.color === "黄" && !isMove && !keepYellow) {
      throw new Error("黄色待办保留原IP时必须添加--keep-ip；换IP时先执行replace-ip");
    }
    if (isMove && route.proxy !== task.targetIp) {
      throw new Error(`台账目标IP与待办不一致：台账${route.proxy}，待办${task.targetIp}`);
    }
    const oldRecords = index.inventoryByProxy.get(task.currentIp) ?? [];
    const newRecords = index.inventoryByProxy.get(task.targetIp || task.currentIp) ?? [];
    if (oldRecords.length !== 1 || newRecords.length !== 1) {
      throw new Error("后台待办涉及的新旧IP必须在库存中各有唯一记录");
    }
    const oldRecord = oldRecords[0];
    const newRecord = newRecords[0];
    inventoryRecordsToCompact.add(oldRecord);
    inventoryRecordsToCompact.add(newRecord);
    if (isMove) {
      const movingCount = routeBusinessCounts(route, index.businessMap).xhs;
      const newCurrent = proxyXhsCount(index.routes, newRecord.proxy, index.businessMap);
      const newCountInfo = latestIpCount(
        cellText(newRecord, 8),
        Math.max(0, newCurrent - movingCount),
      );
      const nextCount = newCountInfo.count + movingCount;
      const newNote = compactLedgerNote(
        timestamp,
        `${task.name}接入`,
        nextCount,
        `当前${newCurrent}号`,
      );
      appendInventoryNote(newRecord, newNote);
      newRecord.sheet.getRangeByIndexes(newRecord.rowIndex, 7, 1, 1)
        .values = [["使用中"]];
      const otherUsers = index.routes.filter((row) =>
        row.proxy === task.currentIp
        && !(row.router === task.router && row.name === task.name)
      );
      const oldCountInfo = latestIpCount(
        cellText(oldRecord, 8),
        proxyXhsCount(index.routes, oldRecord.proxy, index.businessMap),
      );
      const oldStatus = otherUsers.length ? "使用中" : "待核验";
      oldRecord.sheet.getRangeByIndexes(oldRecord.rowIndex, 7, 1, 1)
        .values = [[oldStatus]];
      appendInventoryNote(oldRecord, compactLedgerNote(
        timestamp,
        `${task.name}换IP`,
        oldCountInfo.count,
        otherUsers.length ? "旧IP仍在用" : "旧IP待核验",
      ));
      if (!otherUsers.length) {
        appendInventoryNote(oldRecord, compactLedgerNote(
          timestamp,
          "警示已处理",
          oldCountInfo.count,
          task.color === "红" ? "解除红" : "解除黄",
        ));
      }
      inventorySummary.push(
        `新IP ${newRecord.proxy}改为使用中，累计${newCountInfo.count}次→${nextCount}次`,
        `旧IP ${oldRecord.proxy}改为${oldStatus}${otherUsers.length ? "并继续保留警示" : "并解除操作色"}`,
      );
    } else {
      const currentCount = proxyXhsCount(index.routes, oldRecord.proxy, index.businessMap);
      const countInfo = latestIpCount(cellText(oldRecord, 8), currentCount);
      oldRecord.sheet.getRangeByIndexes(oldRecord.rowIndex, 7, 1, 1).values = [["使用中"]];
      appendInventoryNote(oldRecord, compactLedgerNote(
        timestamp,
        "警示已处理",
        countInfo.count,
        "解除黄",
      ));
      inventorySummary.push(`${oldRecord.proxy}确认继续使用并解除黄色`);
    }
    verificationTargets.push(
      { key: "inventory", sheetName: oldRecord.sheetName },
      { key: "inventory", sheetName: newRecord.sheetName },
    );
  }

  const completionLine = buildBackendTaskLine({
    timestamp: compactTimestampLabel(timestamp),
    color: task.color,
    state: "completed",
    subject: task.color === "蓝" ? (task.phone || task.name) : task.name,
    action: task.taskType === "route-config"
      ? "配置IP"
      : (task.taskType === "phone" ? "加号" : ""),
    router: task.router,
    name: task.name,
    phone: task.phone,
    currentIp: task.currentIp,
    targetIp: task.targetIp,
    result: "用户确认",
  });
  appendRouteOperationNote(route, completionLine);
  if (phoneRecord) appendPhoneNote(phoneRecord, completionLine);
  const remarkCleanup = settleTaskRemarks(route, task, completionLine, phoneRecord);
  const currentRoutes = routeRecords(bundle.routes);
  const inventoryCleanup = [...inventoryRecordsToCompact].map((record) => (
    compactInventoryRecordState(
      record,
      proxyXhsCount(currentRoutes, record.proxy, index.businessMap),
    )
  ));
  remarkCleanup.inventoryRemoved = inventoryCleanup
    .reduce((sum, item) => sum + item.removed, 0);

  return commitBundle({
    root,
    source,
    bundle,
    requestedTimestamp: timestamp,
    dryRun: Boolean(options["dry-run"]),
    operation: "complete-backend-task",
    changes: {
      color: task.color,
      phone: task.phone,
      router: task.router,
      name: task.name,
      currentIp: task.currentIp,
      targetIp: task.targetIp,
      completionNoteAdded: completionLine,
      remarkCleanup,
      inventorySummary,
      backendInstructions: [],
      verificationTargets,
    },
  });
}

async function confirmRouteChange(root, source, options) {
  const confirmed = options.confirm === true || text(options.confirm).toLowerCase() === "true";
  if (!confirmed) throw new Error("确认软路由台账修改必须添加--confirm");
  const router = requireSupportedRouter(requireOption(options, "router"));
  const name = requireOption(options, "name");
  const bundle = await loadBundle(source);
  validateWorkbookContract(bundle);
  const index = buildLedgerIndex(bundle);
  const route = index.routesByKey.get(routeKey(router, name));
  if (!route) throw new Error(`找不到唯一目标：软路由${router}-${name}`);
  const tasks = collectBackendTaskState(bundle, index).active.filter((task) =>
    task.router === router
    && task.name === name
    && task.color === "蓝"
    && task.taskType === "ledger-change"
  );
  if (!tasks.length) {
    return {
      ok: true,
      operation: "confirm-route-change",
      sourceVersion: source.timestamp,
      noChange: true,
      reason: "没有找到对应的蓝色待确认台账修改",
    };
  }
  if (tasks.length > 1) {
    throw new Error(`找到多个蓝色待确认修改：${JSON.stringify(tasks.map((task) => task.raw))}`);
  }
  const task = tasks[0];
  const timestamp = await chooseOutputTimestamp(root, text(options.timestamp) || undefined);
  const confirmationLine = buildBackendTaskLine({
    timestamp: compactTimestampLabel(timestamp),
    color: "蓝",
    state: "confirmed",
    pendingType: "confirmation",
    subject: name,
    action: "台账修改",
    router,
    name,
    currentIp: task.currentIp,
    targetIp: task.targetIp,
    result: "用户确认",
  });
  appendRouteOperationNote(route, confirmationLine);
  const remarkCleanup = settleTaskRemarks(route, task, confirmationLine);
  return commitBundle({
    root,
    source,
    bundle,
    requestedTimestamp: timestamp,
    dryRun: Boolean(options["dry-run"]),
    operation: "confirm-route-change",
    changes: {
      router,
      name,
      color: "蓝",
      pendingType: "待确认",
      confirmationNoteAdded: confirmationLine,
      remarkCleanup,
      verificationTargets: [{ key: "routes", sheetName: `软路由${router}` }],
    },
  });
}

async function cancelAddTask(root, source, options) {
  const confirmed = options.confirm === true || text(options.confirm).toLowerCase() === "true";
  if (!confirmed) throw new Error("取消待完成加号必须添加--confirm");
  const requestedPhone = requireOption(options, "phone");
  const bundle = await loadBundle(source);
  validateWorkbookContract(bundle);
  const index = buildLedgerIndex(bundle);
  const taskState = collectBackendTaskState(bundle, index);
  const task = taskState.active.find((item) =>
    item.color === "蓝" && canonicalPhone(item.phone) === canonicalPhone(requestedPhone)
  );
  if (!task) {
    return {
      ok: true,
      operation: "cancel-add-task",
      sourceVersion: source.timestamp,
      noChange: true,
      reason: "没有找到对应的蓝色待完成加号",
    };
  }
  const route = index.routesByKey.get(routeKey(task.router, task.name));
  if (!route) throw new Error(`找不到待办对应Name：软路由${task.router}-${task.name}`);
  removePhoneFromRoute(route, task.phone);
  const phoneMatches = index.phonesByCanonical.get(canonicalPhone(task.phone)) ?? [];
  if (phoneMatches.length !== 1) {
    throw new Error(`待取消手机在账号表中应有唯一记录，实际${phoneMatches.length}条`);
  }
  const phoneRange = phoneMatches[0].sheet.getRangeByIndexes(
    phoneMatches[0].rowIndex,
    0,
    1,
    phoneMatches[0].legacySchema ? LEGACY_PHONE_HEADERS.length : PHONE_COLUMN_COUNT,
  );
  phoneRange.clear({ applyTo: "contents" });
  applyManagedStyle(phoneRange, "", PHONE_BASE_STYLE, false);

  const remainingRoute = routeRecords(bundle.routes)
    .find((row) => row.router === task.router && row.name === task.name);
  const routeRestored = task.currentIp !== task.targetIp && !(remainingRoute?.phones.length);
  if (routeRestored) {
    route.sheet.getRangeByIndexes(route.rowIndex, 1, 1, 2).values = [[task.currentIp, ""]];
    const targetInventory = index.inventoryByProxy.get(task.targetIp)?.[0];
    if (targetInventory && task.originalInventoryStatus) {
      targetInventory.sheet.getRangeByIndexes(targetInventory.rowIndex, 7, 1, 1)
        .values = [[task.originalInventoryStatus]];
    }
  }
  const timestamp = await chooseOutputTimestamp(root, text(options.timestamp) || undefined);
  const cancellationLine = buildBackendTaskLine({
    timestamp: compactTimestampLabel(timestamp),
    color: "蓝",
    state: "cancelled",
    subject: task.phone,
    action: "加号",
    router: task.router,
    name: task.name,
    phone: task.phone,
    currentIp: task.currentIp,
    targetIp: task.targetIp,
    result: "用户取消",
  });
  appendRouteOperationNote(route, cancellationLine);
  const remarkCleanup = settleTaskRemarks(route, task, cancellationLine);
  const inventoryRecord = index.inventoryByProxy.get(task.targetIp)?.[0];
  if (inventoryRecord) {
    const currentRoutes = routeRecords(bundle.routes);
    const inventoryCleanup = compactInventoryRecordState(
      inventoryRecord,
      proxyXhsCount(currentRoutes, inventoryRecord.proxy, index.businessMap),
    );
    remarkCleanup.inventoryRemoved = inventoryCleanup.removed;
  }
  return commitBundle({
    root,
    source,
    bundle,
    requestedTimestamp: timestamp,
    dryRun: Boolean(options["dry-run"]),
    operation: "cancel-add-task",
    changes: {
      phone: task.phone,
      router: task.router,
      name: task.name,
      targetIp: task.targetIp,
      restoredIp: task.currentIp,
      routeRestored,
      cumulativeIncrement: 0,
      cancellationNoteAdded: cancellationLine,
      remarkCleanup,
      business: phoneMatches[0].sheetName,
      inventorySheet: inventoryRecord?.sheetName,
      backendInstructions: [],
      verificationTargets: [
        { key: "routes", sheetName: `软路由${task.router}` },
        ...(inventoryRecord
          ? [{ key: "inventory", sheetName: inventoryRecord.sheetName }]
          : []),
        { key: "phones", sheetName: phoneMatches[0].sheetName },
      ],
    },
  });
}

async function flagIp(root, source, options) {
  const proxy = requireOption(options, "ip");
  const level = normalizeAlertLevel(requireOption(options, "level"));
  if (!level) throw new Error("--level必须为红或黄");
  const reason = requireOption(options, "reason");
  const bundle = await loadBundle(source);
  validateWorkbookContract(bundle);
  const inventory = inventoryRecords(bundle.inventory);
  const matches = inventory.filter((row) => row.proxy === proxy);
  if (matches.length !== 1) {
    throw new Error(`目标IP在库存中应有唯一记录，实际${matches.length}条：${proxy}`);
  }
  const record = matches[0];
  const existing = activeAlertsInNote(cellText(record, 8)).find((alert) =>
    alert.level === level
    && (alert.operation.includes(reason) || alert.result.includes(reason)),
  );
  if (existing) throw new Error(`同一IP已有相同${level}色待处理警示`);

  const timestamp = await chooseOutputTimestamp(root, text(options.timestamp) || undefined);
  const routes = routeRecords(bundle.routes);
  const phones = phoneRecords(bundle.phones);
  const businessMap = phoneBusinessMap(phones);
  const context = proxyContext(routes, proxy);
  const currentCount = proxyXhsCount(routes, proxy, businessMap);
  const countInfo = ensureIpCountSeed(record, timestamp, currentCount);
  if (context.routes.length) {
    record.sheet.getRangeByIndexes(record.rowIndex, 7, 1, 1).values = [["使用中"]];
  }
  const action = `IP标${level}${reason ? ` ${reason}` : ""}`.slice(0, 28);
  const inventoryNote = compactLedgerNote(
    timestamp,
    action,
    countInfo.count,
    level === "红" ? "红待换" : "黄可用",
  );
  appendInventoryNote(record, inventoryNote);
  const routeTaskNotes = [];
  const backendInstructions = [];
  for (const route of context.routes) {
    const taskLine = buildBackendTaskLine({
      timestamp: compactTimestampLabel(timestamp),
      color: level,
      state: "pending",
      subject: route.name,
      action: level === "红" ? "换IP" : "观察IP",
      router: route.router,
      name: route.name,
      currentIp: proxy,
      targetIp: proxy,
    });
    appendRouteOperationNote(route, taskLine);
    routeTaskNotes.push(taskLine);
    backendInstructions.push(backendInstruction(
      activeBackendTasks(taskLine, { router: route.router, name: route.name })[0],
    ));
  }

  return commitBundle({
    root,
    source,
    bundle,
    requestedTimestamp: timestamp,
    dryRun: Boolean(options["dry-run"]),
    operation: "flag-ip",
    changes: {
      level,
      reason,
      proxy,
      inventorySheet: record.sheetName,
      inventoryStatusBefore: record.status,
      inventoryStatusAfter: context.routes.length ? "使用中" : record.status,
      linkedRoutes: routeRefs(context.routes),
      linkedPhones: context.phones,
      currentXhsAccounts: currentCount,
      cumulativeUses: countInfo.count,
      historicalPending: countInfo.historicalPending,
      countSeedNoteAdded: countInfo.noteAdded,
      inventoryNoteAdded: inventoryNote,
      routeTaskNotes,
      backendInstructions,
      phoneNoteChanges: [],
      verificationTargets: [
        { key: "inventory", sheetName: record.sheetName },
        ...context.routes.map((route) => ({
          key: "routes",
          sheetName: `软路由${route.router}`,
        })),
      ],
    },
  });
}

async function resolveAlert(root, source, options) {
  const confirmed = options.confirm === true || text(options.confirm).toLowerCase() === "true";
  if (!confirmed) throw new Error("解除警示必须由用户确认，并添加--confirm");
  const bundle = await loadBundle(source);
  validateWorkbookContract(bundle);
  const pendingTasks = collectBackendTaskState(bundle).active;
  const inventory = inventoryRecords(bundle.inventory);
  const active = activeInventoryAlerts(inventory);
  const requestedIp = text(options.ip);
  const requestedLevel = normalizeAlertLevel(options.level);
  const requestedAlertId = text(options["alert-id"]);
  let selected = [];
  if (requestedIp || requestedLevel) {
    if (!requestedIp || !requestedLevel) {
      throw new Error("按IP解除警示时必须同时提供--ip和--level");
    }
    selected = active.filter((alert) =>
      alert.inventoryRecord.proxy === requestedIp && alert.level === requestedLevel,
    );
  } else if (requestedAlertId) {
    const one = active.find((alert) => alert.alertId === requestedAlertId);
    if (one) {
      selected = active.filter((alert) =>
        alert.inventoryRecord.proxy === one.inventoryRecord.proxy
        && alert.level === one.level,
      );
    }
  } else {
    throw new Error("必须提供--ip和--level；旧版警示也可提供--alert-id");
  }
  if (!selected.length) {
    throw new Error("没有找到对应的待处理警示");
  }

  const record = selected[0].inventoryRecord;
  const level = selected[0].level;
  if (pendingTasks.some((task) =>
    task.color === level
    && [task.currentIp, task.targetIp].includes(record.proxy)
  )) {
    throw new Error("该IP仍有关联人工后台待办，请使用complete-backend-task完成闭环");
  }
  if (selected.some((alert) => alert.inventoryRecord.proxy !== record.proxy || alert.level !== level)) {
    throw new Error("警示选择不唯一，请重新列出待办");
  }
  const timestamp = await chooseOutputTimestamp(root, text(options.timestamp) || undefined);
  const routes = routeRecords(bundle.routes);
  const businessMap = phoneBusinessMap(phoneRecords(bundle.phones));
  const currentCount = proxyXhsCount(routes, record.proxy, businessMap);
  const countInfo = ensureIpCountSeed(record, timestamp, currentCount);
  const resolution = compactLedgerNote(
    timestamp,
    "警示已处理",
    countInfo.count,
    level === "红" ? "解除红" : "解除黄",
  );
  appendInventoryNote(record, resolution);
  const inventoryCleanup = compactInventoryRecordState(record, currentCount);

  const remainingForProxy = activeInventoryAlerts(inventory)
    .filter((entry) => entry.inventoryRecord.proxy === record.proxy)
    .map((entry) => ({
      alertId: entry.alertId,
      level: entry.level,
      operation: entry.operation,
    }));

  return commitBundle({
    root,
    source,
    bundle,
    requestedTimestamp: timestamp,
    dryRun: Boolean(options["dry-run"]),
    operation: "resolve-alert",
    changes: {
      alertId: requestedAlertId || null,
      level,
      proxy: record.proxy,
      inventorySheet: record.sheetName,
      resolvedAlerts: selected.map((alert) => ({
        alertId: alert.alertId,
        operation: alert.operation,
      })),
      cumulativeUses: countInfo.count,
      historicalPending: countInfo.historicalPending,
      countSeedNoteAdded: countInfo.noteAdded,
      resolutionNoteAdded: resolution,
      inventoryHistoryRemoved: inventoryCleanup.removed,
      phoneNoteChanges: [],
      remainingForProxy,
    },
  });
}

async function syncPhoneRegionsLedger(root, source, options) {
  const bundle = await loadBundle(source);
  validateWorkbookContract(bundle);
  const timestamp = await chooseOutputTimestamp(root, text(options.timestamp) || undefined);
  return commitBundle({
    root,
    source,
    bundle,
    requestedTimestamp: timestamp,
    dryRun: Boolean(options["dry-run"]),
    operation: "sync-phone-regions",
    changes: {
      verificationTargets: SHEETS.phones.map((sheetName) => ({
        key: "phones",
        sheetName,
      })),
    },
  });
}

function help() {
  return {
    usage: [
      "audit --root <path> [--source latest] [--render] [--backend-route1|2|3 <path>]",
      "query-phone --root <path> --phone <id> [--source latest]",
      "sync-phone-regions --root <path> [--source latest] [--dry-run]",
      "list-backend-tasks --root <path> [--all]",
      "list-alerts --root <path> [--all]（兼容别名）",
      "add-ips-to-inventory --root <path> (--entries <多行文本> | --entries-file <path>) [--region <地区>] [--inventory-sheet 小红书专用|抖音专用] --confirm [--dry-run]",
      "stage-ips-to-empty-names --root <path> (--entries <多行文本> | --entries-file <path>) [--region <地区>] [--targets 软路由1-Name1,软路由3-Name1] --confirm [--confirm-yellow] [--dry-run]",
      "recommend-add-account --root <path> --phone L8 [--source latest]",
      "add-account --root <path> --phone L8 --router 2 --name Name6 --ip <ip> --confirm [--confirm-yellow] [--dry-run]",
      "complete-backend-task --root <path> (--phone L8 | --router 2 --name Name6 [--level 红|黄|蓝]) --confirm [--keep-ip] [--dry-run]",
      "confirm-route-change --root <path> --router 2 --name Name6 --confirm [--dry-run]",
      "cancel-add-task --root <path> --phone L8 --confirm [--dry-run]",
      "set-ip-count --root <path> --ip <ip> --count 3 --confirm [--dry-run]",
      "offboard-account --root <path> --phone L6 --reason 封禁|掉线 [--router 2 --name Name6] [--dry-run]",
      "sync-backend --root <path> --backend-route1|2|3 <path> [可指定多个]（默认只核验）",
      "sync-backend --root <path> --backend-route1|2|3 <path> --accept-backend --confirm [--dry-run]（例外以后台覆盖）",
      "extend-expiry --root <path> --months 1 [--dry-run]",
      "mark-route-row --root <path> --router 1 --name Name27 [--dry-run]",
      "set-backend-status --root <path> --phones L8,L9 --status pending|verified --confirm [--dry-run]",
      "ban-account --root <path> --phone L6 [--router 2 --name Name6] [--dry-run]",
      "logout-account --root <path> --phone L6 [--router 2 --name Name6] [--dry-run]",
      "flag-ip --root <path> --ip <ip> --level 红|黄 --reason <说明> [--dry-run]",
      "replace-ip --root <path> --router 2 --name Name6 --new-ip <ip> [--alert-id <id>] [--confirm-group] [--dry-run]",
      "resolve-alert --root <path> --ip <ip> --level 红|黄 --confirm [--dry-run]",
    ],
    commonOptions: [
      "--source <YYYYMMDD_HHmm|latest>",
      "--timestamp <YYYYMMDD_HHmm>",
      "--dry-run",
    ],
  };
}

const COMMAND_HANDLERS = {
  audit: ({ root, source, options }) =>
    audit(root, source, Boolean(options.render), options),
  "query-phone": ({ root, source, options }) =>
    queryPhone(root, source, requireOption(options, "phone")),
  "sync-phone-regions": ({ root, source, options }) =>
    syncPhoneRegionsLedger(root, source, options),
  "list-alerts": ({ root, source, options }) =>
    listBackendTasks(root, source, Boolean(options.all)),
  "list-backend-tasks": ({ root, source, options }) =>
    listBackendTasks(root, source, Boolean(options.all)),
  "recommend-add-account": ({ root, source, options }) =>
    recommendAddAccount(root, source, options),
  "add-ips-to-inventory": ({ root, source, options }) =>
    addIpsToInventory(root, source, options),
  "stage-ips-to-empty-names": ({ root, source, options }) =>
    stageIpsToEmptyNames(root, source, options),
  "add-account": ({ root, source, options }) =>
    addAccount(root, source, options),
  "complete-backend-task": ({ root, source, options }) =>
    completeBackendTask(root, source, options),
  "confirm-route-change": ({ root, source, options }) =>
    confirmRouteChange(root, source, options),
  "cancel-add-task": ({ root, source, options }) =>
    cancelAddTask(root, source, options),
  "set-ip-count": ({ root, source, options }) =>
    setIpCount(root, source, options),
  "offboard-account": ({ root, source, options }) =>
    offboardAccount(root, source, options),
  "sync-backend": ({ root, source, options }) =>
    syncBackend(root, source, options),
  "extend-expiry": ({ root, source, options }) =>
    extendExpiry(root, source, options),
  "mark-route-row": ({ root, source, options }) =>
    markRouteRow(root, source, options),
  "set-backend-status": ({ root, source, options }) =>
    setBackendStatus(root, source, options),
  "ban-account": ({ root, source, options }) =>
    banAccount(root, source, options),
  "logout-account": ({ root, source, options }) =>
    logoutAccount(root, source, options),
  "flag-ip": ({ root, source, options }) =>
    flagIp(root, source, options),
  "replace-ip": ({ root, source, options }) =>
    replaceIp(root, source, options),
  "resolve-alert": ({ root, source, options }) =>
    resolveAlert(root, source, options),
};

async function runInternal(argv) {
  const runStartedAt = Date.now();
  const { positionals, options } = parseArgs(argv);
  const command = positionals[0] ?? "help";
  if (command === "help" || options.help) return help();
  const root = path.resolve(requireOption(options, "root"));
  if (!(await exists(root))) throw new Error(`台账根目录不存在：${root}`);
  const source = await resolveSource(root, text(options.source) || "latest");
  const handler = COMMAND_HANDLERS[command];
  if (!handler) throw new Error(`未知命令：${command}`);
  const result = await handler({ root, source, options });

  const enriched = {
    ...result,
    timing: {
      ...(result.timing ?? {}),
      totalMs: Date.now() - runStartedAt,
    },
  };
  if (WRITE_OPERATIONS.has(enriched.operation)) {
    enriched.report = buildWriteReport(enriched);
  }
  return enriched;
}

export async function run(argv) {
  const startedAt = Date.now();
  let command = "unknown";
  try {
    command = parseArgs(argv).positionals[0] ?? "help";
    return await runInternal(argv);
  } catch (error) {
    error.timing = { totalMs: Date.now() - startedAt };
    error.report = {
      status: "处理失败",
      operation: OPERATION_LABELS[command] || command,
      sourceVersion: null,
      outputVersion: null,
      versionChange: "未生成新版本",
      tableChanges: {
        routes: [],
        inventory: [],
        phones: [],
      },
      pending: [error.message],
      outputPaths: null,
      formalLedgerChanged: false,
    };
    throw error;
  }
}
