export const SHEETS = {
  routes: ["软路由1", "软路由2", "软路由3"],
  inventory: ["小红书专用", "抖音专用"],
  phones: ["家居", "抖音调查", "小红书调查"],
};

export const OPTIONAL_PHONE_SHEETS = ["夜场"];
export const NIGHT_ACCOUNT_TYPES = ["蓝V", "IP", "手机卡"];
export function phoneSheetNames(workbook) {
  const actual = new Set(workbook.worksheets.items.map(sheet=>sheet.name));
  if(actual.has('手机账号'))return ['手机账号'];
  if(actual.has('调查'))return ['家居','调查','夜场'].filter(name=>actual.has(name));
  return [...SHEETS.phones, ...OPTIONAL_PHONE_SHEETS].filter(name=>actual.has(name));
}

export const ROUTER_NUMBERS = SHEETS.routes.map((_, index) => index + 1);
export const ROUTE_NAME_LIMIT = 60;
export const ROUTE_HEADER_FALLBACK_COLORS = {
  1: "#0F766E",
  2: "#2563EB",
  3: "#7C3AED",
};

export const FILE_PREFIX = {
  routes: "软路由台账",
  inventory: "IP库存表",
  phones: "手机账号对应表",
};

export const LEGACY_ROUTE_HEADERS = [
  "Name配置位",
  "代理IP",
  "地区",
  "手机1",
  "手机2",
  "手机3",
  "状态",
];

export const LEGACY_EIGHT_ROUTE_HEADERS = [...LEGACY_ROUTE_HEADERS, "下号备注"];
export const CURRENT_ROUTE_HEADERS = [...LEGACY_ROUTE_HEADERS, "操作备注"];
export const ROUTE_COLUMN_COUNT = CURRENT_ROUTE_HEADERS.length;
export const ROUTE_NOTE_COLUMN_INDEX = 7;
export const ROUTE_OPERATION_NOTE_ROW_HEIGHT = 60;

export const LEGACY_PHONE_HEADERS = [
  "手机编号",
  "设备型号",
  "小红书账号",
  "小红书状态",
  "抖音账号",
  "抖音状态",
  "备注",
];
export const CURRENT_PHONE_HEADERS = [
  "手机编号",
  "设备型号",
  "地区",
  "小红书账号",
  "小红书状态",
  "抖音账号",
  "抖音状态",
  "备注",
];
export const PHONE_COLUMN_COUNT = CURRENT_PHONE_HEADERS.length;
export const PHONE_REGION_COLUMN_INDEX = 2;
export const PHONE_NOTE_COLUMN_INDEX = 7;

export const EXPECTED_HEADERS = {
  routes: CURRENT_ROUTE_HEADERS,
  inventory: [
    "IP/域名",
    "端口",
    "用户名",
    "密码",
    "地区",
    "地区分区",
    "到期日",
    "状态",
    "备注",
  ],
  phones: CURRENT_PHONE_HEADERS,
};

export const RED_STYLE = {
  fill: "#FDE2E2",
  font: { color: "#C00000", bold: true },
};

export const ALERT_RED_STYLE = {
  fill: "#FFC7CE",
  font: { color: "#9C0006", bold: true },
};

export const ALERT_YELLOW_STYLE = {
  fill: "#FFF2CC",
  font: { color: "#9C6500", bold: true },
};

export const BACKEND_PENDING_STYLE = {
  fill: "#DDEBF7",
  font: { color: "#1F4E78", bold: true },
};

export const ROUTE_BASE_STYLE = {
  fill: "#FFFFFF",
  font: { color: "#334155", bold: false },
};

export const INVENTORY_BASE_STYLE = {
  fill: "#FFFFFF",
  font: { color: "#1E293B", bold: false },
};

export const PHONE_BASE_STYLE = {
  fill: "#FFFFFF",
  font: { color: "#334155", bold: false },
};

export const PHONE_CAPACITY = {
  minimumBlankRows: 3,
  targetBlankRows: 10,
  rowHeight: 22,
  bodyFill: "#FFFFFF",
  bodyFont: "#334155",
  borderColor: "#CBD5E1",
};

export const DEVICE_MODELS = ["6s", "se2", "xr", "11"];
export const ACCOUNT_STATUSES = ["正常", "异常", "限流", "封禁", "停用"];

export const BUSINESS_PREFIXES = [
  { prefix: "DY", sheet: "抖音调查" },
  { prefix: "J", sheet: "家居" },
];

export const XHS_BUSINESS_SHEETS = new Set(["家居", "小红书调查"]);

export const CAPACITY_MAINTENANCE_OPERATIONS = new Set([
  "add-account",
  "offboard-account",
  "ban-account",
  "logout-account",
]);

export const TARGETED_VERIFICATION_OPERATIONS = new Set([
  "add-ips-to-inventory",
  "stage-ips-to-empty-names",
  "add-account",
  "offboard-account",
  "ban-account",
  "logout-account",
  "replace-ip",
  "complete-backend-task",
  "confirm-route-change",
  "cancel-add-task",
  "resolve-alert",
  "flag-ip",
]);
