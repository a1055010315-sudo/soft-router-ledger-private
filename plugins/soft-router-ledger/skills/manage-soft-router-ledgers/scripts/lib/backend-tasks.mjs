function text(value) {
  return value === null || value === undefined ? "" : String(value).trim();
}

function canonicalPhone(value) {
  return text(value).replace(/\s+/g, "").toUpperCase();
}

function parseRoute(value, fallback = {}) {
  const match = text(value).match(/软路由([123])-(Name(?:60|[1-5][0-9]|[1-9]))(?:\b|$)/i);
  return {
    router: match ? Number(match[1]) : Number(fallback.router) || null,
    name: match ? match[2] : text(fallback.name),
  };
}

function parseIpPart(value) {
  const part = text(value);
  const move = part.match(/^旧IP\s*(.*?)→新IP\s*(.+)$/);
  if (move) {
    return {
      currentIp: move[1] === "空" ? "" : text(move[1]),
      targetIp: text(move[2]),
    };
  }
  const one = part.match(/^IP\s+(.+)$/);
  if (one) return { currentIp: text(one[1]), targetIp: text(one[1]) };
  return { currentIp: "", targetIp: "" };
}

function taskState(token) {
  if (["待后台", "待处理", "待确认"].includes(token)) return "pending";
  if (token === "已完成") return "completed";
  if (token === "已确认") return "confirmed";
  if (token === "已取消") return "cancelled";
  return "";
}

function taskKey(task) {
  if (task.color === "蓝" && task.phone) {
    return `${task.color}:phone:${canonicalPhone(task.phone)}`;
  }
  const subject = text(task.name || task.subject);
  const type = task.color === "蓝" ? task.taskType : "backend";
  return `${task.color}:${type}:${task.router || ""}:${task.name || ""}:${subject}`;
}

export function buildBackendTaskLine({
  timestamp,
  color,
  state = "pending",
  subject,
  action = "",
  router,
  name,
  phone = "",
  currentIp = "",
  targetIp = "",
  originalInventoryStatus = "",
  result = "",
  pendingType = "backend",
}) {
  let stateLabel = "待后台";
  if (state === "completed") stateLabel = "已完成";
  else if (state === "confirmed") stateLabel = "已确认";
  else if (state === "cancelled") stateLabel = "已取消";
  else if (color === "黄") stateLabel = "待处理";
  else if (color === "蓝" && pendingType === "confirmation") stateLabel = "待确认";
  const parts = [
    text(timestamp),
    `${color}${stateLabel}`,
    `${text(subject)}${text(action)}`,
    `软路由${router}-${name}`,
  ];
  if (phone && canonicalPhone(phone) !== canonicalPhone(subject)) parts.push(`手机 ${phone}`);
  if (targetIp && targetIp !== currentIp) {
    parts.push(`旧IP ${currentIp || "空"}→新IP ${targetIp}`);
  } else if (targetIp || currentIp) {
    parts.push(`IP ${targetIp || currentIp}`);
  }
  if (originalInventoryStatus) parts.push(`原状态 ${originalInventoryStatus}`);
  if (result) parts.push(result);
  return parts.join("｜");
}

export function parseBackendTaskLine(line, fallback = {}) {
  const raw = text(line);
  const parts = raw.split("｜").map((part) => part.trim()).filter(Boolean);
  const status = parts[1]?.match(/^(蓝|红|黄)(待后台|待处理|待确认|已完成|已确认|已取消)$/);
  if (!status) return null;

  const color = status[1];
  const state = taskState(status[2]);
  const actionText = parts[2] || "";
  const route = parseRoute(parts.find((part) => part.startsWith("软路由")), fallback);
  const explicitPhone = parts.find((part) => part.startsWith("手机 "))?.slice(3) || "";
  const actionPhone = /^Name\d+/i.test(actionText)
    ? ""
    : (
      actionText.match(/^([A-Za-z]+\d+)(?:加号|后台完成|取消)?$/i)?.[1]
      || ""
    );
  const phone = explicitPhone || (color === "蓝" ? actionPhone : "");
  const pendingType = status[2] === "待确认" || status[2] === "已确认"
    ? "confirmation"
    : "backend";
  const taskType = color !== "蓝"
    ? "backend"
    : (
      phone
        ? "phone"
        : (
          pendingType === "confirmation" || /台账修改/.test(actionText)
            ? "ledger-change"
            : "route-config"
        )
    );
  const subject = color === "蓝"
    ? (
      phone
      || actionText.replace(/(?:加号|配置IP|台账修改|后台完成|修改确认|取消)$/g, "")
    )
    : (route.name || actionText.replace(/(?:换IP|观察IP|后台完成)$/g, ""));
  const ipPart = parts.find((part) => /^旧IP\s|^IP\s/.test(part));
  const ips = parseIpPart(ipPart);
  const originalInventoryStatus = (
    parts.find((part) => part.startsWith("原状态 "))?.slice(4) || ""
  );
  const task = {
    raw,
    timestamp: parts[0] || "",
    color,
    state,
    pendingType,
    taskType,
    subject: text(subject),
    actionText,
    phone: text(phone),
    router: route.router,
    name: route.name,
    currentIp: ips.currentIp,
    targetIp: ips.targetIp,
    originalInventoryStatus,
    result: parts.at(-1) || "",
  };
  task.key = taskKey(task);
  return task;
}

export function backendTaskTimeline(note, fallback = {}) {
  const latest = new Map();
  for (const line of text(note).split(/\r?\n/).map((item) => item.trim()).filter(Boolean)) {
    const task = parseBackendTaskLine(line, fallback);
    if (!task) continue;
    const previous = latest.get(task.key);
    latest.set(task.key, {
      ...(previous ?? {}),
      ...task,
      currentIp: task.currentIp || previous?.currentIp || "",
      targetIp: task.targetIp || previous?.targetIp || "",
      originalInventoryStatus:
        task.originalInventoryStatus || previous?.originalInventoryStatus || "",
    });
  }
  return [...latest.values()];
}

export function activeBackendTasks(note, fallback = {}) {
  return backendTaskTimeline(note, fallback).filter((task) => task.state === "pending");
}

export function hasBackendTaskHistory(note) {
  return backendTaskTimeline(note).length > 0;
}

export function removeExactNoteLines(note, linesToRemove) {
  const removals = new Set(
    (linesToRemove ?? []).map((line) => text(line)).filter(Boolean),
  );
  if (!removals.size) return text(note);
  return String(note ?? "")
    .split(/\r?\n/)
    .filter((line) => text(line) && !removals.has(text(line)))
    .join("\n");
}

function noteLines(note) {
  return String(note ?? "")
    .split(/\r?\n/)
    .map((line) => text(line))
    .filter(Boolean);
}

function isMatchingOffboardHistory(line, task) {
  if (!["红", "黄"].includes(task?.color)) return false;
  const match = text(line).match(/^(?:\d{2}-\d{2} \d{2}:\d{2}｜)?([A-Za-z]+\d+)(?:封禁|掉线)下号｜/i);
  if (!match) return false;
  if (task.phone && canonicalPhone(match[1]) !== canonicalPhone(task.phone)) return false;
  const ips = new Set([text(task.currentIp), text(task.targetIp)].filter(Boolean));
  if (!ips.size) return true;
  return [...ips].some((ip) => text(line).includes(`IP ${ip}`));
}

export function removeClosedTaskHistory(note, task, exactLines = []) {
  const removals = new Set((exactLines ?? []).map((line) => text(line)).filter(Boolean));
  return noteLines(note)
    .filter((line) => {
      if (removals.has(line)) return false;
      const parsed = parseBackendTaskLine(line, {
        router: task?.router,
        name: task?.name,
      });
      if (parsed?.key && parsed.key === task?.key) return false;
      if (isMatchingOffboardHistory(line, task)) return false;
      return true;
    })
    .join("\n");
}

function isManagedInventoryHistory(line) {
  const value = text(line);
  if (/^累计\d+次(?:｜历史待核验)?$/.test(value)) return true;
  if (/^\d{2}-\d{2} \d{2}:\d{2}｜/.test(value)) return true;
  if (/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}｜/.test(value)) return true;
  return /(?:^|｜)(?:操作|警示ID|警示状态)：/.test(value);
}

export function compactInventoryStateNote(note, {
  count,
  historicalPending = false,
  activeLines = [],
} = {}) {
  const active = new Set((activeLines ?? []).map((line) => text(line)).filter(Boolean));
  const kept = noteLines(note).filter((line) => (
    active.has(line) || !isManagedInventoryHistory(line)
  ));
  if (Number.isInteger(count) && count >= 0) {
    kept.push(`累计${count}次${historicalPending ? "｜历史待核验" : ""}`);
  }
  return [...new Set(kept)].join("\n");
}

export function partitionBackendRows(rows, sourceLabel = "后台导出") {
  const inScope = new Map();
  const ignoredBackendRows = [];
  const outOfScopeConfiguredNames = [];
  for (const row of rows) {
    const match = text(row.id).match(/^Name(\d+)$/i);
    if (!match) throw new Error(`${sourceLabel}包含无效Name：${text(row.id) || "(空白)"}`);
    const number = Number(match[1]);
    if (number < 1 || number > 250) {
      throw new Error(`${sourceLabel}包含范围外Name：${text(row.id)}`);
    }
    const normalized = { ...row, id: `Name${number}` };
    if (number <= 60) {
      if (inScope.has(normalized.id)) {
        throw new Error(`${sourceLabel}包含重复Name：${normalized.id}`);
      }
      inScope.set(normalized.id, normalized);
      continue;
    }
    const configured = text(row.proxy) !== "" && text(row.proxy) !== "1.1.1.1";
    if (configured) outOfScopeConfiguredNames.push(normalized);
    else ignoredBackendRows.push(normalized.id);
  }
  const missing = [];
  for (let number = 1; number <= 60; number += 1) {
    if (!inScope.has(`Name${number}`)) missing.push(`Name${number}`);
  }
  if (missing.length) {
    throw new Error(`${sourceLabel}缺少${missing.join("、")}`);
  }
  return {
    rows: [...inScope.values()].sort(
      (left, right) => Number(left.id.slice(4)) - Number(right.id.slice(4)),
    ),
    ignoredBackendRows,
    outOfScopeConfiguredNames,
  };
}

export function backendInstruction(task) {
  const route = `软路由${task.router}-${task.name}`;
  if (task.color === "蓝") {
    if (task.taskType === "ledger-change") {
      return {
        color: "蓝",
        type: "待确认",
        router: task.router,
        name: task.name,
        phone: "",
        currentIp: task.currentIp,
        targetIp: task.targetIp,
        instruction: `核对${route}本次台账修改，确认记录与实际安排一致`,
        completionCondition: `确认后回告“${route}台账修改已确认”`,
      };
    }
    if (!task.phone) {
      return {
        color: "蓝",
        type: "待后台",
        router: task.router,
        name: task.name,
        phone: "",
        currentIp: task.currentIp,
        targetIp: task.targetIp,
        instruction: `把${route}的后台IP配置为${task.targetIp}`,
        completionCondition: `完成后回告“${route}后台已完成”`,
      };
    }
    const configure = task.currentIp !== task.targetIp
      ? `把${route}的后台IP配置为${task.targetIp}，并将手机${task.phone}接入该配置`
      : `确认${route}继续使用IP ${task.targetIp}，并将手机${task.phone}接入该配置`;
    return {
      color: "蓝",
      type: "待后台",
      router: task.router,
      name: task.name,
      phone: task.phone,
      currentIp: task.currentIp,
      targetIp: task.targetIp,
      instruction: configure,
      completionCondition: `完成后回告“${task.phone}后台已完成”`,
    };
  }
  if (task.color === "红") {
    return {
      color: "红",
      router: task.router,
      name: task.name,
      phone: task.phone,
      currentIp: task.currentIp,
      targetIp: task.targetIp,
      instruction: task.targetIp && task.targetIp !== task.currentIp
        ? `把${route}的后台IP从${task.currentIp}改为${task.targetIp}`
        : `先为${route}选择可用新IP，再在台账登记目标并修改后台`,
      completionCondition: `完成后回告“${route}后台已完成”`,
    };
  }
  return {
    color: "黄",
    router: task.router,
    name: task.name,
    phone: task.phone,
    currentIp: task.currentIp,
    targetIp: task.targetIp,
    instruction: task.targetIp && task.targetIp !== task.currentIp
      ? `把${route}的后台IP从${task.currentIp}改为${task.targetIp}`
      : `检查${route}当前IP ${task.currentIp}；决定保留则直接确认，决定更换则先登记新IP`,
    completionCondition: `完成后回告“${route}后台已完成”或“黄色IP确认继续使用”`,
  };
}
