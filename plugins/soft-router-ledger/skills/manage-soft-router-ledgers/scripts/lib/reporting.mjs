import { SHEETS } from "./config.mjs";

export const WRITE_OPERATIONS = new Set([
  "add-ips-to-inventory",
  "stage-ips-to-empty-names",
  "add-account",
  "set-ip-count",
  "offboard-account",
  "sync-backend",
  "extend-expiry",
  "mark-route-row",
  "set-backend-status",
  "complete-backend-task",
  "confirm-route-change",
  "cancel-add-task",
  "ban-account",
  "logout-account",
  "flag-ip",
  "replace-ip",
  "resolve-alert",
  "sync-phone-regions",
]);

export const OPERATION_LABELS = {
  "add-ips-to-inventory": "批量新增IP库存",
  "stage-ips-to-empty-names": "批量配置空Name",
  "add-account": "加号",
  "set-ip-count": "核准IP上号次数",
  "offboard-account": "下号",
  "sync-backend": "同步软路由后台",
  "extend-expiry": "顺延IP有效期",
  "mark-route-row": "标记软路由行",
  "set-backend-status": "设置后台核验状态",
  "complete-backend-task": "完成后台待办",
  "confirm-route-change": "确认软路由台账修改",
  "cancel-add-task": "取消待完成加号",
  "ban-account": "封禁下号",
  "logout-account": "掉线下号",
  "flag-ip": "标记IP风险",
  "replace-ip": "更换IP",
  "resolve-alert": "解除IP警示",
  "sync-phone-regions": "同步手机地区",
};

function summarizeWriteChanges(result) {
  const changes = result.changes ?? {};
  const routes = [];
  const inventory = [];
  const phones = [];
  const pending = [];
  const operation = result.operation;

  if (result.noChange) {
    pending.push(result.reason || "没有实际变化");
    return { routes, inventory, phones, pending };
  }

  if ((changes.routeSchemaChanges ?? []).length) {
    routes.push(`${SHEETS.routes.join("、")}已统一使用H列“操作备注”`);
  }
  if ((changes.phoneSchemaChanges ?? []).length) {
    const addedRegion = changes.phoneSchemaChanges.some((change) => change.addedHeader === "地区");
    phones.push(
      addedRegion
        ? `${SHEETS.phones.join("、")}已统一新增“地区”列`
        : `${SHEETS.phones.join("、")}的8列布局、文本格式和下拉规则已规范`,
    );
  }
  if ((changes.phoneRegionChanges ?? []).length) {
    phones.push(`按软路由当前绑定同步${changes.phoneRegionChanges.length}部手机的地区`);
  }
  for (const capacity of changes.phoneCapacityChanges ?? []) {
    phones.push(
      `${capacity.sheet}补充${capacity.addedRows}个空白格式行，当前预留${capacity.blankAfter}行`,
    );
  }
  for (const task of changes.routeModificationTasks ?? []) {
    routes.push(
      `软路由${task.router}-${task.name}修改${task.fields.join("、")}并标蓝待确认`,
    );
    pending.push(`软路由${task.router}-${task.name}等待用户确认后清蓝`);
  }

  if (operation === "sync-phone-regions") {
    if (!(changes.phoneSchemaChanges ?? []).length && !(changes.phoneRegionChanges ?? []).length) {
      phones.push("三个业务分页的地区已与软路由绑定一致");
    }
  } else if (operation === "add-ips-to-inventory") {
    inventory.push(`新增${changes.count ?? 0}条IP库存，普通入库不标色`);
  } else if (operation === "stage-ips-to-empty-names") {
    inventory.push(
      `新增${changes.addedInventoryRows ?? 0}条IP库存，库存行不标蓝`,
    );
    for (const assignment of changes.assignments ?? []) {
      routes.push(
        `软路由${assignment.router}-${assignment.name}配置${assignment.ip}并整行标蓝待后台`,
      );
      pending.push(`软路由${assignment.router}-${assignment.name}等待人工配置后台IP`);
    }
  } else if (operation === "add-account") {
    routes.push(`软路由${changes.router}-${changes.name}预登记${changes.phone}并标蓝待后台`);
    inventory.push(
      `${changes.ip}累计仍为${changes.cumulativeBefore}次，后台完成后再加1；台账当前${changes.currentAfter}号`,
    );
    phones.push(`${changes.business}第${changes.phoneRow}行写入或复用${changes.phone}`);
    if (changes.historicalPending) pending.push(`${changes.ip}累计次数仍为历史待核验`);
    pending.push(`${changes.phone}及对应Name已标蓝，等待人工完成后台/接入`);
  } else if (["offboard-account", "ban-account", "logout-account"].includes(operation)) {
    routes.push(
      `软路由${changes.router}-${changes.name}删除${changes.phone}并追加操作备注；剩余`
      + `${(changes.remainingPhones ?? []).join("、") || "无"}`,
    );
    const finalLevel = changes.finalAlertLevel || changes.level;
    inventory.push(
      finalLevel === changes.level
        ? `${changes.ip}标${changes.level}，累计${changes.cumulativeUses}次，状态保持使用中`
        : `${changes.ip}新增${changes.level}色警示，因已有${finalLevel}色警示仍保持${finalLevel}色`,
    );
    phones.push(`手机账号表第${changes.phoneRowCleared ?? "对应"}行已清空`);
    if (finalLevel === "红") {
      pending.push(
        (changes.remainingPhones ?? []).length
          ? `${changes.ip}仍由${changes.remainingPhones.join("、")}使用，待更换IP`
          : `${changes.ip}待更换IP`,
      );
    } else {
      pending.push(`${changes.ip}为黄色可用，后续使用需要再次确认`);
    }
  } else if (operation === "set-ip-count") {
    inventory.push(`${changes.ip}累计次数${changes.countBefore}次→${changes.countAfter}次`);
    if ((changes.inventoryHistoryRemoved ?? 0) > 0) {
      inventory.push("历史次数日志已折叠为当前累计次数");
    }
  } else if (operation === "sync-backend") {
    routes.push(`同步${changes.routeChanges?.length ?? 0}个Name的IP或地区`);
    inventory.push(`更新${changes.inventoryChanges?.length ?? 0}条库存记录`);
    if ((changes.backendPendingCleared ?? []).length) {
      phones.push(`后台核验后清除${changes.backendPendingCleared.length}部手机的浅蓝标记`);
    }
    if ((changes.missingInventory ?? []).length) {
      pending.push(`${changes.missingInventory.length}个后台IP库存缺失`);
    }
    if ((changes.duplicateBackend ?? []).length) {
      pending.push(`${changes.duplicateBackend.length}组后台重复IP待核对`);
    }
  } else if (operation === "extend-expiry") {
    inventory.push(`${changes.count ?? 0}条IP有效期顺延${changes.months}个月`);
  } else if (operation === "mark-route-row") {
    routes.push(`软路由${changes.router}-${changes.name}整行标记为结构红`);
  } else if (operation === "set-backend-status") {
    const phonesText = (changes.phones ?? []).map((row) => row.phone).join("、");
    if (changes.status === "pending") {
      routes.push(`${changes.routeCount ?? 0}个关联Name按优先级显示浅蓝待核验`);
      phones.push(`${phonesText}标记为浅蓝后台待核验`);
      pending.push(`${phonesText}等待后台数据核验`);
    } else {
      routes.push(`${changes.routeCount ?? 0}个关联Name重新计算颜色`);
      phones.push(`${phonesText}清除浅蓝后台待核验标记`);
    }
  } else if (operation === "complete-backend-task") {
    routes.push(
      `软路由${changes.router}-${changes.name}的${changes.color}色后台待办已完成并重新计算颜色`,
    );
    if (changes.phone) phones.push(`${changes.phone}的蓝色待办已完成`);
    if ((changes.remarkCleanup?.routeRemoved ?? 0) > 0) {
      routes.push(`已删除本次闭环任务的${changes.remarkCleanup.routeRemoved}条操作备注`);
    }
    if ((changes.remarkCleanup?.phoneRemoved ?? 0) > 0) {
      phones.push(`已删除本次闭环任务的${changes.remarkCleanup.phoneRemoved}条备注`);
    }
    if ((changes.remarkCleanup?.inventoryRemoved ?? 0) > 0) {
      inventory.push(
        `已删除${changes.remarkCleanup.inventoryRemoved}条已完成操作日志，仅保留累计次数和活动待办`,
      );
    }
    for (const line of changes.inventorySummary ?? []) inventory.push(line);
  } else if (operation === "confirm-route-change") {
    routes.push(`软路由${changes.router}-${changes.name}的蓝色台账修改已确认并清色`);
    if ((changes.remarkCleanup?.routeRemoved ?? 0) > 0) {
      routes.push(`已删除本次闭环任务的${changes.remarkCleanup.routeRemoved}条操作备注`);
    }
  } else if (operation === "cancel-add-task") {
    routes.push(`软路由${changes.router}-${changes.name}撤销${changes.phone}的待完成加号`);
    phones.push(`${changes.phone}预登记已清除，累计次数未增加`);
    if (changes.routeRestored) {
      routes.push(`目标Name已恢复原IP ${changes.restoredIp || "空配置"}`);
    }
    if ((changes.remarkCleanup?.routeRemoved ?? 0) > 0) {
      routes.push(`已删除本次取消任务的${changes.remarkCleanup.routeRemoved}条操作备注`);
    }
    if ((changes.remarkCleanup?.inventoryRemoved ?? 0) > 0) {
      inventory.push(
        `已删除${changes.remarkCleanup.inventoryRemoved}条已取消操作日志，仅保留累计次数和活动待办`,
      );
    }
  } else if (operation === "flag-ip") {
    inventory.push(`${changes.proxy}标${changes.level}：${changes.reason}`);
    routes.push(`${(changes.linkedRoutes ?? []).join("、") || "无关联Name"}同步${changes.level}色`);
    pending.push(changes.level === "红" ? `${changes.proxy}待更换IP` : `${changes.proxy}继续观察`);
  } else if (operation === "replace-ip") {
    routes.push(
      `软路由${changes.router}-${changes.name}预登记：${changes.oldIp || "空"}→${changes.newIp}`
      + `，保持${changes.level}色等待人工后台`,
    );
    inventory.push(
      `新IP ${changes.newIp}累计仍为${changes.newIpCumulativeBefore}次，后台完成后再结算`,
    );
    pending.push(`软路由${changes.router}-${changes.name}等待人工把后台改为${changes.newIp}`);
  } else if (operation === "resolve-alert") {
    inventory.push(`${changes.proxy}已解除${changes.level}色警示`);
    if ((changes.inventoryHistoryRemoved ?? 0) > 0) {
      inventory.push("已删除该IP的已完成操作日志，仅保留累计次数和活动待办");
    }
    routes.push(`${changes.proxy}关联Name已重新计算警示颜色`);
    if ((changes.remainingForProxy ?? []).length) {
      pending.push(`${changes.proxy}仍有${changes.remainingForProxy.length}条其他警示`);
    }
  }

  return { routes, inventory, phones, pending };
}

export function buildWriteReport(result) {
  const summary = summarizeWriteChanges(result);
  const status = result.noChange
    ? "无变化"
    : (result.dryRun ? "仅预演" : "已完成");
  const outputVersion = result.outputVersion || null;
  return {
    status,
    operation: OPERATION_LABELS[result.operation] || result.operation,
    sourceVersion: result.sourceVersion,
    outputVersion,
    versionChange: outputVersion
      ? `${result.sourceVersion} → ${outputVersion}`
      : `${result.sourceVersion}（未生成新版本）`,
    tableChanges: {
      routes: summary.routes,
      inventory: summary.inventory,
      phones: summary.phones,
    },
    pending: summary.pending,
    backendInstructions:
      result.backendInstructions ?? result.changes?.backendInstructions ?? [],
    verificationMode: result.verification?.mode ?? null,
    outputPaths: result.outputPaths ?? null,
  };
}
