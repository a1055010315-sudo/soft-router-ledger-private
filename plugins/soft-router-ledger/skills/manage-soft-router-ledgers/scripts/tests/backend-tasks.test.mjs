import assert from "node:assert/strict";
import test from "node:test";
import {
  activeBackendTasks,
  backendInstruction,
  backendTaskTimeline,
  buildBackendTaskLine,
  compactInventoryStateNote,
  partitionBackendRows,
  parseBackendTaskLine,
  removeClosedTaskHistory,
  removeExactNoteLines,
} from "../lib/backend-tasks.mjs";
import { ROUTER_NUMBERS, SHEETS } from "../lib/config.mjs";

test("路由配置固定支持三个分页", () => {
  assert.deepEqual(SHEETS.routes, ["软路由1", "软路由2", "软路由3"]);
  assert.deepEqual(ROUTER_NUMBERS, [1, 2, 3]);
});

test("兼容手机加号的旧完成事件并正确闭环", () => {
  const note = [
    "07-29 10:00｜蓝待后台｜L8加号｜软路由2-Name6｜IP 1.2.3.4",
    "07-29 10:30｜蓝已完成｜L8｜软路由2-Name6｜IP 1.2.3.4｜用户确认",
  ].join("\n");
  assert.equal(activeBackendTasks(note).length, 0);
  const [task] = backendTaskTimeline(note);
  assert.equal(task.taskType, "phone");
  assert.equal(task.state, "completed");
});

test("Name独立配置IP属于蓝待后台且不要求手机", () => {
  const line = buildBackendTaskLine({
    timestamp: "07-29 11:00",
    color: "蓝",
    state: "pending",
    subject: "Name51",
    action: "配置IP",
    router: 1,
    name: "Name51",
    currentIp: "",
    targetIp: "27.18.13.227",
    originalInventoryStatus: "备用",
  });
  const task = parseBackendTaskLine(line);
  assert.equal(task.taskType, "route-config");
  assert.equal(task.phone, "");
  assert.equal(task.targetIp, "27.18.13.227");
  assert.match(backendInstruction(task).instruction, /后台IP配置为27\.18\.13\.227/);
});

test("普通台账修改使用蓝待确认并由已确认事件关闭", () => {
  const pending = buildBackendTaskLine({
    timestamp: "07-29 12:00",
    color: "蓝",
    state: "pending",
    pendingType: "confirmation",
    subject: "Name9",
    action: "台账修改",
    router: 2,
    name: "Name9",
    currentIp: "1.1.1.1",
    targetIp: "2.2.2.2",
    result: "变更 代理IP",
  });
  const confirmed = buildBackendTaskLine({
    timestamp: "07-29 12:30",
    color: "蓝",
    state: "confirmed",
    pendingType: "confirmation",
    subject: "Name9",
    action: "台账修改",
    router: 2,
    name: "Name9",
    currentIp: "1.1.1.1",
    targetIp: "2.2.2.2",
    result: "用户确认",
  });
  const pendingTask = parseBackendTaskLine(pending);
  assert.equal(pendingTask.taskType, "ledger-change");
  assert.equal(pendingTask.pendingType, "confirmation");
  assert.equal(activeBackendTasks(`${pending}\n${confirmed}`).length, 0);
  assert.match(backendInstruction(pendingTask).completionCondition, /台账修改已确认/);
});

test("软路由3任务按Name1至Name60解析", () => {
  const line = buildBackendTaskLine({
    timestamp: "07-31 09:00",
    color: "蓝",
    state: "pending",
    subject: "L8",
    action: "加号",
    router: 3,
    name: "Name60",
    targetIp: "3.3.3.3",
  });
  const task = parseBackendTaskLine(line);
  assert.equal(task.router, 3);
  assert.equal(task.name, "Name60");
  assert.equal(task.phone, "L8");
});

test("清色后只删除本次闭环任务行", () => {
  const pending = "07-31 09:00｜蓝待后台｜L8加号｜软路由3-Name6｜IP 3.3.3.3";
  const completed = "07-31 09:30｜蓝已完成｜L8加号｜软路由3-Name6｜IP 3.3.3.3｜用户确认";
  const offboard = "07-30 18:00｜L7封禁下号｜IP 2.2.2.2｜剩余无";
  const other = "07-31 09:10｜蓝待后台｜L9加号｜软路由3-Name6｜IP 3.3.3.3";
  const cleaned = removeExactNoteLines(
    [offboard, pending, other, completed].join("\n"),
    [pending, completed],
  );
  assert.equal(cleaned, [offboard, other].join("\n"));
});

test("清色后删除同一任务的下号、换IP和结算历史", () => {
  const firstPending = buildBackendTaskLine({
    timestamp: "07-31 09:00",
    color: "红",
    state: "pending",
    subject: "Name6",
    action: "换IP",
    router: 2,
    name: "Name6",
    phone: "L6",
    currentIp: "1.1.1.2",
    targetIp: "1.1.1.2",
  });
  const replacement = buildBackendTaskLine({
    timestamp: "07-31 09:10",
    color: "红",
    state: "pending",
    subject: "Name6",
    action: "换IP",
    router: 2,
    name: "Name6",
    currentIp: "1.1.1.2",
    targetIp: "2.2.2.2",
  });
  const completed = buildBackendTaskLine({
    timestamp: "07-31 09:30",
    color: "红",
    state: "completed",
    subject: "Name6",
    router: 2,
    name: "Name6",
    currentIp: "1.1.1.2",
    targetIp: "2.2.2.2",
    result: "用户确认",
  });
  const offboard = "07-31 08:55｜L6封禁下号｜IP 1.1.1.2｜剩余L7";
  const other = "07-31 09:05｜蓝待后台｜L8加号｜软路由2-Name7｜IP 3.3.3.3";
  const task = parseBackendTaskLine(replacement);
  const cleaned = removeClosedTaskHistory(
    [offboard, firstPending, replacement, other, completed].join("\n"),
    task,
    [completed],
  );
  assert.equal(cleaned, other);
});

test("IP闭环后只保留人工备注、活动待办和当前累计次数", () => {
  const manual = "J5、J6｜手机未找到/账号已不能使用";
  const closedRed = "07-31 09:00｜L6封禁下号｜累计3次｜红待换";
  const resolvedRed = "07-31 09:30｜警示已处理｜累计3次｜解除红";
  const activeYellow = "07-31 10:00｜IP标黄 速度慢｜累计3次｜黄可用";
  const note = [
    manual,
    "07-29 10:00｜次数起点｜累计2次｜历史待核验",
    closedRed,
    resolvedRed,
    activeYellow,
  ].join("\n");
  const cleaned = compactInventoryStateNote(note, {
    count: 3,
    historicalPending: false,
    activeLines: [activeYellow],
  });
  assert.equal(cleaned, [manual, activeYellow, "累计3次"].join("\n"));
});

test("后台导出只接纳Name1至Name60并报告范围外配置", () => {
  const rows = Array.from({ length: 250 }, (_, index) => ({
    id: `Name${index + 1}`,
    proxy: index === 60 ? "6.6.6.6" : "",
  }));
  const result = partitionBackendRows(rows, "软路由3后台");
  assert.equal(result.rows.length, 60);
  assert.equal(result.ignoredBackendRows.length, 189);
  assert.deepEqual(
    result.outOfScopeConfiguredNames.map((row) => row.id),
    ["Name61"],
  );
});
