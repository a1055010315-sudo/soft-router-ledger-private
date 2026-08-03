---
name: manage-soft-router-ledgers
description: Safely query, stage, reconcile, verify, and report the user's three Excel ledgers for 软路由1、软路由2、软路由3 Name bindings, IP inventory, and phone-to-Xiaohongshu/Douyin accounts. Use when Codex needs to process 软路由台账、IP库存表、手机账号对应表或软路由后台“用户数据表.xls”导出，批量新增IP、配置空Name、查询手机IP和地区，按“先改台账—标色—人工处理/用户确认—清色并删除闭环备注”处理软路由所有修改、加号、封禁/掉线下号、换IP、红黄蓝待办、累计IP上号次数、有效期顺延、后台核验、三表同时间戳版本或操作汇报。
---

# 软路由IP账号台账

把三张工作簿视为同一版本包。查询只读；正式写入永不覆盖旧版，任意一表变化都生成三份同时间戳副本。

## 开始前

1. 读取 [references/ledger-contract.md](references/ledger-contract.md)。
2. 执行加号、下号、换IP、后台待办、同步或有效期操作时，再读取 [references/operation-flows.md](references/operation-flows.md)。
3. 使用 `spreadsheets:Spreadsheets` Skill和其指定的 `@oai/artifact-tool` 环境。
4. 默认从工作区 `软路由IP账号台账` 中最新的完整 `YYYYMMDD_HHmm` 版本读取。
5. 未经用户明确要求，不修改正式台账；测试只使用当前用户桌面的`skill检验`文件夹或系统临时副本，不依赖固定Windows用户名。

## 核心闭环

所有软路由台账修改统一执行：

`修改台账 → 写临时操作备注 → 整行A:H标色 → 返回待办指引 → 用户回告完成/确认 → 结算状态/次数 → 清色并删除该任务全部日志`

- 蓝待后台：加号或空Name配置IP已预登记，等待人工配置后台或让手机接入Name。
- 蓝待确认：其他软路由台账修改等待用户确认；确认前不得清蓝。
- 红色：封禁、污染或明确待换IP。
- 黄色：掉线或IP质量待观察，可选择保留或换IP。
- 结构红、人工红独立存在，不能用后台完成命令清除。
- IP新增或普通库存修改不标蓝；库存原有红黄风险标记继续保留。
- 有效期顺延、次数核准和只读查询不产生软路由修改色。
- 颜色优先级固定为：结构红 > 风险红 > 观察黄 > 修改蓝 > 正常。

颜色只是显示；H列“操作备注”、手机备注和IP备注中的活动事件才是待办来源。任务活动期间保留事件；完成、确认或取消并清色后，删除该任务在H列、手机备注和IP备注中的全部操作日志，不保留已完成历史。IP库存只保留`累计N次`、`历史待核验`等当前计算状态、人工备注和其他仍活动的待办。

## 不可破坏的约束

- 每个Name只能有一个IP，同一IP只能对应一个Name；重复IP冻结相关加号和换入。
- 手机账号三个业务分页统一使用`手机编号、设备型号、地区、小红书账号、小红书状态、抖音账号、抖音状态、备注`；地区必须与手机当前唯一Name所用IP在库存中的地区一致。
- 手机账号表不写封禁/异常状态，不使用红黄；该表的蓝色只用于手机加号待后台。
- 下号删除软路由手机编号并清空手机账号行A:H，不物理删除Excel行。
- 加号或下号后，任一手机业务页空白格式行少于3行时补到10行。
- H列固定为“操作备注”，仅暂存活动待办和处理期间的下号/换IP说明；完成、确认或取消并清色后，精准删除本次任务的待办、下号、换IP及结算日志，只保留同格其他未完成任务。
- 任意软路由A:H数据或受管样式变化都必须有对应颜色事件；完成、确认、取消和清色属于结算动作，不得反向生成新蓝色待办。
- 每个IP最多2个家居/小红书调查号；现有3号配置保留但不得继续加号。
- 加号成功次数只在用户回告后台完成后增加；预登记和取消不增加。
- 红色或冲突IP不得加号；黄色IP必须再次确认。
- 后台导出默认只核验差异，不覆盖台账，也不自动清色。
- 新IP不在库存、手机多重绑定、库存重复或目标IP被占用时停止写入并报告。

## 确定性脚本

使用 [scripts/ledger_tool.mjs](scripts/ledger_tool.mjs)，不要重写一次性脚本。

1. 调用 `load_workspace_dependencies` 获取Node和`node_modules`绝对路径。
2. 在持久 `node_repl` 中只导入脚本一次，调用导出的 `run(args)`。
3. 日常写命令内部已做必要预检，不要先重复运行完整`audit`。
4. 写命令会导出三表、重新导入、扫描公式并定向渲染；直接使用返回的`verification`。
5. 只有用户要求完整复核、结构变化或结果异常时运行`audit --render`。

常用入口：

```js
await tool.run(["query-phone", "--root", "<台账根目录>", "--phone", "L6"]);
await tool.run(["sync-phone-regions", "--root", "<台账根目录>"]);
await tool.run(["add-ips-to-inventory", "--root", "<台账根目录>", "--entries", "<IP|端口|用户名|密码|到期时间[|地区]，可多行>", "--confirm"]);
await tool.run(["stage-ips-to-empty-names", "--root", "<台账根目录>", "--entries", "<多行IP资料>", "--targets", "软路由1-Name51,软路由1-Name52", "--confirm"]);
await tool.run(["recommend-add-account", "--root", "<台账根目录>", "--phone", "L8"]);
await tool.run(["add-account", "--root", "<台账根目录>", "--phone", "L8", "--router", "2", "--name", "Name6", "--ip", "<IP>", "--confirm"]);
await tool.run(["offboard-account", "--root", "<台账根目录>", "--phone", "L6", "--reason", "封禁"]);
await tool.run(["replace-ip", "--root", "<台账根目录>", "--router", "2", "--name", "Name6", "--new-ip", "<IP>", "--confirm-group"]);
await tool.run(["list-backend-tasks", "--root", "<台账根目录>"]);
await tool.run(["complete-backend-task", "--root", "<台账根目录>", "--phone", "L8", "--confirm"]);
await tool.run(["complete-backend-task", "--root", "<台账根目录>", "--router", "1", "--name", "Name51", "--level", "蓝", "--confirm"]);
await tool.run(["confirm-route-change", "--root", "<台账根目录>", "--router", "1", "--name", "Name51", "--confirm"]);
await tool.run(["complete-backend-task", "--root", "<台账根目录>", "--router", "2", "--name", "Name6", "--level", "红", "--confirm"]);
await tool.run(["complete-backend-task", "--root", "<台账根目录>", "--router", "1", "--name", "Name12", "--level", "黄", "--keep-ip", "--confirm"]);
await tool.run(["cancel-add-task", "--root", "<台账根目录>", "--phone", "L8", "--confirm"]);
await tool.run(["sync-backend", "--root", "<台账根目录>", "--backend-route3", "<软路由3后台导出路径>"]);
await tool.run(["sync-backend", "--root", "<台账根目录>", "--backend-route3", "<软路由3后台导出路径>", "--accept-backend", "--confirm"]);
await tool.run(["extend-expiry", "--root", "<台账根目录>", "--months", "1"]);
```

批量IP资料可使用`--entries`或`--entries-file`，缺少地区时写“待核验”；`stage-ips-to-empty-names`未指定目标时按软路由1、软路由2、软路由3及Name数字升序分配空Name。所有写命令支持`--dry-run`、`--source`和`--timestamp`。后台文件必须用`--backend-route1|2|3`明确关联，避免按文件名猜测。`list-alerts`是`list-backend-tasks`的兼容别名；`ban-account`、`logout-account`是下号兼容入口。`set-backend-status pending`和`--backend-verified`退出日常流程。

## 自然语言映射

- “L8加到软路由2-Name6，先改台账” → 加号预登记并标蓝。
- “手机账号表同步地区” → 按每部手机当前唯一Name回填三个业务分页的地区；旧7列表自动升级为8列。
- “把这批IP加入库存” → 只新增库存，不标蓝。
- “新增IP并配置到空Name” → 库存不标蓝，目标Name整行标蓝待后台。
- “软路由台账这行已修改” → 自动写蓝待确认；用户确认后清蓝。
- “L8后台已经完成” → 完成唯一蓝色任务、累计次数加1并清蓝。
- “L8这次不加了” → 取消蓝色任务，不累计。
- “L6封禁下号” → 删除手机、清账号行、标红并给换IP指引。
- “Name6换成IP x” → 台账登记目标，保持红/黄等待后台。
- “Name6后台已完成” → 结算新旧IP状态并清除对应操作色。
- “黄色IP确认继续用” → 完成黄色观察任务并清黄。
- “清色后删除备注” → 删除本次闭环任务在软路由H列、对应手机备注和IP库存备注中的全部操作日志；不保留下号/换IP/完成历史，只保留其他活动任务、人工备注和IP当前累计次数。
- “读取后台数据核验” → 只报告台账与后台差异。
- “确认以后台为准同步” → 例外执行后台覆盖，必须明确确认。

## 汇报

所有写操作读取并汇报`report`和`timing`：

1. 处理结果及版本变化。
2. 三张表实际变动。
3. `backendInstructions`中的软路由、Name、当前/目标IP、手机、人工动作和回告方式。
4. 未完成颜色、共用号码、库存缺失或冲突。
5. 三份输出工作簿和总耗时。

预演、无变化和失败不得声称生成新版本；失败时明确正式台账未改动。
