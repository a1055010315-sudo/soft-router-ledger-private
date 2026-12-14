# 命令与验收

使用 Codex 工作区 Python 3.10+、openpyxl 3.1+、lxml 和系统时区数据。先定位已提供的运行环境，不改全局环境。可直接 `python -B scripts/ledger.py help`，也可通过原入口 `node scripts/run-ledger.mjs help` 调用。Node 优先使用 `CODEX_WORKSPACE_PYTHON`。以下均以 Python 入口说明，运行前切到 Skill 目录或使用绝对脚本路径。

每条命令传 `--root <台账目录>`。写操作可加 `--dry-run`，只在临时副本回读，不发布。`--full` 扩为全量。`--confirm` 只用于已收到用户完成回告或取得有效验收证据的事项。只有真实交付并回读成功才能报告已完成。

## 第一次和跨版本

- 空目录使用 `init --root <空目录>`。现有五表先 `migrate-layout --dry-run` 核查，通过后同命令去掉预演参数。可选 `--import-notes` 一次性将旧归档操作摘要并入根目录操作记录，只用于查阅，不补算次数。旧版有活动机器任务时先核对解决，不能直接清空。迁移后只读最新完整三表与根目录文件。
- 默认配置在 `config/default.json`。用 `--config <用户 JSON 文件>` 覆盖同名顶层配置，覆盖一个映射时要提供该映射的全部条目。每次沿用同一配置。配置变更先预演再用 migrate-layout。可扩页及增加路由和容量，禁止直接删现用分页或缩减容量。AP 范围为闭区间。
- 维护提示采用当前调用的本机日期，默认上海时区。每次 `list-backend-tasks` 也会计算最新到期提醒；仅查不写。`audit` 给出数量、异常、待办和是否需要写回。`sync-tasks` 在用户要求时把普通待办的修改和到期提醒原地落盘。`task --id 编号 --text 内容 [--kind 暂缓]`，`close-task --id manual:编号 --confirm`。受管事项用对应业务命令结清。

## 日常

- `query-phone --phone 编号 [--business 业务]`，`history --ip 地址`，或使用 `--router 路由编号 --name Name编号`、`--wifi 名称`、`--mac 地址`。`recommend-add-account --business 业务 [--region 地区]` 分列未配置和需核对原配置的线路。给用户摘要时同时提示使用历史和期限。
- `batch --entries-file 文件` 一次提交 JSON 数组，每项是 `{"command":"命令","options":{"phone":"完整编号"}}`。参数键去掉 `--`，保留中间连字符，布尔值用 JSON 的 true 或 false。`--request-id` 唯一标识同一批，重复请求不重复入账。敏感原料用本机受限文件，不把密码写入日志。
- `add-ips-to-inventory --platform 小红书 --entries-file 文本` 每行 `地址|端口|用户名|密码|YYYY-MM-DD HH:mm:ss|地区`。无地区记待核实。`stage-ips-to-empty-names --targets 软路由3-Name31 --entries-file 文本` 仅预登记。
- `add-account --business 家居 --phone J1 --router 3 --ap AP2 --name Name1 --ip 地址 --fields '{"小红书账号":"昵称\nID"}'`，可传 `--wifi` 和 `--mac` 记录已知配置。确有共用授权才传 `--share`。已完成上号可传 `--confirm`，否则蓝标等待。`complete-backend-task --phone J1 --confirm`，取消预登记用 `cancel-add-task --phone J1 --confirm`。不执行真实登录。
- `update-phone-fields --phone 编号 --fields JSON` 处理普通资料和第二平台。`update-master-fields` 更新总表状态或推流，保留日期用简写字段名如「抖音状态」。指定完整字段如「小红书状态/上次更新日期」时给出整格内容。`change-phone-id --phone 旧编号 --new-phone 新编号`。手机编号使用字符串，换号前处理本机未完成任务。
- `offboard-account --phone 编号 --reason 掉线|封禁|消耗`。单平台下号带 `--platform 抖音|小红书`。只清指定平台时保留同机其他账号。涉及封禁共用风险需先明确影响范围。`confirm-release --router 编号 --name Name编号 --proxy-cleared --confirm`，同时确认无线关闭再加 `--wifi-closed`。
- `replace-ip --router 编号 --name Name编号 --new-ip 地址`。已配置的备用线必须提供 `--from-router`、`--from-name` 及原槽实际撤下回告 `--source-cleared`，按实际可加 `--from-ap`、`--wifi-closed`。已确认旧线正常才传 `--keep-ip`。跨地区须有用户确认并传 `--allow-region-change`。换线验收用 `complete-backend-task --router 编号 --name Name编号 --confirm`。`move-slot --phone 编号 --to-router 编号 --to-name Name编号 [--to-ap AP2]`，确认用 `confirm-route-change`。同一 IP 随手机迁到新空槽时传 `--ip 原地址 --source-cleared`，必须确认原槽已撤下且无共用。停用槽已撤代理、关无线并验收后，用 `confirm-risk-retired --router 编号 --name Name编号 --proxy-cleared --wifi-closed --confirm` 结清清理任务，保留停用历史。真实配置仍由用户或经授权的后台操作完成。
- `fault-ip --ip 地址 --reason 现象`，`complete-backend-task --ip 地址 --repaired --confirm`。`supplier-replace --ip 原地址 --entries-file 单条新资料`，必须先核清原绑定。`extend-expiry --ip 地址 --until 'YYYY-MM-DD HH:mm:ss'` 或 `--days 30 --request-id 批次号`。`remove-ip --ip 地址 --confirm` 仅用于用户明确出库，无占用和预留。不得擅自清空历史。
- `compare-backend` 只读，`sync-backend` 同步证据。输入 `--backend-route2 文件` 等全局编号 CSV/XLSX（ID、代理IP，可有 SSID、MAC），或 `--entries-file 文件` 提供经核实的 JSON 数组。例 `[ {"router":3,"ap":"AP2","name":"Name1","ip":"192.0.2.1","wifi":"示例","tested":true,"region":"武汉"} ]`。缺字段不覆盖，明确空代理用空字符串，开关 `enabled` 用布尔值。新线需测通和地区证据。只对照、无变化或有冲突不覆盖。`mark-route-row` 仅标待核。`settle-colors --all --confirm` 只在用户明确批量确认且无实操待办时使用。

## 检验

运行 `python -B scripts/tests/test_ledger.py`，只用隔离目录。测试涉及写锁、失败回滚、按平台去重、组合恢复、下号、迁槽、故障、续费、历史独立性、跨会话待办等。日常不反复生成预览。变更模板时额外验收字号、换行、行高、颜色、合并、公式和截图。发布前验证敏感资料不在模板、脚本、测试或日志内。
