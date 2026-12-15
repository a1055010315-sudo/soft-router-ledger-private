# 软路由与账号台账

2026-12-15 发布，插件版本 0.4.0。Skill 标识为 `manage-soft-router-ledgers`。

维护软路由、IP库存、手机账号三表，联动业务总表与抖音、小红书账号监看表。内置五张空白底表，支持批量更新、归档、操作交接和完成回告后的精准消色。

## 安装

把本仓库链接交给 Codex，明确要求安装或更新 `soft-router-ledger` 插件；先检查同名版本，避免重复安装。也可以仅安装 `plugins/soft-router-ledger/skills/manage-soft-router-ledgers/` 整个 Skill 目录。

插件市场入口为 `.agents/plugins/marketplace.json`，插件位于 `plugins/soft-router-ledger/`。安装后刷新技能或重新打开对话。

使用示例：

```text
使用软路由与账号台账 Skill，读取工作区最新完整归档和业务总表，只检查当前状态，不修改文件。
```

使用 Python 3.10 或更高版本、openpyxl 3.1 或更高版本、lxml、Pillow 和系统时区数据。保留 Node.js 入口，可通过 `CODEX_WORKSPACE_PYTHON` 指定 Python。安装后可在 Skill 目录运行 `python -B -m unittest discover -s scripts/tests -v` 做隔离测试。

## 0.4.0 更新

- 手机账号对应表增加实名状态。业务总表保留 11 列，按业务汇总小红书账号的实名状态和地区。代理凭据仅保留在 IP 库存表。
- 账号监看表按平台和 ID 对应资料。同一手机的抖音与小红书分行显示，支持主页截图、近五条作品数据、互动均值、违规情况和自动更新判断。
- 使用 `audit --full` 核对手动修改，`sync-views --dry-run` 预演跨表同步。只更新照片、作品表现、推流和发布日期时原地保存，基础三表实质变更时每批归档一次。
- [五表联动与日常监看](plugins/soft-router-ledger/skills/manage-soft-router-ledgers/references/daily.md) 说明了数据来源、采集方式和冲突处理。此次升级保留上版的使用历史与待办。

## 0.3.0 更新

- 按平台和账号 ID 记录 IP 与槽位使用次数。历史从启用新版开始累计，旧归档只提供操作摘要。
- 批量变更一次归档，归档文件夹只保留三表。根目录统一保存操作记录和待办，支持跨对话回告。
- 更新五张空白模板，区分故障和停用。核对后台导出时按证据同步，无关字段和未解决事项继续保留。

## 从旧版升级

保留现有台账，先阅读[命令与验收](plugins/soft-router-ledger/skills/manage-soft-router-ledgers/references/fast-workflow.md)。在 Skill 目录运行 `python -B scripts/ledger.py migrate-layout --root "台账目录" --dry-run`，将路径替换为现有台账目录。核对预演结果后再正式迁移。已有台账不要重新初始化，也不要用空白模板覆盖。

## 内容与更新

仓库保存 Skill、支持规则、代码、测试和 `assets/templates/` 内五张空白底表，不保存实际台账、账号、IP、凭据、后台导出或设备配置。

基础三表变更每批生成一份归档，完成回告后在当前对应版本结算。日常查询只读。准确流程以 [SKILL.md](plugins/soft-router-ledger/skills/manage-soft-router-ledgers/SKILL.md) 为准。

仓库更新后按新提交重新安装或更新插件，再刷新会话。不要用仓库空模板替换已有业务台账。

## 0.2.1 更新

同步本机最新底表与保存脚本：按可见内容自动换行并调整必要行高，保留已有较大行高、截图空间和任务颜色；业务总表手机编号列至少 12 字符宽。更新四张空白底表和统一底表契约，新增文字布局辅助模块。
