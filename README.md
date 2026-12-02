# 软路由与账号台账

2026-12-02 发布快照，插件版本 0.2.1。Skill 标识为 `manage-soft-router-ledgers`。

维护软路由、IP库存、手机账号三表，联动业务总表与抖音账号监看表。内置五张空白底表，支持批量更新、归档、操作交接和完成回告后的精准消色。

## 安装

把本仓库链接交给 Codex，明确要求安装或更新 `soft-router-ledger` 插件；先检查同名版本，避免重复安装。也可以仅安装 `plugins/soft-router-ledger/skills/manage-soft-router-ledgers/` 整个 Skill 目录。

插件市场入口为 `.agents/plugins/marketplace.json`，插件位于 `plugins/soft-router-ledger/`。安装后刷新技能或重新打开对话。

使用示例：

```text
使用软路由与账号台账 Skill，读取工作区最新完整归档和业务总表，只检查当前状态，不修改文件。
```

运行依赖由 Codex 的 `load_workspace_dependencies` 提供。新电脑按实际环境定位 Node.js、Python 和表格依赖，不能照抄旧电脑路径。执行入口、命令及验证方法见 Skill 的 [快速执行说明](plugins/soft-router-ledger/skills/manage-soft-router-ledgers/references/fast-workflow.md)。

## 内容与更新

仓库保存 Skill、支持规则、代码、测试和 `assets/templates/` 内五张空白底表，不保存实际台账、账号、IP、凭据、后台导出或设备配置。

同一批更新生成一份完整归档，完成回告后在当前对应版本结算；日常查询不自动创建归档。准确流程以 [SKILL.md](plugins/soft-router-ledger/skills/manage-soft-router-ledgers/SKILL.md) 为准。

仓库更新后按新提交重新安装或更新插件，再刷新会话。不要用仓库空模板替换已有业务台账。

## 0.2.1 更新

同步本机最新底表与保存脚本：按可见内容自动换行并调整必要行高，保留已有较大行高、截图空间和任务颜色；业务总表手机编号列至少 12 字符宽。更新四张空白底表和统一底表契约，新增文字布局辅助模块。
