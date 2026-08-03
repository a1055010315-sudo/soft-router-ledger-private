# 软路由IP账号台账插件

这是`soft-router-ledger`的公开GitHub仓库，用于安装和更新“软路由IP账号台账”Codex插件。

## 最简单的安装方式

把本仓库链接发给同事。让同事在Windows版Codex中新建任务并输入：

```text
请从公开仓库 https://github.com/a1055010315-sudo/soft-router-ledger-private 安装soft-router-ledger插件。请克隆仓库，把仓库根目录注册为Codex插件市场，安装soft-router-ledger@soft-router-ledger-private，验证成功后告诉我，并提醒我新建任务使用。
```

安装完成后，新建任务并输入：

```text
使用软路由IP账号台账插件，读取工作区最新三张表，先检查，不修改。
```

## 安全范围

- 仓库只包含插件、Skill、规则、脚本和测试。
- 不包含正式Excel台账、IP库存、账号、密码或后台导出。
- `.gitignore`会阻止常见Excel、CSV、ZIP和台账目录被提交。

## 同事安装

1. 安装Git：

   ```powershell
   winget install --id Git.Git -e
   ```

2. 克隆公开仓库：

   ```powershell
   git clone https://github.com/a1055010315-sudo/soft-router-ledger-private.git
   ```

3. 把克隆目录注册为Codex插件市场，并安装插件：

   ```powershell
   codex plugin marketplace add <克隆后的soft-router-ledger-private绝对路径>
   codex plugin add soft-router-ledger@soft-router-ledger-private
   ```

4. 重启Codex并新建任务，输入：

   ```text
   使用软路由IP账号台账插件，读取工作区最新三张表，先检查，不修改。
   ```

## 更新

仓库更新后，同事在本地克隆目录执行`git pull`，然后重新安装插件并新建任务，使Codex载入新版本。
