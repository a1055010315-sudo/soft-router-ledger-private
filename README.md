# 软路由IP账号台账私人插件

这是`soft-router-ledger`的私人GitHub仓库，用于在授权同事之间安装和更新“软路由IP账号台账”Codex插件。

## 安全范围

- 仓库只包含插件、Skill、规则、脚本和测试。
- 不包含正式Excel台账、IP库存、账号、密码或后台导出。
- `.gitignore`会阻止常见Excel、CSV、ZIP和台账目录被提交。

## 同事安装

前提：仓库所有者已经把同事的GitHub账号加入本私有仓库。

1. 安装并登录GitHub CLI：

   ```powershell
   winget install --id GitHub.cli -e
   gh auth login
   ```

2. 克隆私人仓库：

   ```powershell
   gh repo clone a1055010315-sudo/soft-router-ledger-private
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
