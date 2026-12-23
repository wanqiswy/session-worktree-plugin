# AI 需求自动巡检台（Antigravity 自动化插件安装包 v2.2.0）

本安装包整合了 **「AI 需求自动巡检台」主插件（`session-worktree` v2.2.0）** 与 **定时巡检任务（`session-worktree-auto-runner` Sidecar）**，零第三方 npm 依赖，解压即可一键安装或无损覆盖升级。

## v2.2.0 更新亮点

1. **接入 DevCollab 双源巡检（表格 + DevCollab 融合）**：
   - 支持同步你在 DevCollab 名下的活跃任务与缺陷（自动跳过 `retest` 待复测缺陷），并与本地/线上排期表自动去重合并。
   - **优先复用原需求分支**：自动通过表格全量未标色分支字典、文档链接、需求/缺陷语义及本地近期 commit 精准定位原需求分支，直接在原分支上改，绝不乱建野分支。
2. **历史 Bug 自动建分支 + 无损回写本地 Excel 表格**：
   - 非当前未上线需求引发的历史 Bug，按 `<分支前缀>V<禅道ID>`（无禅道 ID 时回退 `<分支前缀><DevCollab编号>`）建分支，并在派发时自动无损追加一行到本地 `.xlsx` 对应工作表末尾。
   - 纯原生 OOXML 增量插入，**100% 保留原有已上线标色、样式与超链接**，自动按分支名去重；若本地 Excel 正打开占用文件，安全提示跳过绝不损表（关闭表格后可在面板点「回写表格」补写）。
3. **审阅台 UI 与闭环升级**：
   - 新增 **「同步 DevCollab」**、**「立即双源巡检」**、任务卡片 **「编辑」**（随时改分支名 / 补录后端联调文档 / 标记历史 Bug）与 **「回写表格」** 按钮。
   - 关联 DevCollab 的任务本地 `git commit` 进入 `review` 后，自动调用 `log_operation` 回写实现摘要与改动文件（不擅自修改线上任务状态、不自动 push）。

## 包含内容

```text
session-worktree-plugin/
├── install-windows.bat                          # Windows 双击一键安装/覆盖升级
├── install-macos-linux.sh                       # macOS / Linux 一键安装/覆盖升级
├── install.mjs                                  # 跨平台零依赖安装向导（自动保留既有 config.json）
├── plugins/session-worktree/                    # 主插件（MCP App 审阅台 + 零依赖 Excel 读写器 + Skill）
└── sidecars/session-worktree-auto-runner/       # 工作日 00:00 / 12:00 双源定时巡检配置
```

## 一行命令在线安装 / 更新（推荐）

无需手动下载解压，自动拉取最新 Release 并保留已有 `config.json` 个人配置：

### Windows (PowerShell)
```powershell
irm https://raw.githubusercontent.com/wanqiswy/session-worktree-plugin/main/update.js | node
```

### macOS / Linux / Git Bash
```bash
curl -fsSL https://raw.githubusercontent.com/wanqiswy/session-worktree-plugin/main/update.js | node
```

## 离线压缩包安装 / 覆盖升级

### Windows
1. 解压压缩包到任意文件夹。
2. 双击运行 **`install-windows.bat`**（或在终端执行 `node install.mjs`）。
3. **已有老版本直接升级**：所有提示直接一路回车即可，脚本会**自动保留你原有的 `config.json` 个人配置**并无损合并新字段（`devcollabEnabled` / `autoWriteBackSheet` / `devcollabProjectRepoMap`）。

### macOS / Linux
```bash
bash install-macos-linux.sh
```

## 启用 DevCollab MCP（可选，推荐）

如需使用 DevCollab 双源同步与操作日志回写，请先在 `~/.gemini/config/mcp_config.json` 的 `mcpServers` 中加入（将 Token 替换为你个人在 DevCollab 平台申请的令牌）：

```json
"devcollab": {
  "serverUrl": "https://<your-devcollab-host>/mcp",
  "headers": {
    "Authorization": "Bearer <你的个人DevCollab_Token>"
  }
}
```

## 升级后生效步骤

1. 在 Antigravity 侧边栏 **Plugins > Installed > MCP Servers** 中重启 `session-worktree_worktree`（或重启/新开对话）。
2. 打开 **「AI 需求自动巡检台 -> 巡检与设置」**，确认 **启用 DevCollab 双源同步** 与 **历史 Bug 自动回写本地表格** 开关状态。
3. 定时巡检可在 **Automations** 面板查看或点击 **Run Now** 立即试跑。

## 前置环境要求

- **Node.js >= 18**（全零外部依赖）
- **Git**（需已配置好目标仓库的拉取权限）
- **飞书 MCP / DevCollab MCP（按需配置）**：本安装包不包含任何个人密钥或个人路径
