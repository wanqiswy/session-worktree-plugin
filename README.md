# AI 需求自动巡检台（Antigravity 自动化插件安装包 v2.3.2）

本安装包整合了 **「AI 需求自动巡检台」主插件（`session-worktree` v2.3.2）** 与 **定时巡检任务（`session-worktree-auto-runner` Sidecar）**，零第三方 npm 依赖，支持**面板内一键在线更新**、命令行更新或离线解压无损覆盖升级。

## v2.3.2 更新说明（在 v2.3.1 基础上新增）
- **面板顶栏内置一键检查与在线更新**：
  - 顶栏新增当前版本号展示与常驻「检查更新」按钮，面板打开时静默检测远端新版本，有新版自动高亮为 `🆕 更新 vX.Y.Z`。
  - 新增 MCP 工具 `check_plugin_update` / `apply_plugin_update`，点击弹窗「立即更新」即可从 GitHub Release 自动拉取最新包（直连失败自动切国内镜像 `ghfast.top` 兜底），调用 `install.mjs --non-interactive` 无损保留 `config.json` 与 `data/state.json`，从此无需再切终端手动执行更新命令。
  - 更新完成后自动比对服务端是否变动，在顶栏给出清晰重载提示，且支持随时一键「强制重新安装」。
- **直连发布流水线**：`publish_and_retest` 升级支持工作台后台直连执行 `git push → glab mr / 合并 test → Jenkins 构建轮询` 与实时进度上报。

## v2.3.1 更新说明（在 v2.3.0 基础上新增）
- **DevCollab 任务编号自动推导分支名**：同步 DevCollab 待办（如 `P1009-59-T3`、`P1009-61-T3`）未命中表格已有分支时，自动去掉末尾 `-T<数字>` 按 `<branchPrefix><需求编号>` 生成分支名（如 `dev-yourname-P1009-59`），无需手工逐条点编辑填分支。
- **DevCollab 新任务建分支自动无损回写本地表格**：不再局限于历史 Bug，所有未入表的 DevCollab 新研发任务在一键派发或「仅建分支」时都会自动无损追加一行到本地 Excel 对应工作表末尾（也可随时点卡片「回写表格」补写）。

## v2.3.0 更新说明

### 1. 打通「审阅 → 合并 test → Jenkins 构建 → DevCollab 自动复测」完整闭环
- 新增 MCP 工具 `publish_and_retest` 与审阅台卡片 **「🚀 发布 test & 复测」** 按钮：审阅通过后一键串联「校验干净 → 推送分支 → `npm run mr` 合入 `test`（遇冲突自动基于 `origin/test` 建临时分支智能解冲突）→ Jenkins 构建轮询 → 全量关联缺陷回传 `log_operation` + `update_defect_state(submit_retest)`」。
- 新增 **DevCollab 缺陷状态自动流转策略（`devcollabAutoStatus`）** 配置：支持 `start_only`（默认，开始修缺陷自动标修复中、审阅后一键提交复测）、`auto_retest`（全自动发布并提交复测）、`log_only`（仅写日志）。

### 2. 队列稳定性与并发数据安全全面加固
- **同分支多缺陷无损合并**：新增 `devcollabItems[]` 数组字段，同一原需求分支挂多个 DevCollab 缺陷时不再互相覆盖，卡片完整展示全部缺陷徽章，发布复测时一次性逐条回传。
- **自动接力逻辑修复**：严格过滤 `source !== 'devcollab'` 与非空 `branchName`，杜绝偷跑待确认 DevCollab 待办或单条异常卡死整条队列。
- **僵尸 `running` 任务自动回收**：新增 `reconcileRunningTasks()`，支持会话存活探测 + 可配超时回收（默认 90 分钟自动释放并发槽）。
- **`state.json` 并发锁与原子写盘**：新增跨进程文件锁 + 临时文件原子替换；遇损坏 JSON 自动备份为 `.corrupt` 不再静默清空队列。

### 3. Worktree 分支同步、托管自测与 Excel 边界修复
- **复用远端已有分支不丢代码**：挂载 Worktree 前先 `git fetch` 同步目标分支，本地无但远端已有时自动 `--track` 检出，本地落后时安全 `--ff-only` 对齐。
- **消除依赖克隆竞态 & 统一托管端口**：派发等待 `node_modules` 硬链预算提升至 15 秒；后台自测统一要求使用 `start_worktree_dev` / `stop_worktree_dev` 托管端口，避免抢占 8443 或遗留孤儿进程。
- **Excel 解析与无损回写精准化**：标色判定收紧为「行级标色或核心列（分支名称/需求说明/上线时间）标色」，备注列标黄不再误判已上线；回写改为按「最后非空有效行 + 1」插入，跳过表尾空样式行并支持写入 `是否纯前端` 列。

### 4. 单一事实源、多仓库权限自动同步与 UI 补齐
- 巡检指令收口到服务端唯一模板 `buildPatrolPrompt()`，`save_config` 时自动同步更新 `sidecar.json` 的 Cron、巡检指令、多仓库 `workspace_uris` 与全部 `access_grants`（含 `update_defect_state` / `remark_defect` / `npm` / `python`），修复单表 `sheetUrl` 覆写多表 `sheetUrls` 的问题。
- 设置页补齐 ERP/WMS/PDA 多仓库路径、多表格路径、状态流转策略与超时回收配置；新增/编辑弹窗补齐「纯前端」复选框与「所属仓库」字段；粘贴导入支持解析「是否纯前端」列。

## 一行命令在线安装 / 更新（推荐）

无需手动下载解压，自动拉取最新 Release 并**无损保留**已有 `config.json` 个人配置：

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
1. 解压压缩包到任意文件夹，双击运行 **`install-windows.bat`**（或执行 `node install.mjs`）。
2. 老版本升级一路回车即可，自动保留原有 `config.json` 个人配置并无损合并新字段。

### macOS / Linux
```bash
bash install-macos-linux.sh
```

## 升级后生效步骤

1. 在 Antigravity 的 **MCP Servers** 面板重启 `session-worktree_worktree`（或重启客户端 / 新开对话）。
2. 打开 **「AI 需求自动巡检台 -> 巡检与设置」**，核对 ERP / WMS / PDA 多仓库路径与 **DevCollab 缺陷状态自动流转策略**，点击 **保存配置** 即可自动同步定时巡检权限。
3. 如需启用 `🚀 发布 test & 复测`，请确认已在项目根目录配置 `.jenkins.local.json` 及在 Antigravity 刷新最新 `devcollab` MCP。
