---
name: worktree-manage
description: 管理「AI 需求自动巡检台」插件的可视化审阅台、线上/本地需求表格 + DevCollab 双源巡检、原需求分支复用、历史 Bug 无损回写表格与自动派发开发。
---

# AI 需求自动巡检台操作与自动化指南

本插件包含 **可视化控制台（MCP App）** 与 **双源定时巡检闭环（Excel/企微表格 + DevCollab）**（旧版模式一已取消，日常手动并行分支由 Git 插件原生工作树承担）。

## 1. 可视化面板工具（`session-worktree_worktree` MCP）

- **打开主面板（右侧栏/全局）**：调用 `open_worktree_panel`（默认 `initialTab: 'queue'`，支持 `queue` / `settings` / `workspace`）。
- **需求队列与自动派发**：`upsert_tasks`（支持多缺陷同分支无损合并进 `devcollabItems[]` 与 `overwriteEmpty` 编辑）、`update_task_status`、`delete_task`、`dispatch_task`、`publish_and_retest`（一键合并 `test` + Jenkins 构建 + DevCollab 提交复测）、`save_config`（自动同步 Sidecar Cron / 巡检指令 / 多仓库 `workspace_uris` / `access_grants`）、`append_sheet_row`（按最后非空有效行无损回写本地 `.xlsx`）。
- **隔离分支管理与并行预览**：`get_dashboard_state`（含僵尸 `running` 任务自动探活/超时回收与唯一巡检模板 `patrolPrompt`）、`create_or_rename_branch`（复用远端/本地已有分支前先 `fetch` 对齐）、`prepare_worktree_env`、`start_worktree_dev`、`stop_worktree_dev`、`remove_worktree`、`prune_worktrees`、`get_worktree_diff`。

## 2. 双源定时巡检与审阅台流程（工作日 00:00 / 12:00）

### 步骤 A：读取本地/线上表格（建立「未上线分支字典」+ 筛出自动开发项）
1. 读取全部需求表格（合并 `config.sheetUrls` 与 `config.sheetUrl`，按条目类型智能分流）：
   - **本地 Excel 表格（优先，本地 `.xlsx` 文件路径）**：
     - **严禁打开浏览器**，直接运行零依赖解析脚本：`node "{{PARSE_SCRIPT_PATH}}" "<xlsxPath>" --trigger=<config.triggerFlag> --keep`；
     - 脚本默认安全保留原文件，**绝对禁止对用户本地表格传入 `--delete`**；
     - 脚本除输出 `readyTasks` / `waitingApiDocTasks` 外，还会输出全量未标色行索引 `uncoloredIndex` 作为「原需求分支字典」。
   - **线上企微表格（`doc.weixin.qq.com/sheet/...`）**：仅当配置项包含线上链接时，才委派浏览器导出临时 `.xlsx` 并调用 `parse-sheet-xlsx.mjs <临时xlsx路径> --trigger=<config.triggerFlag> --delete`。
   - **飞书多维表格**：直接通过 `feishu` MCP 读取。
   - **自动过滤已上线行**：仅行级标色或核心列（分支名称/需求说明/上线时间）标了背景色的行视为已上线并跳过（备注列局部高亮不再误杀），并自动忽略未命中 `config.repoMap` 或匹配 `config.excludedSheetPattern` 的非目标工作表。

### 步骤 B：同步 DevCollab 活跃工作（复用原需求分支 / 识别历史 Bug）
当 `config.devcollabEnabled !== false` 时执行（若接口异常或未配置 `devcollab` MCP 则跳过，不影响表格巡检）：
1. 调用 `devcollab` 的 `list_my_work(queue="active", limit=50)` 拉取任务与缺陷（自动跳过 `state = "retest"` 待测试复测的缺陷），分别调用 `get_task`+`get_requirement` 或 `get_defect` 读取详情。
2. 仓库映射：按 `config.devcollabProjectRepoMap`（或 `config.repoMap`）映射到对应本地主仓库。
3. **精准匹配原需求分支（3 级定位，绝不乱建野分支）**：
   - ① 文档链接匹配（`prdUrl` / `prototypeUrl` ↔ 表格 `uncoloredIndex.docUrl`）；
   - ② 需求标题 / 缺陷描述语义匹配表格 `uncoloredIndex` 中的未上线行；
   - ③ 兜底核对目标仓库近期 `git for-each-ref` 分支与最新 commit 标题。
4. **分场景定分支**：
   - **命中原需求分支**（无论是研发任务还是当前需求引发的缺陷）：直接绑定该已有 `branchName`，`isHistoricalBug: false`；同一分支关联多个缺陷时分别传入 `devcollabId/devcollabCode`，`upsert_tasks` 自动无损合并进 `devcollabItems[]` 绝不覆盖旧缺陷。
   - **未命中已有分支的新研发任务**（如 `P1009-59-T3`）：自动去掉末尾 `-T<数字>` 取需求编号，按 `config.branchPrefix + 需求编号` 自动生成分支名（如 `dev-yourname-P1009-59`），标记 `sheetSynced: false`；派发或点击「仅建分支」时自动无损回写本地 Excel 表格（可随时点卡片「回写表格」补写）。
   - **历史 Bug**（确认非当前未上线需求分支引发的缺陷）：按 `config.branchPrefix + "V" + 禅道可视化ID`（无禅道 ID 时回退 `config.branchPrefix + DevCollab编号`）设分支名，并标记 `isHistoricalBug: true`、`sheetSynced: false`。
5. 调用 `upsert_tasks` 写入队列：**DevCollab 独立项默认保持 `pending` 不自动派发**，由用户在审阅台确认分支/补填后端联调文档后手动派发。

### 步骤 C：表格达标项自动派发 & 历史 Bug 无损回写表格
1. 仅对表格中满足「未标色 + 触发列 = `config.triggerFlag` +（`apiDocUrl` 非空 **或** `是否纯前端 = 是`）」的 `readyTasks` 自动调用 `dispatch_task`（含“补齐/变更 `apiDocUrl` 时重置为 `pending` 并拉起新后台会话”规则，复用已有分支挂载 Worktree 不新建分支；纯前端任务无需后端联调文档，直接正常开发）。
2. 当用户（或巡检）派发 `isHistoricalBug: true` 的任务建分支且 `config.autoWriteBackSheet !== false` 时，`dispatch_task` 会自动调用 `append-sheet-xlsx.mjs`（亦可通过面板「回写表格」按钮或 `append_sheet_row` 工具手动触发），**纯 OOXML 无损追加一行到本地 Excel 对应工作表末尾**（按 `branchName` 自动去重，100% 保留既有行的标色、样式与超链接；若文件被 Excel 占用锁定则安全提示不损坏原表）。
3. 后台开发会话规范：
   - 优先通过 `devcollab` MCP 读取关联需求正文/验收标准或缺陷详情，配合 `feishu` MCP / `read_file` 阅读接口联调文档（**阅读接口联调文档严禁打开浏览器**）；
   - 关键节点（20% / 55% / 80%）调用 `update_task_status` 上报进度；
   - 浏览器自测必须通过 `start_worktree_dev` 托管启动独立端口并在测试后调用 `stop_worktree_dev` 释放，严禁裸跑 `npm run dev` 抢占 8443；
   - 按 `config.devcollabAutoStatus` 执行状态流转：
     - `start_only`（默认）：开始修缺陷时自动调 `update_defect_state(action="start")`，自测全绿后仅本地 `git commit`（严禁 `git push`），保留 Worktree 置为 `review` 并调 `log_operation(kind="implementation")`；审阅通过后在面板点「🚀 发布 test & 复测」（或调用 `publish_and_retest`）执行 `npm run mr`（遇冲突建 `merge/<branch>-to-test` 临时分支智能解冲突）→ `jenkins_build.py` → 全部 `devcollabItems` 回传 `log_operation` + `update_defect_state(action="submit_retest", resolution="fixed")`（禁传 `lockVersion`）；
     - `auto_retest`：自测通过本地 commit 后直接完成上述 `test` 合并、Jenkins 构建与复测流转并置为 `done`；
     - `log_only`：仅回写 `log_operation`，不变更线上状态。

## 3. 安全清理规范

清理隔离目录前必须检查未提交改动；存在脏文件时严禁默认强制删除，必须经用户二次确认。移除时自动先停止该 Worktree 的托管预览服务、安全卸载 `node_modules` 联接点（不触碰主仓库依赖）并清理本地检出的子模块。
