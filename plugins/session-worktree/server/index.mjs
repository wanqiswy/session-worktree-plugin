import { execFile, execFileSync, spawn } from 'node:child_process';
import crypto from 'node:crypto';
import fs, { constants as fsConstants, promises as fsp } from 'node:fs';
import net from 'node:net';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import zlib from 'node:zlib';
import { appendRowToXlsx } from '../scripts/append-sheet-xlsx.mjs';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const PLUGIN_ROOT = path.resolve(__dirname, '..');
const PLUGIN_MANIFEST_PATH = path.join(PLUGIN_ROOT, 'plugin.json');
const CONFIG_ROOT_DIR = path.resolve(PLUGIN_ROOT, '..', '..');
const CONFIG_PATH = path.join(PLUGIN_ROOT, 'config.json');
const SIDECAR_PATH = path.resolve(PLUGIN_ROOT, '..', '..', 'sidecars', 'session-worktree-auto-runner', 'sidecar.json');
const UI_HTML_PATH = path.join(PLUGIN_ROOT, 'ui', 'app.html');
const NO_OPEN_PRELOAD_PATH = path.join(PLUGIN_ROOT, 'scripts', 'no-open-preload.cjs');
const APP_URI = 'ui://session-worktree/app.html';
const UPDATE_REPO = 'wanqiswy/session-worktree-plugin';
const UPDATE_ASSET_NAME = 'session-worktree-plugin.zip';
const UPDATE_CACHE_TTL_MS = 30 * 60 * 1000;
let pluginUpdateCache = null;
let pluginUpdatingLock = false;

function parseArgs(argv) {
  const out = {};
  for (const arg of argv) {
    if (arg.startsWith('--data-dir=')) {
      out.dataDir = arg.slice('--data-dir='.length);
    }
  }
  return out;
}

const CLI_ARGS = parseArgs(process.argv.slice(2));
const DATA_DIR = CLI_ARGS.dataDir && CLI_ARGS.dataDir.trim()
  ? path.resolve(CLI_ARGS.dataDir.trim())
  : path.join(PLUGIN_ROOT, 'data');
const STATE_PATH = path.join(DATA_DIR, 'state.json');

const DEFAULT_CONFIG = {
  baseBranch: 'master',
  fallbackBranches: ['main'],
  remote: 'origin',
  fetchBeforeCreate: true,
  fetchTimeoutMs: 8000,
  worktreeRootDir: '../{repo}-worktrees',
  tempBranchPrefix: 'session/tmp-',
  branchPrefix: 'dev-',
  mode1Enabled: false,
  mode2Enabled: true,
  sheetUrl: '',
  sheetUrls: [],
  triggerFlag: '是',
  scheduleCron: '0 0,12 * * 1-5',
  maxConcurrency: 2,
  defaultRepoPath: '',
  devcollabEnabled: true,
  autoWriteBackSheet: true,
  devcollabAutoStatus: 'start_only',
  runningTimeoutMinutes: 90,
  excludedSheetPattern: '',
  devcollabProjectRepoMap: {},
  repoMap: {
    ERP: '',
    WMS: '',
    PDA: '',
  },
};

function ensureDir(dir) {
  try {
    fs.mkdirSync(dir, { recursive: true });
  } catch {
    // ignore
  }
}

function loadConfig() {
  try {
    const raw = fs.readFileSync(CONFIG_PATH, 'utf8');
    const parsed = JSON.parse(raw);
    return {
      ...DEFAULT_CONFIG,
      ...parsed,
      repoMap: { ...DEFAULT_CONFIG.repoMap, ...(parsed.repoMap || {}) },
      devcollabProjectRepoMap: { ...(parsed.devcollabProjectRepoMap || {}) },
    };
  } catch {
    return { ...DEFAULT_CONFIG, repoMap: { ...DEFAULT_CONFIG.repoMap }, devcollabProjectRepoMap: {} };
  }
}

function toFileUri(p) {
  const norm = normalizeDisplayPath(p);
  if (!norm || /^https?:\/\//i.test(norm)) return '';
  try {
    const resolved = path.resolve(norm).replace(/\\/g, '/');
    return resolved.startsWith('/') ? `file://${resolved}` : `file:///${resolved}`;
  } catch {
    return '';
  }
}

function buildPatrolPrompt(config = loadConfig()) {
  const parseScript = normalizeDisplayPath(path.join(PLUGIN_ROOT, 'scripts', 'parse-sheet-xlsx.mjs'));
  const repoMap = config.repoMap || {};
  const erpRepo = normalizeDisplayPath(repoMap.ERP || config.defaultRepoPath || '') || '未配置（请在设置中填写）';
  const wmsRepo = normalizeDisplayPath(repoMap.WMS || config.devcollabProjectRepoMap?.WMS || '') || '未配置（请在设置中填写）';
  const pdaRepo = normalizeDisplayPath(repoMap.PDA || config.devcollabProjectRepoMap?.PDA || '') || '未配置（请在设置中填写）';
  const triggerFlag = config.triggerFlag || '是';
  const autoStatus = config.devcollabAutoStatus || 'start_only';
  const statusHint =
    autoStatus === 'auto_retest'
      ? '后台会话开发完本地 commit 后，自动按 /hjerp-devcollab-fix 规范推送分支、走 npm run mr 合入 test（遇冲突建临时分支智能解冲突）、触发 Jenkins 构建并回传 log_operation + update_defect_state(submit_retest)。'
      : autoStatus === 'start_only'
        ? '后台会话开始修缺陷时自动调 update_defect_state(action="start")；开发完仅本地 git commit（严禁 git push）后更新为 review，调用 log_operation 回写实现摘要与改动文件，待用户在审阅台一键发布 test 并提交复测。'
        : '后台会话开发完仅本地 git commit（严禁 git push）后更新为 review，若关联 devcollabId 则调用 log_operation 回写实现摘要（严禁自动改线上状态）。';

  return [
    `执行 session-worktree 双源巡检（本地/线上需求表格 + DevCollab）与自动开发任务：`,
    `1. 调用 session-worktree_worktree 的 get_dashboard_state 读取当前配置与任务队列（定时触发时若 config.mode2Enabled 为 false 则直接跳过）。`,
    `2. 仓库路径映射（优先读取 config.repoMap / config.devcollabProjectRepoMap）：`,
    `   - ERP（erp_web / erp 工作表）：${erpRepo}`,
    `   - WMS（wms-web / wms_web / wms 工作表）：${wmsRepo}`,
    `   - PDA（wms-pda / wms_pda / pda 工作表）：${pdaRepo}`,
    `3. 先高速读取全部需求表格（合并去重 config.sheetUrls 与 config.sheetUrl，按条目类型智能分流），拿到 readyTasks 与 uncoloredIndex（全量未标色行分支字典）：`,
    `   - **本地 Excel 表格（优先，本地 .xlsx 路径）**：严禁打开浏览器，直接执行 \`node "${parseScript}" "<本地xlsx路径>" --trigger=${triggerFlag} --keep\`；绝对禁止对本地表格传 \`--delete\`；`,
    `   - **线上企微表格（doc.weixin.qq.com/sheet/...）**：委派浏览器导出临时 .xlsx 后执行 \`parse-sheet-xlsx.mjs <临时xlsx路径> --trigger=${triggerFlag} --delete\`；`,
    `   - **飞书多维表格**：直接通过 feishu MCP 读取；`,
    `   - **已上线过滤规则**：行级标色或核心列（分支名称/需求说明/上线时间）标背景色的行视为已上线，自动跳过不入队。`,
    `4. 同步 DevCollab 活跃工作（当 config.devcollabEnabled !== false 且已配置 devcollab MCP 时；异常则记录但不阻塞表格派发）：`,
    `   - 调用 devcollab 的 list_my_work(queue="active", limit=50)，跳过 state="retest" 的待复测缺陷；逐条调用 get_task+get_requirement 或 get_defect 读取详情；`,
    `   - **精准复用原需求分支**：结合 uncoloredIndex 与目标仓库近期分支/commit（\`git for-each-ref --sort=-committerdate --count=25\`），按「文档链接 → 标题/描述语义 → 本地分支 commit」匹配已有分支：`,
    `     * 命中原需求分支：直接绑定原 branchName（绝不新建野分支），isHistoricalBug=false；同一分支关联多个缺陷时直接传各自的 devcollabId/devcollabCode，upsert_tasks 会自动无损合并进 devcollabItems[] 不会覆盖；`,
    `     * 未命中已有分支的新研发任务（如 P1009-59-T3）：直接去掉末尾任务后缀 \`-T<数字>\` 取需求编号，按 \`config.branchPrefix + 需求编号\` 自动设分支名（例如 \`P1009-59-T3\` → \`${config.branchPrefix || 'dev-'}P1009-59\`），标记 sheetSynced=false，派发/建分支时自动无损回写本地 Excel；`,
    `     * 历史 Bug（非当前未上线需求分支引发）：优先按关联需求号或 \`config.branchPrefix + "V" + 禅道ID\`（无禅道ID回退 \`config.branchPrefix + DevCollab编号\`）设分支名，标记 isHistoricalBug=true、sheetSynced=false；`,
    `   - 调用 upsert_tasks 入队（DevCollab 独立项默认 pending 不自动派发；已在 running/review/done 则保留原状态）。`,
    `5. 表格自动开发准入与去重入队：`,
    `   - 仅对「未标色（未上线）」+「是否需要自动化开发 = ${triggerFlag}」+「后端联调md文档(apiDocUrl)非空 或 是否纯前端(frontendOnly)=是」的达标项自动派发；`,
    `   - 新补齐或变更 apiDocUrl 时强制重置为 pending 并复用已有分支重派；`,
    `   - 状态为 running、或 review/done 且 apiDocUrl 未变化时跳过。`,
    `6. 仅对步骤 5 的表格达标 pending 任务逐条调用 dispatch_task（DevCollab 独立项保留 pending 等待用户确认后手动派发）：达到并发上限则排队自动接力；若返回 prompt_only，则通过 ConversationService/CreateConversation 拉起独立后台对话并调用 update_task_status 回写 status="running"、conversationId 与初始进度。${statusHint}`,
    `7. 汇总本次双源巡检结果（表格已派发、等待联调文档、已标色跳过、DevCollab 同步与分支匹配/历史 Bug 情况），提醒用户前往审阅台查看。`,
  ].join('\n');
}

function formatCronSummary(cron) {
  const parts = String(cron || '').trim().split(/\s+/);
  if (parts.length !== 5) return String(cron || '00:00 / 12:00');
  const [minStr, hourStr, , , dowStr] = parts;
  const min = Number.parseInt(minStr, 10);
  const hours = hourStr
    .split(',')
    .map((h) => Number.parseInt(h, 10))
    .filter((h) => Number.isInteger(h) && h >= 0 && h <= 23)
    .sort((a, b) => a - b);
  if (!Number.isInteger(min) || min < 0 || min > 59 || hours.length === 0) {
    return String(cron);
  }
  const pad = (n) => String(n).padStart(2, '0');
  const times = hours.map((h) => `${pad(h)}:${pad(min)}`).join(' / ');
  if (dowStr === '*' || dowStr === '0-6' || dowStr === '1-7') return `每天 ${times}`;
  if (dowStr === '1-5') return `工作日 ${times}`;
  const dayNames = ['周日', '周一', '周二', '周三', '周四', '周五', '周六'];
  const days = dowStr
    .split(',')
    .map((d) => Number.parseInt(d, 10))
    .filter((d) => Number.isInteger(d) && d >= 0 && d <= 7)
    .map((d) => dayNames[d % 7]);
  return days.length > 0 ? `${days.join('、')} ${times}` : times;
}

function collectWorkspaceUris(config) {
  const dirs = [
    config.defaultRepoPath,
    ...Object.values(config.repoMap || {}),
    ...Object.values(config.devcollabProjectRepoMap || {}),
  ]
    .map((p) => normalizeDisplayPath(p))
    .filter((p) => p && fs.existsSync(p));
  return Array.from(new Set(dirs.map((d) => toFileUri(d)).filter(Boolean)));
}

function syncSidecarSchedule(config) {
  try {
    if (!fs.existsSync(SIDECAR_PATH)) return { synced: false, reason: 'not_found' };
    const raw = fs.readFileSync(SIDECAR_PATH, 'utf8');
    const sidecar = JSON.parse(raw);
    const cron = String(config.scheduleCron || '0 0,12 * * 1-5').trim();
    const summary = formatCronSummary(cron);
    if (Array.isArray(sidecar.args) && sidecar.args.length > 0) {
      sidecar.args[0] = `CRON_TZ=Asia/Shanghai ${cron}`;
      if (sidecar.args.length >= 5) {
        sidecar.args[4] = buildPatrolPrompt(config);
      }
    }
    sidecar.display_name = `AI 需求自动巡检 (${summary})`;
    if (typeof sidecar.description === 'string') {
      const idx = sidecar.description.indexOf('自动巡检');
      if (idx >= 0) {
        sidecar.description = `${summary}（Asia/Shanghai）${sidecar.description.slice(idx)}`;
      }
    }
    sidecar.agent_permissions = sidecar.agent_permissions || {};
    const uris = collectWorkspaceUris(config);
    if (uris.length > 0) {
      sidecar.agent_permissions.workspace_uris = uris;
    }
    const baseGrants = Array.isArray(sidecar.agent_permissions.access_grants)
      ? sidecar.agent_permissions.access_grants
      : [];
    const requiredGrants = [
      'mcp(session-worktree_worktree/get_dashboard_state)',
      'mcp(session-worktree_worktree/upsert_tasks)',
      'mcp(session-worktree_worktree/dispatch_task)',
      'mcp(session-worktree_worktree/update_task_status)',
      'mcp(session-worktree_worktree/start_worktree_dev)',
      'mcp(session-worktree_worktree/stop_worktree_dev)',
      'mcp(session-worktree_worktree/remove_worktree)',
      'mcp(session-worktree_worktree/append_sheet_row)',
      'mcp(devcollab/list_my_work)',
      'mcp(devcollab/get_task)',
      'mcp(devcollab/get_requirement)',
      'mcp(devcollab/get_requirement_version)',
      'mcp(devcollab/list_defects)',
      'mcp(devcollab/get_defect)',
      'mcp(devcollab/list_tasks)',
      'mcp(devcollab/log_operation)',
      'mcp(devcollab/update_defect_state)',
      'mcp(devcollab/remark_defect)',
      'mcp(feishu/docx_v1_document_rawContent)',
      'mcp(feishu/wiki_v2_space_getNode)',
      'mcp(feishu/bitable_v1_appTableRecord_search)',
      'command(git)',
      'command(npx eslint)',
      'command(node)',
      'command(npm)',
      'command(python3)',
      'command(python)',
      'execute_url(doc.weixin.qq.com)',
    ];
    sidecar.agent_permissions.access_grants = Array.from(new Set([...baseGrants, ...requiredGrants]));
    fs.writeFileSync(SIDECAR_PATH, `${JSON.stringify(sidecar, null, 2)}\n`, 'utf8');
    return { synced: true, summary, workspaceCount: uris.length };
  } catch (err) {
    return { synced: false, reason: err.message };
  }
}

function saveConfig(patch) {
  const current = loadConfig();
  const next = {
    ...current,
    repoMap: { ...(current.repoMap || {}) },
    devcollabProjectRepoMap: { ...(current.devcollabProjectRepoMap || {}) },
  };
  for (const key of Object.keys(DEFAULT_CONFIG)) {
    if (patch && Object.prototype.hasOwnProperty.call(patch, key)) {
      if (key === 'repoMap' && patch.repoMap && typeof patch.repoMap === 'object') {
        next.repoMap = { ...next.repoMap, ...patch.repoMap };
      } else if (key === 'devcollabProjectRepoMap' && patch.devcollabProjectRepoMap && typeof patch.devcollabProjectRepoMap === 'object') {
        next.devcollabProjectRepoMap = { ...patch.devcollabProjectRepoMap };
      } else {
        next[key] = patch[key];
      }
    }
  }
  if (patch && Array.isArray(patch.sheetUrls)) {
    const cleaned = Array.from(new Set(patch.sheetUrls.map((s) => String(s || '').trim()).filter(Boolean)));
    next.sheetUrls = cleaned;
    next.sheetUrl = cleaned[0] || '';
  } else if (
    patch &&
    Object.prototype.hasOwnProperty.call(patch, 'sheetUrl') &&
    !Object.prototype.hasOwnProperty.call(patch, 'sheetUrls')
  ) {
    const trimmed = String(next.sheetUrl || '').trim();
    const prevList = Array.isArray(current.sheetUrls) ? current.sheetUrls.map((s) => String(s || '').trim()).filter(Boolean) : [];
    if (prevList.length <= 1) {
      next.sheetUrls = trimmed ? [trimmed] : [];
    } else if (trimmed) {
      next.sheetUrls = Array.from(new Set([trimmed, ...prevList.slice(1)]));
    }
  }
  if (!['log_only', 'start_only', 'auto_retest'].includes(next.devcollabAutoStatus)) {
    next.devcollabAutoStatus = 'start_only';
  }
  const timeoutMin = Number.parseInt(next.runningTimeoutMinutes, 10);
  next.runningTimeoutMinutes = Number.isFinite(timeoutMin) ? Math.min(720, Math.max(10, timeoutMin)) : 90;

  const tmpCfg = `${CONFIG_PATH}.${process.pid}.${Date.now()}.tmp`;
  fs.writeFileSync(tmpCfg, `${JSON.stringify(next, null, 2)}\n`, 'utf8');
  try {
    fs.renameSync(tmpCfg, CONFIG_PATH);
  } catch {
    fs.copyFileSync(tmpCfg, CONFIG_PATH);
    try { fs.unlinkSync(tmpCfg); } catch { /* ignore */ }
  }
  syncSidecarSchedule(next);
  return next;
}

const STATE_LOCK_PATH = path.join(DATA_DIR, '.state.lock');

function sleepSync(ms) {
  try {
    Atomics.wait(new Int32Array(new SharedArrayBuffer(4)), 0, 0, ms);
  } catch {
    const end = Date.now() + ms;
    while (Date.now() < end) { /* busy wait fallback */ }
  }
}

function acquireStateLock(timeoutMs = 3000) {
  ensureDir(DATA_DIR);
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    try {
      const fd = fs.openSync(STATE_LOCK_PATH, 'wx');
      try {
        fs.writeSync(fd, `${process.pid}:${Date.now()}`);
      } finally {
        fs.closeSync(fd);
      }
      return true;
    } catch (err) {
      if (err && err.code === 'EEXIST') {
        try {
          const stat = fs.statSync(STATE_LOCK_PATH);
          if (Date.now() - stat.mtimeMs > 15000) {
            fs.unlinkSync(STATE_LOCK_PATH);
            continue;
          }
        } catch {
          continue;
        }
        sleepSync(25);
        continue;
      }
      return false;
    }
  }
  return false;
}

function releaseStateLock(acquired) {
  if (!acquired) return;
  try {
    fs.unlinkSync(STATE_LOCK_PATH);
  } catch {
    // ignore
  }
}

function withStateLock(fn) {
  const locked = acquireStateLock();
  try {
    return fn();
  } finally {
    releaseStateLock(locked);
  }
}

function normalizeTaskDevcollabItems(task) {
  if (!task || typeof task !== 'object') return task;
  const items = Array.isArray(task.devcollabItems) ? task.devcollabItems.filter((x) => x && (x.id || x.code)) : [];
  if (items.length === 0 && task.devcollabId) {
    items.push({
      id: task.devcollabId,
      kind: task.devcollabKind || '',
      code: task.devcollabCode || '',
      title: task.title || '',
      requirementId: task.requirementId || '',
      state: task.devcollabState || '',
    });
  }
  task.devcollabItems = items;
  return task;
}

function loadState() {
  if (!fs.existsSync(STATE_PATH)) {
    return { recentRepos: [], tasks: [], devServers: {}, lastSyncAt: null, lastRunAt: null };
  }
  let lastErr = null;
  for (let attempt = 0; attempt < 3; attempt++) {
    try {
      const raw = fs.readFileSync(STATE_PATH, 'utf8');
      if (!raw.trim()) {
        return { recentRepos: [], tasks: [], devServers: {}, lastSyncAt: null, lastRunAt: null };
      }
      const parsed = JSON.parse(raw);
      return {
        recentRepos: Array.isArray(parsed.recentRepos) ? parsed.recentRepos.filter(Boolean) : [],
        tasks: Array.isArray(parsed.tasks) ? parsed.tasks.map((t) => normalizeTaskDevcollabItems({ ...t })) : [],
        devServers: parsed.devServers && typeof parsed.devServers === 'object' ? parsed.devServers : {},
        lastSyncAt: parsed.lastSyncAt || null,
        lastRunAt: parsed.lastRunAt || null,
      };
    } catch (err) {
      lastErr = err;
      sleepSync(30);
    }
  }
  // 备份损坏文件，防止下一次写入静默清空数据
  try {
    const backup = `${STATE_PATH}.corrupt.${Date.now()}`;
    fs.copyFileSync(STATE_PATH, backup);
  } catch {
    // ignore
  }
  if (lastErr) {
    process.stderr.write(`[session-worktree] state.json 解析失败（已备份）：${lastErr.message}\n`);
  }
  return { recentRepos: [], tasks: [], devServers: {}, lastSyncAt: null, lastRunAt: null };
}

function saveState(state) {
  ensureDir(DATA_DIR);
  const content = `${JSON.stringify(state, null, 2)}\n`;
  const tmpPath = path.join(DATA_DIR, `.state.${process.pid}.${Date.now()}.${crypto.randomBytes(2).toString('hex')}.tmp`);
  try {
    fs.writeFileSync(tmpPath, content, 'utf8');
    try {
      fs.renameSync(tmpPath, STATE_PATH);
    } catch (renameErr) {
      if (renameErr && ['EPERM', 'EBUSY', 'EACCES', 'EXDEV'].includes(renameErr.code)) {
        fs.copyFileSync(tmpPath, STATE_PATH);
        try { fs.unlinkSync(tmpPath); } catch { /* ignore */ }
      } else {
        throw renameErr;
      }
    }
  } catch (err) {
    try { if (fs.existsSync(tmpPath)) fs.unlinkSync(tmpPath); } catch { /* ignore */ }
    throw err;
  }
  return state;
}

function normalizeDisplayPath(p) {
  return String(p || '').replace(/\\/g, '/').replace(/\/+$/, '');
}

function normalizeComparePath(p) {
  const resolved = path.resolve(String(p || ''));
  return process.platform === 'win32' ? resolved.toLowerCase() : resolved;
}

function recordRecentRepo(repoPath) {
  if (!repoPath || !fs.existsSync(repoPath)) return;
  const norm = normalizeDisplayPath(path.resolve(repoPath));
  withStateLock(() => {
    const state = loadState();
    const filtered = state.recentRepos.filter(
      (r) => normalizeComparePath(r) !== normalizeComparePath(norm)
    );
    state.recentRepos = [norm, ...filtered].slice(0, 12);
    saveState(state);
  });
}

function runGit(args, cwd, timeout = 15000) {
  try {
    const stdout = execFileSync('git', ['-c', 'core.quotepath=false', ...args], {
      cwd,
      timeout,
      maxBuffer: 20 * 1024 * 1024,
      encoding: 'utf8',
      stdio: ['ignore', 'pipe', 'pipe'],
      windowsHide: true,
    });
    return { ok: true, stdout: stdout.trimEnd(), stderr: '' };
  } catch (err) {
    const stderr = (err.stderr ? String(err.stderr) : err.message || '').trim();
    return { ok: false, stdout: '', stderr };
  }
}

function resolveRepoRoot(inputPath) {
  const cfg = loadConfig();
  const state = loadState();
  const candidates = [
    inputPath,
    cfg.defaultRepoPath,
    ...(state.recentRepos || []),
    process.cwd(),
  ].filter(Boolean);

  for (const cand of candidates) {
    const p = String(cand).trim();
    if (!p || !fs.existsSync(p)) continue;
    const top = runGit(['rev-parse', '--show-toplevel'], p, 3000);
    if (top.ok && top.stdout) {
      // Find main repo root via git-common-dir if inside a linked worktree
      const common = runGit(['rev-parse', '--git-common-dir'], p, 3000);
      if (common.ok && common.stdout) {
        const absCommon = path.resolve(p, common.stdout.trim());
        if (path.basename(absCommon).toLowerCase() === '.git') {
          return normalizeDisplayPath(path.dirname(absCommon));
        }
      }
      return normalizeDisplayPath(path.resolve(top.stdout.trim()));
    }
  }
  return '';
}

function resolveBaseRef(repoRoot, config, skipFetch = false) {
  const { remote, baseBranch, fallbackBranches, fetchBeforeCreate, fetchTimeoutMs } = config;
  const hasRemote = Boolean(remote && runGit(['remote', 'get-url', remote], repoRoot, 3000).ok);

  let fetchedFromRemote = false;
  let fetchNote = '';

  if (!skipFetch && hasRemote && fetchBeforeCreate) {
    const fetchRes = runGit(['fetch', remote, baseBranch], repoRoot, fetchTimeoutMs);
    if (fetchRes.ok) {
      fetchedFromRemote = true;
    } else {
      fetchNote = `未拉取到最新 ${remote}/${baseBranch}（已回退）`;
    }
  }

  const candidates = [];
  if (hasRemote) {
    candidates.push({ verify: `refs/remotes/${remote}/${baseBranch}`, ref: `${remote}/${baseBranch}` });
  }
  candidates.push({ verify: `refs/heads/${baseBranch}`, ref: baseBranch });

  for (const fb of Array.isArray(fallbackBranches) ? fallbackBranches : []) {
    if (!fb || fb === baseBranch) continue;
    if (hasRemote) {
      candidates.push({ verify: `refs/remotes/${remote}/${fb}`, ref: `${remote}/${fb}` });
    }
    candidates.push({ verify: `refs/heads/${fb}`, ref: fb });
  }
  candidates.push({ verify: 'HEAD', ref: 'HEAD' });

  for (const c of candidates) {
    if (runGit(['rev-parse', '--verify', '--quiet', c.verify], repoRoot, 3000).ok) {
      return { baseRef: c.ref, fetchedFromRemote, fetchNote };
    }
  }
  return { baseRef: null, fetchedFromRemote, fetchNote };
}

function listWorktrees(repoRoot, config) {
  if (!repoRoot || !fs.existsSync(repoRoot)) return [];
  const res = runGit(['worktree', 'list', '--porcelain'], repoRoot, 8000);
  if (!res.ok) return [];

  const blocks = res.stdout.split(/\r?\n\r?\n/).filter((b) => b.trim());
  const { baseRef } = resolveBaseRef(repoRoot, config, true);
  const repoCompare = normalizeComparePath(repoRoot);
  const devMap = syncDevServersState();

  const items = [];
  for (const block of blocks) {
    const lines = block.split(/\r?\n/);
    const item = {
      path: '',
      head: '',
      branch: '',
      detached: false,
      bare: false,
      prunable: false,
      locked: false,
      isMain: false,
      isTempBranch: false,
      changes: [],
      changedCount: 0,
      ahead: 0,
      behind: 0,
      lastCommit: '',
      lastCommitTime: '',
      envReady: false,
      devServer: null,
    };

    for (const line of lines) {
      if (line.startsWith('worktree ')) {
        item.path = normalizeDisplayPath(line.slice('worktree '.length).trim());
      } else if (line.startsWith('HEAD ')) {
        item.head = line.slice('HEAD '.length).trim().slice(0, 8);
      } else if (line.startsWith('branch ')) {
        item.branch = line.slice('branch '.length).trim().replace(/^refs\/heads\//, '');
      } else if (line === 'detached') {
        item.detached = true;
      } else if (line === 'bare') {
        item.bare = true;
      } else if (line.startsWith('prunable')) {
        item.prunable = true;
      } else if (line.startsWith('locked')) {
        item.locked = true;
      }
    }

    if (!item.path) continue;
    item.isMain = normalizeComparePath(item.path) === repoCompare;
    item.isTempBranch = Boolean(
      item.branch && config.tempBranchPrefix && item.branch.startsWith(config.tempBranchPrefix)
    );

    if (fs.existsSync(item.path) && !item.bare) {
      const st = runGit(['status', '--porcelain'], item.path, 5000);
      if (st.ok && st.stdout.trim()) {
        item.changes = st.stdout
          .split(/\r?\n/)
          .filter(Boolean)
          .slice(0, 50);
        item.changedCount = st.stdout.split(/\r?\n/).filter(Boolean).length;
      }

      const log = runGit(['log', '-1', '--format=%h %s (%cr)'], item.path, 4000);
      if (log.ok && log.stdout.trim()) {
        item.lastCommit = log.stdout.trim();
      }

      if (baseRef && item.branch) {
        const rev = runGit(
          ['rev-list', '--left-right', '--count', `${baseRef}...HEAD`],
          item.path,
          4000
        );
        if (rev.ok && rev.stdout.trim()) {
          const parts = rev.stdout.trim().split(/\s+/);
          if (parts.length === 2) {
            item.behind = Number.parseInt(parts[0], 10) || 0;
            item.ahead = Number.parseInt(parts[1], 10) || 0;
          }
        }
      }

      item.envReady = checkWorktreeEnvStatus(repoRoot, item.path).envReady;
      const key = normalizeComparePath(item.path);
      if (devMap[key]) {
        item.devServer = devMap[key];
      }
    }
    items.push(item);
  }

  return items;
}

function validateBranchName(branchName) {
  const b = String(branchName || '').trim();
  if (!b) return '分支名不能为空';
  if (/[\s~^:?*\[\\]/.test(b) || b.includes('..') || b.startsWith('/') || b.endsWith('/') || b.endsWith('.lock')) {
    return '分支名包含非法字符（不能包含空格、..、~、^、:、?、*、[、\\）';
  }
  return '';
}

function resolveWorktreeBaseDir(repoRoot, worktreeRootDir) {
  const repoName = path.basename(repoRoot) || 'repo';
  const raw = String(worktreeRootDir || '../{repo}-worktrees').trim() || '../{repo}-worktrees';
  const expanded = raw.replace(/\{repo\}/g, repoName);
  return path.isAbsolute(expanded) ? path.normalize(expanded) : path.resolve(repoRoot, expanded);
}

function ensureExcludeEntry(repoRoot, worktreeRootDir) {
  try {
    const worktreeBase = resolveWorktreeBaseDir(repoRoot, worktreeRootDir);
    const rel = path.relative(repoRoot, worktreeBase);
    // 仅当 Worktree 存放目录位于主仓库内部时才写入 .git/info/exclude
    if (!rel || rel.startsWith('..') || path.isAbsolute(rel)) return;
    const common = runGit(['rev-parse', '--git-common-dir'], repoRoot, 3000);
    if (!common.ok || !common.stdout) return;
    const absCommon = path.resolve(repoRoot, common.stdout.trim());
    const infoDir = path.join(absCommon, 'info');
    const excludeFile = path.join(infoDir, 'exclude');
    ensureDir(infoDir);
    const entry = `${rel.replace(/\\/g, '/').replace(/\/+$/, '')}/`;
    const content = fs.existsSync(excludeFile) ? fs.readFileSync(excludeFile, 'utf8') : '';
    const lines = content.split(/\r?\n/).map((l) => l.trim());
    if (!lines.includes(entry) && !lines.includes(entry.replace(/\/$/, ''))) {
      const prefix = content.length > 0 && !content.endsWith('\n') ? '\n' : '';
      fs.appendFileSync(excludeFile, `${prefix}# Added by session-worktree plugin\n${entry}\n`, 'utf8');
    }
  } catch {
    // ignore
  }
}

function buildWorktreeFolderName(branchName) {
  const slug = String(branchName || 'branch')
    .replace(/[^a-zA-Z0-9._-]+/g, '-')
    .replace(/^-+|-+$/g, '')
    .slice(0, 48);
  return slug || `wt-${crypto.randomBytes(3).toString('hex')}`;
}

// ============================================================================
// Worktree 运行环境自动初始化 + 后台托管 Dev Server 管理
// ============================================================================
function parseGitmodulePaths(wtPath) {
  const gmFile = path.join(wtPath, '.gitmodules');
  if (!fs.existsSync(gmFile)) return [];
  try {
    const raw = fs.readFileSync(gmFile, 'utf8');
    const paths = [];
    for (const line of raw.split(/\r?\n/)) {
      const m = line.match(/^\s*path\s*=\s*(.+?)\s*$/);
      if (m && m[1]) paths.push(m[1].trim());
    }
    return [...new Set(paths)];
  } catch {
    return [];
  }
}

function fsPath(p) {
  return process.platform === 'win32' ? path.toNamespacedPath(p) : p;
}

function stripWinLongPrefix(p) {
  if (process.platform !== 'win32' || !p) return p;
  if (p.startsWith('\\\\?\\UNC\\')) return '\\\\' + p.slice(8);
  if (p.startsWith('\\\\?\\')) return p.slice(4);
  return p;
}

function pathEntryExists(targetPath) {
  try {
    fs.lstatSync(fsPath(targetPath));
    return true;
  } catch {
    return false;
  }
}

function isLinkOrJunction(targetPath) {
  try {
    return fs.lstatSync(fsPath(targetPath)).isSymbolicLink();
  } catch {
    return false;
  }
}

function removeLinkSafely(targetPath) {
  if (!isLinkOrJunction(targetPath)) return false;
  const nsTarget = fsPath(targetPath);
  try {
    if (process.platform === 'win32') {
      // Windows Junction 只能用 rmdir / unlink 解除联接点本身，绝不递归删除目标
      try {
        fs.rmdirSync(nsTarget);
      } catch {
        fs.unlinkSync(nsTarget);
      }
    } else {
      fs.unlinkSync(nsTarget);
    }
    return true;
  } catch {
    return false;
  }
}

async function renameWithRetry(src, dst, retries = 4) {
  let lastErr;
  for (let i = 0; i < retries; i += 1) {
    try {
      await fsp.rename(fsPath(src), fsPath(dst));
      return;
    } catch (err) {
      lastErr = err;
      if (process.platform !== 'win32' || (err?.code !== 'EPERM' && err?.code !== 'EBUSY' && err?.code !== 'EACCES')) {
        throw err;
      }
      await new Promise((r) => setTimeout(r, 150 * (i + 1)));
    }
  }
  throw lastErr;
}

async function removeDirFast(target) {
  if (!target) return;
  try {
    const st = fs.lstatSync(fsPath(target));
    if (st.isSymbolicLink()) {
      removeLinkSafely(target);
      return;
    }
  } catch {
    return;
  }
  if (process.platform === 'win32') {
    const winTarget = stripLongPathPrefix(path.resolve(target));
    const rdOk = await new Promise((resolveDone) => {
      execFile('cmd.exe', ['/d', '/s', '/c', 'rd', '/s', '/q', winTarget], { timeout: 120000, windowsHide: true }, (err) => {
        resolveDone(!err && !pathEntryExists(target));
      });
    });
    if (rdOk) return;
  } else {
    const rmOk = await new Promise((resolveDone) => {
      execFile('rm', ['-rf', target], { timeout: 120000, windowsHide: true }, (err) => resolveDone(!err));
    });
    if (rmOk) return;
  }
  await fsp.rm(fsPath(target), { recursive: true, force: true, maxRetries: 3, retryDelay: 100 }).catch(() => {});
}

async function evictDirInBackground(target, trashParentDir = '') {
  if (!target) return;
  try {
    const st = fs.lstatSync(fsPath(target));
    if (st.isSymbolicLink()) {
      removeLinkSafely(target);
      return;
    }
  } catch {
    return;
  }
  const baseParent = trashParentDir || path.dirname(target);
  const trashPath = path.join(
    baseParent,
    `.sw-trash-${process.pid}-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`
  );
  try {
    await renameWithRetry(target, trashPath);
    removeDirFast(trashPath).catch(() => {});
    return;
  } catch {
    await removeDirFast(target);
  }
}

// macOS APFS 零拷贝克隆：优先调用内核 clonefile(2)，不可用时回退 cp -cR
async function cloneDirDarwinCow(src, dst) {
  const safePyPaths = [
    '/Library/Developer/CommandLineTools/usr/bin/python3',
    '/opt/homebrew/bin/python3',
    '/usr/local/bin/python3',
  ];
  const pyBin = safePyPaths.find((p) => fs.existsSync(p));
  if (pyBin) {
    const pyScript = [
      'import ctypes, sys',
      'libc = ctypes.CDLL("/usr/lib/libSystem.B.dylib")',
      'rc = libc.clonefile(sys.argv[1].encode(), sys.argv[2].encode(), 0)',
      'sys.exit(0 if rc == 0 else 1)',
    ].join('\n');
    const ok = await new Promise((resolveDone) => {
      execFile(pyBin, ['-c', pyScript, src, dst], { timeout: 60000, windowsHide: true }, (err) => resolveDone(!err));
    });
    if (ok) return true;
    await removeDirFast(dst);
  }
  return new Promise((resolveDone) => {
    execFile('/bin/cp', ['-cR', src, dst], { timeout: 180000, windowsHide: true }, (err) => resolveDone(!err));
  });
}

// Linux Btrfs/XFS 零拷贝 reflink 克隆
function cloneDirLinuxCow(src, dst) {
  return new Promise((resolveDone) => {
    execFile('cp', ['-a', '--reflink=always', src, dst], { timeout: 180000, windowsHide: true }, (err) => resolveDone(!err));
  });
}

function remapSymlinkTarget(rawTarget, srcRoot, dstRoot) {
  const cleanTarget = stripWinLongPrefix(rawTarget);
  if (!cleanTarget || !path.isAbsolute(cleanTarget)) return cleanTarget;
  const normSrc = path.resolve(stripWinLongPrefix(srcRoot));
  const normTarget = path.resolve(cleanTarget);
  const cmpSrc = process.platform === 'win32' ? normSrc.toLowerCase() : normSrc;
  const cmpTarget = process.platform === 'win32' ? normTarget.toLowerCase() : normTarget;
  const sep = process.platform === 'win32' ? '\\' : '/';
  if (cmpTarget === cmpSrc) return path.resolve(dstRoot);
  if (cmpTarget.startsWith(cmpSrc + sep)) {
    return path.join(path.resolve(dstRoot), normTarget.slice(normSrc.length + 1));
  }
  return cleanTarget;
}

// 跨平台零拷贝目录树克隆（Windows ReFS 自动走 CoW，NTFS 走免管理员硬链接，Linux 非 reflink 分区走硬链接）
// 全程使用真实目录结构，彻底规避 Webpack 5 在 resolve.symlinks=false 下的进度条卡死与双模块实例问题
async function cloneDirZeroCopyTree(srcRoot, dstRoot, finalDstRoot = dstRoot, shouldCancel = null) {
  const CONCURRENCY = process.platform === 'win32' ? 24 : 48;
  const effectiveDstRoot = finalDstRoot || dstRoot;
  let fileMode = ''; // 'cow' | 'hardlink'
  let probePromise = null;
  let fatalErr = null;
  const isCancelled = () => typeof shouldCancel === 'function' && Boolean(shouldCancel());

  await fsp.mkdir(fsPath(dstRoot), { recursive: true });

  async function cloneSingleFile(srcFile, dstFile) {
    const nsSrc = fsPath(srcFile);
    const nsDst = fsPath(dstFile);
    if (!fileMode) {
      if (!probePromise) {
        probePromise = (async () => {
          try {
            await fsp.copyFile(nsSrc, nsDst, fsConstants.COPYFILE_FICLONE_FORCE);
            fileMode = 'cow';
            return true;
          } catch {
            await fsp.unlink(nsDst).catch(() => {});
            fileMode = 'hardlink';
            return false;
          }
        })();
        const handledFirst = await probePromise;
        if (handledFirst) return;
      } else {
        await probePromise;
      }
    }
    if (fileMode === 'cow') {
      try {
        await fsp.copyFile(nsSrc, nsDst, fsConstants.COPYFILE_FICLONE_FORCE);
        return;
      } catch {
        // 单个文件 CoW 异常时回退硬链或复制
      }
    }
    try {
      await fsp.link(nsSrc, nsDst);
    } catch (err) {
      if (err && (err.code === 'EXDEV' || err.code === 'ENOTSUP' || err.code === 'ENOSYS')) {
        const fatal = new Error(`clone unsupported: ${err.code}`);
        fatal.cloneUnsupported = true;
        throw fatal;
      }
      await fsp.copyFile(nsSrc, nsDst);
    }
  }

  async function cloneSingleSymlink(srcEntry, dstEntry) {
    try {
      const rawTarget = await fsp.readlink(fsPath(srcEntry));
      const remapped = remapSymlinkTarget(rawTarget, srcRoot, effectiveDstRoot);
      if (process.platform === 'win32') {
        const isDir = await fsp.stat(fsPath(srcEntry)).then((s) => s.isDirectory()).catch(() => false);
        if (isDir) {
          const finalEntryDir = path.join(effectiveDstRoot, path.relative(dstRoot, path.dirname(dstEntry)));
          const junctionTarget = path.isAbsolute(remapped) ? remapped : path.resolve(finalEntryDir, remapped);
          await fsp.symlink(junctionTarget, fsPath(dstEntry), 'junction');
          return;
        }
        try {
          await fsp.symlink(remapped, fsPath(dstEntry), 'file');
          return;
        } catch {
          const realSrc = path.isAbsolute(rawTarget)
            ? stripWinLongPrefix(rawTarget)
            : path.resolve(path.dirname(srcEntry), rawTarget);
          try {
            await fsp.link(fsPath(realSrc), fsPath(dstEntry));
          } catch {
            await fsp.copyFile(fsPath(realSrc), fsPath(dstEntry)).catch(() => {});
          }
          return;
        }
      }
      await fsp.symlink(remapped, dstEntry);
    } catch {
      // ignore dangling internal symlinks
    }
  }

  const queue = [{ type: 'dir', src: srcRoot, dst: dstRoot, depth: 0 }];
  let inFlight = 0;

  await new Promise((resolveAll, rejectAll) => {
    const pump = () => {
      if (!fatalErr && isCancelled()) {
        const cancelErr = new Error('clone cancelled');
        cancelErr.cancelled = true;
        fatalErr = cancelErr;
      }
      if (fatalErr) {
        if (inFlight === 0) rejectAll(fatalErr);
        return;
      }
      while (inFlight < CONCURRENCY && queue.length > 0 && !fatalErr) {
        if (isCancelled()) {
          const cancelErr = new Error('clone cancelled');
          cancelErr.cancelled = true;
          fatalErr = cancelErr;
          break;
        }
        const task = queue.shift();
        inFlight += 1;
        (async () => {
          if (task.type === 'dir') {
            if (task.depth > 0) {
              await fsp.mkdir(fsPath(task.dst), { recursive: true });
            }
            const entries = await fsp.readdir(fsPath(task.src), { withFileTypes: true });
            for (const entry of entries) {
              // 跳过顶层 .cache（避免污染新工作树的 Webpack/Babel 缓存并加速克隆）
              if (task.depth === 0 && entry.name === '.cache') continue;
              const s = path.join(task.src, entry.name);
              const d = path.join(task.dst, entry.name);
              if (entry.isDirectory()) {
                queue.push({ type: 'dir', src: s, dst: d, depth: task.depth + 1 });
              } else if (entry.isSymbolicLink()) {
                queue.push({ type: 'symlink', src: s, dst: d });
              } else if (entry.isFile()) {
                queue.push({ type: 'file', src: s, dst: d });
              }
            }
          } else if (task.type === 'file') {
            await cloneSingleFile(task.src, task.dst);
          } else if (task.type === 'symlink') {
            await cloneSingleSymlink(task.src, task.dst);
          }
        })()
          .catch((err) => {
            if (err?.cloneUnsupported && !fatalErr) {
              fatalErr = err;
            }
          })
          .finally(() => {
            inFlight -= 1;
            if (fatalErr) {
              if (inFlight === 0) rejectAll(fatalErr);
            } else if (queue.length === 0 && inFlight === 0) {
              resolveAll();
            } else {
              pump();
            }
          });
      }
      if (queue.length === 0 && inFlight === 0) {
        if (fatalErr) rejectAll(fatalErr);
        else resolveAll();
      }
    };
    pump();
  });

  return { mode: fileMode || 'hardlink' };
}

async function stageCloneNodeModules(src, stagingParentDir, finalDstRoot = '', shouldCancel = null) {
  if (!fs.existsSync(src)) return { ok: false, tmpDst: '', mode: '' };
  ensureDir(stagingParentDir);
  const tmpDst = path.join(
    stagingParentDir,
    `.gb-nm-clone-${process.pid}-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`
  );
  let clonedMode = '';
  try {
    if (typeof shouldCancel === 'function' && shouldCancel()) {
      return { ok: false, tmpDst: '', mode: '', cancelled: true };
    }
    if (process.platform === 'darwin') {
      const ok = await cloneDirDarwinCow(src, tmpDst);
      if (ok) {
        clonedMode = 'cow';
        await evictDirInBackground(path.join(tmpDst, '.cache'), stagingParentDir);
      }
    } else if (process.platform === 'linux') {
      const ok = await cloneDirLinuxCow(src, tmpDst);
      if (ok) {
        clonedMode = 'cow';
        await evictDirInBackground(path.join(tmpDst, '.cache'), stagingParentDir);
      }
    }

    if (!clonedMode) {
      await removeDirFast(tmpDst);
      const res = await cloneDirZeroCopyTree(src, tmpDst, finalDstRoot || tmpDst, shouldCancel);
      clonedMode = res.mode;
    }

    if (typeof shouldCancel === 'function' && shouldCancel()) {
      await evictDirInBackground(tmpDst, stagingParentDir);
      return { ok: false, tmpDst: '', mode: '', cancelled: true };
    }

    // 写入与 git-branches 插件完全兼容的元信息，面板直接识别为「⚡ 硬链克隆 / 零拷贝依赖」
    try {
      fs.writeFileSync(
        fsPath(path.join(tmpDst, '.gb-deps-meta.json')),
        JSON.stringify({ mode: clonedMode, source: src, createdAt: new Date().toISOString() }),
        'utf8'
      );
    } catch {
      // ignore
    }

    return { ok: true, tmpDst, mode: clonedMode };
  } catch (err) {
    await evictDirInBackground(tmpDst, stagingParentDir);
    return { ok: false, tmpDst: '', mode: '', cancelled: Boolean(err?.cancelled) };
  }
}

async function cloneSingleNodeModules(src, dst, { upgradeSymlink = true, shouldCancel = null } = {}) {
  if (!fs.existsSync(src)) return { ok: false, mode: '', upgraded: false, skipped: true };
  const linkType = process.platform === 'win32' ? 'junction' : 'dir';

  let existingIsSymlink = false;
  if (pathEntryExists(dst)) {
    existingIsSymlink = isLinkOrJunction(dst);
    if (!existingIsSymlink) {
      return { ok: true, mode: detectNodeModulesMode(dst), upgraded: false, alreadyReady: true };
    }
    if (!upgradeSymlink) {
      return { ok: true, mode: 'symlink', upgraded: false, alreadyReady: true };
    }
  }

  const stagingParent = path.dirname(dst);
  const staged = await stageCloneNodeModules(src, stagingParent, dst, shouldCancel);
  if (staged.cancelled) {
    return { ok: false, mode: existingIsSymlink ? 'symlink' : '', upgraded: false, cancelled: true };
  }
  if (staged.ok && staged.tmpDst) {
    if (typeof shouldCancel === 'function' && shouldCancel()) {
      await evictDirInBackground(staged.tmpDst, stagingParent);
      return { ok: false, mode: existingIsSymlink ? 'symlink' : '', upgraded: false, cancelled: true };
    }
    try {
      if (existingIsSymlink) {
        removeLinkSafely(dst);
      }
      await renameWithRetry(staged.tmpDst, dst);
      return { ok: true, mode: staged.mode, upgraded: existingIsSymlink };
    } catch (err) {
      await evictDirInBackground(staged.tmpDst, stagingParent);
      return {
        ok: false,
        mode: existingIsSymlink ? 'symlink' : '',
        upgraded: false,
        warning: `零拷贝/硬链克隆 node_modules 替换失败（${err?.code || err?.message || '目录被占用'}）`,
      };
    }
  }

  // 跨盘符（EXDEV）或文件系统不支持硬链/CoW 时降级回退软链
  if (!pathEntryExists(dst)) {
    try {
      fs.symlinkSync(src, dst, linkType);
      return {
        ok: true,
        mode: 'symlink',
        upgraded: false,
        warning: '当前磁盘不支持硬链/零拷贝克隆，已降级使用软链共享 node_modules',
      };
    } catch (err) {
      return {
        ok: false,
        mode: '',
        upgraded: false,
        warning: `联接 node_modules 失败：${err.message}`,
      };
    }
  }

  return {
    ok: false,
    mode: existingIsSymlink ? 'symlink' : '',
    upgraded: false,
    warning: '零拷贝/硬链克隆失败，已保留原软链依赖',
  };
}

function detectNodeModulesMode(nmPath) {
  if (!pathEntryExists(nmPath)) return '';
  if (isLinkOrJunction(nmPath)) return 'symlink';
  if (!fs.existsSync(nmPath)) return '';
  const metaPath = path.join(nmPath, '.gb-deps-meta.json');
  if (fs.existsSync(metaPath)) {
    try {
      const meta = JSON.parse(fs.readFileSync(metaPath, 'utf8'));
      if (meta?.mode === 'cow' || meta?.mode === 'hardlink') return meta.mode;
      return 'cloned';
    } catch {
      return 'cloned';
    }
  }
  return 'independent';
}

function ensureExcludeNodeModules(repoRoot, subPaths = []) {
  try {
    const common = runGit(['rev-parse', '--git-common-dir'], repoRoot, 3000);
    if (!common.ok || !common.stdout) return;
    const absCommon = path.resolve(repoRoot, common.stdout.trim());
    const infoDir = path.join(absCommon, 'info');
    const excludeFile = path.join(infoDir, 'exclude');
    ensureDir(infoDir);
    const existing = fs.existsSync(excludeFile) ? fs.readFileSync(excludeFile, 'utf8') : '';
    const lines = existing.split(/\r?\n/).map((l) => l.trim());
    const entries = ['node_modules'];
    for (const sub of subPaths) {
      if (sub) entries.push(`${sub.replace(/\\/g, '/').replace(/\/+$/, '')}/node_modules`);
    }
    const missing = [...new Set(entries)].filter((e) => e && !lines.includes(e));
    if (!missing.length) return;
    const prefix = existing.length > 0 && !existing.endsWith('\n') ? '\n' : '';
    fs.appendFileSync(excludeFile, `${prefix}${missing.join('\n')}\n`, 'utf8');
  } catch {
    // ignore
  }
}

function checkWorktreeEnvStatus(repoRoot, wtPath) {
  const nmPath = path.join(wtPath, 'node_modules');
  const mainNmExists = fs.existsSync(path.join(repoRoot, 'node_modules'));
  const hasNodeModules = !mainNmExists || fs.existsSync(nmPath);
  const nodeModulesMode = detectNodeModulesMode(nmPath);

  const subPaths = parseGitmodulePaths(wtPath);
  let submodulesReady = true;
  for (const sub of subPaths) {
    const wtSub = path.join(wtPath, sub);
    const mainSub = path.join(repoRoot, sub);
    if (fs.existsSync(mainSub)) {
      const hasContent = fs.existsSync(wtSub) && fs.readdirSync(wtSub).length > 0;
      if (!hasContent) {
        submodulesReady = false;
        break;
      }
    }
  }
  return {
    hasNodeModules,
    nodeModulesMode,
    submodulesReady,
    envReady: hasNodeModules && submodulesReady,
  };
}

const activeEnvPreparations = new Map();

function cancelActiveEnvPreparation(wtPath) {
  const key = normalizeComparePath(wtPath);
  const job = activeEnvPreparations.get(key);
  if (job) {
    job.cancelled = true;
    activeEnvPreparations.delete(key);
  }
}

async function prepareWorktreeEnv(repoRoot, wtPath, options = {}) {
  if (!wtPath || !fs.existsSync(wtPath)) {
    throw new Error(`隔离目录不存在：${wtPath}`);
  }
  if (normalizeComparePath(wtPath) === normalizeComparePath(repoRoot)) {
    return {
      worktreePath: normalizeDisplayPath(wtPath),
      nodeModulesLinked: false,
      nodeModulesMode: detectNodeModulesMode(path.join(wtPath, 'node_modules')),
      nodeModulesUpgraded: false,
      submodulesPrepared: [],
      warnings: [],
      skipped: true,
      message: '主仓库无需额外初始化',
    };
  }

  const key = normalizeComparePath(wtPath);
  const maxWaitMs = Number(options.maxWaitMs || 0);
  const waitWithBudget = async (promise) => {
    if (!(maxWaitMs > 0)) return promise;
    const raceRes = await Promise.race([
      promise.then((res) => ({ done: true, res })),
      new Promise((r) => setTimeout(() => r({ done: false }), maxWaitMs)),
    ]);
    if (raceRes.done) return raceRes.res;
    const curStatus = checkWorktreeEnvStatus(repoRoot, wtPath);
    return {
      worktreePath: normalizeDisplayPath(wtPath),
      nodeModulesLinked: false,
      nodeModulesUpgraded: false,
      submodulesPrepared: [],
      warnings: [],
      cloningInBackground: true,
      ...curStatus,
      message: '正在后台零拷贝/硬链克隆 node_modules（0 额外空间，不阻塞当前操作），完成后自动就绪',
    };
  };

  const existingJob = activeEnvPreparations.get(key);
  if (existingJob && !existingJob.cancelled) {
    return waitWithBudget(existingJob.promise);
  }

  const job = { cancelled: false, promise: null };
  const shouldCancel = () => job.cancelled;

  // 1. 先同步离线检出子模块（通常 1~2 秒），确保源码与子模块第一时间完整可读
  const subPaths = parseGitmodulePaths(wtPath);
  const submodulesPrepared = [];
  const initWarnings = [];
  for (const sub of subPaths) {
    const mainSub = path.join(repoRoot, sub);
    const wtSub = path.join(wtPath, sub);
    if (!fs.existsSync(mainSub)) continue;

    const alreadyPopulated = fs.existsSync(wtSub) && fs.readdirSync(wtSub).length > 0;
    if (alreadyPopulated) {
      submodulesPrepared.push({ path: sub, action: 'exists' });
      continue;
    }

    try {
      const lsRes = runGit(['ls-tree', 'HEAD', sub], wtPath, 5000);
      const shaMatch = lsRes.ok ? lsRes.stdout.match(/\b([0-9a-f]{40})\b/) : null;
      const targetSha = shaMatch ? shaMatch[1] : '';

      if (fs.existsSync(wtSub)) {
        fs.rmSync(wtSub, { recursive: true, force: true });
      }
      const cloneRes = runGit(['clone', '--local', mainSub, wtSub], wtPath, 45000);
      if (!cloneRes.ok) {
        initWarnings.push(`本地检出子模块 ${sub} 失败：${cloneRes.stderr}`);
        continue;
      }
      if (targetSha) {
        const coRes = runGit(['checkout', targetSha], wtSub, 15000);
        if (!coRes.ok) {
          initWarnings.push(`子模块 ${sub} 切换至 ${targetSha.slice(0, 8)} 失败：${coRes.stderr}`);
        }
      }
      submodulesPrepared.push({ path: sub, action: 'cloned', commit: targetSha.slice(0, 8) });
    } catch (err) {
      initWarnings.push(`处理子模块 ${sub} 异常：${err.message}`);
    }
  }
  ensureDir(path.join(wtPath, '.ai-tmp'));

  // 2. 零拷贝 / NTFS 硬链目录树克隆 node_modules（真实目录结构、0 额外空间、跳过 .cache、兼容任意终端 Webpack 5）
  const runPromise = (async () => {
    const result = {
      worktreePath: normalizeDisplayPath(wtPath),
      nodeModulesLinked: false,
      nodeModulesMode: '',
      nodeModulesUpgraded: false,
      submodulesPrepared,
      warnings: [...initWarnings],
    };
    const upgradeSymlink = options.upgradeSymlink !== false;

    const mainNm = path.join(repoRoot, 'node_modules');
    const wtNm = path.join(wtPath, 'node_modules');
    if (fs.existsSync(mainNm) && !shouldCancel()) {
      const nmRes = await cloneSingleNodeModules(mainNm, wtNm, { upgradeSymlink, shouldCancel });
      result.nodeModulesMode = nmRes.mode || detectNodeModulesMode(wtNm);
      result.nodeModulesLinked = Boolean(nmRes.ok && !nmRes.alreadyReady);
      result.nodeModulesUpgraded = Boolean(nmRes.upgraded);
      if (nmRes.warning) {
        result.warnings.push(nmRes.warning);
      }
    }

    for (const sub of subPaths) {
      if (shouldCancel()) break;
      const mainSub = path.join(repoRoot, sub);
      const wtSub = path.join(wtPath, sub);
      const mainSubNm = path.join(mainSub, 'node_modules');
      const wtSubNm = path.join(wtSub, 'node_modules');
      if (fs.existsSync(mainSubNm) && fs.existsSync(wtSub)) {
        const subNmRes = await cloneSingleNodeModules(mainSubNm, wtSubNm, { upgradeSymlink, shouldCancel });
        if (subNmRes.warning) {
          result.warnings.push(`子模块 ${sub} 依赖：${subNmRes.warning}`);
        }
        if (subNmRes.upgraded) {
          result.nodeModulesUpgraded = true;
        }
      }
      if (result.nodeModulesUpgraded && fs.existsSync(path.join(wtSub, '.cache'))) {
        await removeDirFast(path.join(wtSub, '.cache'));
      }
    }

    if (!shouldCancel() && pathEntryExists(wtNm)) {
      ensureExcludeNodeModules(repoRoot, subPaths);
    }

    const status = checkWorktreeEnvStatus(repoRoot, wtPath);
    const modeLabel =
      status.nodeModulesMode === 'cow'
        ? '零拷贝克隆'
        : status.nodeModulesMode === 'hardlink'
          ? '硬链克隆'
          : status.nodeModulesMode === 'symlink'
            ? '软链共享'
            : '独立依赖';

    return {
      ...result,
      ...status,
      message: result.warnings.length
        ? `Worktree 环境已初始化（${modeLabel}，有 ${result.warnings.length} 条提示：${result.warnings.join('；')}）`
        : result.nodeModulesUpgraded
          ? `Worktree 已将旧软链升级为${modeLabel}（0 额外空间，已隔离缓存，兼容任意终端 Webpack 5）`
          : `Worktree 独立运行环境已就绪（依赖采用${modeLabel}，缓存已隔离配置）`,
    };
  })();

  job.promise = runPromise;
  activeEnvPreparations.set(key, job);
  runPromise
    .catch(() => {})
    .finally(() => {
      if (activeEnvPreparations.get(key) === job) {
        activeEnvPreparations.delete(key);
      }
    });

  return waitWithBudget(runPromise);
}

function isPidAlive(pid) {
  const num = Number.parseInt(pid, 10);
  if (!Number.isInteger(num) || num <= 0) return false;
  try {
    process.kill(num, 0);
    return true;
  } catch (err) {
    return err && err.code === 'EPERM';
  }
}

function killProcessTree(pid) {
  const num = Number.parseInt(pid, 10);
  if (!Number.isInteger(num) || num <= 0) return false;
  try {
    if (process.platform === 'win32') {
      execFileSync('taskkill', ['/PID', String(num), '/T', '/F'], {
        stdio: 'pipe',
        windowsHide: true,
        timeout: 10000,
      });
    } else {
      try {
        process.kill(-num, 'SIGTERM');
      } catch {
        process.kill(num, 'SIGTERM');
      }
    }
    return true;
  } catch {
    return !isPidAlive(num);
  }
}

const startingWorktrees = new Map();
const inFlightPorts = new Set();

function probeBindFree(port, host, ignoreUnsupported = false) {
  return new Promise((resolve) => {
    const server = net.createServer();
    server.unref();
    server.once('error', (err) => {
      if (ignoreUnsupported && (err.code === 'EAFNOSUPPORT' || err.code === 'EADDRNOTAVAIL' || err.code === 'EINVAL')) {
        resolve(true);
        return;
      }
      resolve(false);
    });
    server.once('listening', () => {
      server.close(() => resolve(true));
    });
    server.listen({ port, host, exclusive: true });
  });
}

function probeTcpNotListening(port, host) {
  return new Promise((resolve) => {
    const socket = net.createConnection({ port, host });
    let settled = false;
    const done = (free) => {
      if (settled) return;
      settled = true;
      try {
        socket.destroy();
      } catch {
        // ignore
      }
      resolve(free);
    };
    socket.setTimeout(250);
    socket.once('connect', () => done(false));
    socket.once('timeout', () => done(true));
    socket.once('error', () => done(true));
  });
}

async function isPortFree(port) {
  // Windows 下只探测 0.0.0.0 会漏检已绑定在 127.0.0.1 / ::1 的 dev server，
  // 必须组合检测 TCP 连接 + 127.0.0.1 / 0.0.0.0 / ::1 独占绑定。
  const [notConn4, bind127, bind0, bind6] = await Promise.all([
    probeTcpNotListening(port, '127.0.0.1'),
    probeBindFree(port, '127.0.0.1', false),
    probeBindFree(port, '0.0.0.0', false),
    probeBindFree(port, '::1', true),
  ]);
  return notConn4 && bind127 && bind0 && bind6;
}

function stripAnsi(str) {
  return String(str || '').replace(/\x1B\[[0-9;]*[A-Za-z]/g, '');
}

function extractActualDevUrlFromLog(logFile) {
  if (!logFile || !fs.existsSync(logFile)) return null;
  try {
    const stat = fs.statSync(logFile);
    const readSize = Math.min(stat.size, 32768);
    if (readSize <= 0) return null;
    const fd = fs.openSync(logFile, 'r');
    const buf = Buffer.alloc(readSize);
    try {
      fs.readSync(fd, buf, 0, readSize, Math.max(0, stat.size - readSize));
    } finally {
      fs.closeSync(fd);
    }
    const text = stripAnsi(buf.toString('utf8'));
    const re = /Local:\s+(https?:\/\/[^\s/]+:(\d+))\/?/gi;
    let match = null;
    let last = null;
    while ((match = re.exec(text)) !== null) {
      last = match;
    }
    if (!last) return null;
    const port = Number.parseInt(last[2], 10);
    if (!Number.isInteger(port) || port <= 0) return null;
    return {
      url: last[1].replace(/\/+$/, ''),
      port,
    };
  } catch {
    return null;
  }
}

function syncDevServersState() {
  const state = loadState();
  const map = state.devServers || {};
  let changed = false;

  for (const key of Object.keys(map)) {
    const entry = map[key];
    if (!entry || !entry.worktreePath || !fs.existsSync(entry.worktreePath)) {
      delete map[key];
      changed = true;
      continue;
    }
    const alive = entry.pid ? isPidAlive(entry.pid) : false;
    if (entry.status === 'running' && !alive) {
      entry.status = 'stopped';
      entry.ready = false;
      entry.pid = null;
      entry.stoppedAt = new Date().toISOString();
      changed = true;
      continue;
    }
    if (entry.status === 'running' && alive) {
      const detected = extractActualDevUrlFromLog(entry.logFile);
      if (detected) {
        if (entry.port !== detected.port || entry.url !== detected.url || entry.ready !== true) {
          entry.port = detected.port;
          entry.url = detected.url;
          entry.ready = true;
          changed = true;
        }
      } else if (entry.ready !== false) {
        entry.ready = false;
        changed = true;
      }
    }
  }

  if (changed) {
    state.devServers = map;
    saveState(state);
  }
  return map;
}

function parseEnvFileVars(filePath) {
  const vars = {};
  if (!filePath || !fs.existsSync(filePath)) return vars;
  try {
    const content = fs.readFileSync(filePath, 'utf8');
    for (const rawLine of content.split(/\r?\n/)) {
      const line = rawLine.trim();
      if (!line || line.startsWith('#')) continue;
      const eqIdx = line.indexOf('=');
      if (eqIdx <= 0) continue;
      const k = line.slice(0, eqIdx).trim();
      let v = line.slice(eqIdx + 1).trim();
      if ((v.startsWith('"') && v.endsWith('"')) || (v.startsWith("'") && v.endsWith("'"))) {
        v = v.slice(1, -1);
      }
      vars[k] = v;
    }
  } catch {
    // ignore
  }
  return vars;
}

function parseDevScriptCommand(scriptCmd) {
  const cmd = String(scriptCmd || '').trim();
  if (!cmd) return null;

  let framework = '';
  if (/\bvue-cli-service\s+serve\b/i.test(cmd)) {
    framework = 'vue-cli';
  } else if (/\bvite\b/i.test(cmd) && !/\bvite\s+(?:build|preview|optimize)\b/i.test(cmd)) {
    framework = 'vite';
  } else {
    return null;
  }

  // 解析 cross-env 或命令前缀中的 KEY=VAL 环境变量
  const extraEnv = {};
  const tokens = cmd.split(/\s+/).filter(Boolean);
  for (let i = 0; i < tokens.length; i += 1) {
    const tk = tokens[i];
    if (tk === 'cross-env') continue;
    if (/^[A-Za-z_][A-Za-z0-9_]*=/.test(tk)) {
      const idx = tk.indexOf('=');
      const k = tk.slice(0, idx);
      let v = tk.slice(idx + 1);
      if ((v.startsWith('"') && v.endsWith('"')) || (v.startsWith("'") && v.endsWith("'"))) {
        v = v.slice(1, -1);
      }
      extraEnv[k] = v;
      continue;
    }
    if (/^(?:npx|vue-cli-service|vite|node)$/i.test(tk)) break;
  }

  // 解析 --mode <name> 或 --mode=<name>
  let mode = '';
  const modeMatch = cmd.match(/(?:^|\s)--mode(?:=|\s+)([^\s]+)/i);
  if (modeMatch && modeMatch[1]) {
    mode = modeMatch[1].replace(/^['"]|['"]$/g, '').trim();
  }

  return { framework, extraEnv, mode };
}

function formatEnvTokenLabel(token) {
  const lower = String(token || '').toLowerCase();
  const known = {
    test: 'Test',
    newtest: 'NewTest',
    uat: 'UAT',
    pre: 'Pre',
    prod: 'Prod',
    production: 'Prod',
    dev: 'Dev',
    development: 'Dev',
    stage: 'Stage',
    staging: 'Staging',
    local: 'Local',
  };
  if (known[lower]) return known[lower];
  return token ? token.charAt(0).toUpperCase() + token.slice(1) : '';
}

function buildDevEnvOptionMeta(scriptName, mode) {
  const rawKey = scriptName === 'dev'
    ? (mode || 'dev')
    : scriptName.replace(/^dev[:.-]/i, '');
  const parts = rawKey.split(/[:.-]+/).filter(Boolean);
  let label = '';
  if (parts.length <= 1) {
    label = formatEnvTokenLabel(parts[0] || rawKey);
  } else {
    label = `${formatEnvTokenLabel(parts[0])} (${parts.slice(1).join(':')})`;
  }

  const lowerKey = rawKey.toLowerCase();
  const orderMap = {
    test: 1,
    newtest: 2,
    uat: 3,
    pre: 4,
    prod: 5,
    production: 5,
    dev: 6,
  };
  const order = orderMap[lowerKey] ?? (parts.length > 1 ? 50 : 20);
  return { key: rawKey, label: label || scriptName, order };
}

function scanProjectDevEnvs(projectDir) {
  if (!projectDir) return [];
  const pkgPath = path.join(projectDir, 'package.json');
  if (!fs.existsSync(pkgPath)) return [];
  let pkg = null;
  try {
    pkg = JSON.parse(fs.readFileSync(pkgPath, 'utf8'));
  } catch {
    return [];
  }
  const scripts = pkg && typeof pkg.scripts === 'object' ? pkg.scripts : {};
  const list = [];
  const usedKeys = new Set();

  for (const [scriptName, scriptCmd] of Object.entries(scripts)) {
    if (scriptName !== 'dev' && !/^dev[:.-]/i.test(scriptName)) continue;
    const parsed = parseDevScriptCommand(scriptCmd);
    if (!parsed) continue;
    const meta = buildDevEnvOptionMeta(scriptName, parsed.mode);
    let key = meta.key;
    if (usedKeys.has(key.toLowerCase())) {
      key = scriptName;
    }
    usedKeys.add(key.toLowerCase());
    list.push({
      key,
      scriptName,
      label: meta.label,
      mode: parsed.mode,
      framework: parsed.framework,
      extraEnv: parsed.extraEnv,
      order: meta.order,
    });
  }

  list.sort((a, b) => a.order - b.order);
  return list;
}

function getPublicDevEnvOptions(projectDir) {
  return scanProjectDevEnvs(projectDir).map(({ key, scriptName, label, mode }) => ({
    key,
    scriptName,
    label,
    mode,
  }));
}

function buildVueCliPreviewUrl(wtPath, mode, port) {
  const envFile = mode ? path.join(wtPath, `.env.${mode}`) : '';
  const envVars = envFile ? parseEnvFileVars(envFile) : {};
  const baseUrl = String(envVars.VUE_APP_BASE_URL || '').trim();
  const nodeEnv = String(envVars.VUE_APP_NODE_ENV || mode || '').trim().toLowerCase();

  if (baseUrl) {
    if (nodeEnv === 'uat') return `http://dev-erm.${baseUrl}:${port}`;
    if (nodeEnv === 'test') return `http://test-erm.${baseUrl}:${port}`;
    if (nodeEnv === 'newtest') return `http://newtest-erm.${baseUrl}:${port}`;
    if (nodeEnv === 'pre') return `https://pr-erm.${baseUrl}:${port}`;
    if (nodeEnv === 'production' || nodeEnv === 'prod') return `https://erm.${baseUrl}:${port}`;
  }

  return `http://localhost:${port}`;
}

function detectProjectDevSpec(wtPath, envMode = '') {
  const pkgPath = path.join(wtPath, 'package.json');
  if (!fs.existsSync(pkgPath)) {
    throw new Error(`未找到 package.json：${wtPath}`);
  }

  const options = scanProjectDevEnvs(wtPath);
  if (options.length === 0) {
    throw new Error('当前项目暂不支持自动识别前端开发服务器（仅支持 vue-cli-service 与 vite 项目）');
  }

  const req = String(envMode || '').trim().toLowerCase();
  let matched = null;
  if (!req) {
    matched = options[0];
  } else {
    matched =
      options.find((o) => o.key.toLowerCase() === req) ||
      options.find((o) => o.scriptName.toLowerCase() === req) ||
      options.find((o) => o.mode && o.mode.toLowerCase() === req) ||
      null;
    if (!matched) {
      const avail = options.map((o) => `${o.label}(${o.key})`).join('、');
      throw new Error(`当前项目不支持环境「${envMode}」，可选环境：${avail}`);
    }
  }

  // 1. Vue CLI 项目
  if (matched.framework === 'vue-cli') {
    const cliEntry = path.join(wtPath, 'node_modules', '@vue', 'cli-service', 'bin', 'vue-cli-service.js');
    if (!fs.existsSync(cliEntry)) {
      throw new Error('未找到 @vue/cli-service，请先确保主仓库已安装依赖');
    }
    const cliArgs = [cliEntry, 'serve'];
    if (matched.mode) cliArgs.push('--mode', matched.mode);
    return {
      framework: 'vue-cli',
      envMode: matched.key,
      envLabel: matched.label,
      scriptName: matched.scriptName,
      basePort: 8445,
      cliArgs,
      portArgs: (port) => ['--port', String(port)],
      extraEnv: {
        ...matched.extraEnv,
        BROWSER: 'none',
      },
      buildUrl: (port) => buildVueCliPreviewUrl(wtPath, matched.mode, port),
    };
  }

  // 2. Vite 项目（如 WMS wms_web）
  if (matched.framework === 'vite') {
    const cliEntry = path.join(wtPath, 'node_modules', 'vite', 'bin', 'vite.js');
    if (!fs.existsSync(cliEntry)) {
      throw new Error('未找到 vite，请先确保主仓库已安装依赖');
    }
    const cliArgs = [cliEntry];
    if (matched.mode) cliArgs.push('--mode', matched.mode);
    return {
      framework: 'vite',
      envMode: matched.key,
      envLabel: matched.label,
      scriptName: matched.scriptName,
      basePort: 5175,
      cliArgs,
      portArgs: (port) => ['--port', String(port), '--strictPort'],
      extraEnv: {
        ...matched.extraEnv,
        BROWSER: 'none',
      },
      buildUrl: (port) => `http://localhost:${port}`,
    };
  }

  throw new Error('当前项目暂不支持自动识别前端开发服务器（仅支持 vue-cli-service 与 vite 项目）');
}

async function allocateDevPort(wtPath, basePort, preferredPort, devMap) {
  const selfKey = normalizeComparePath(wtPath);
  const reserved = new Set(inFlightPorts);
  for (const [k, info] of Object.entries(devMap || {})) {
    if (k !== selfKey && info && info.port) {
      reserved.add(Number(info.port));
    }
  }
  // 跳过 8443（常被 CLodop 占用）
  reserved.add(8443);

  const existingPort = Number(preferredPort || devMap?.[selfKey]?.port || 0);
  if (existingPort > 1024 && !reserved.has(existingPort)) {
    if (await isPortFree(existingPort)) return existingPort;
  }

  for (let p = basePort; p < basePort + 100; p++) {
    if (reserved.has(p)) continue;
    if (await isPortFree(p)) return p;
  }
  throw new Error(`未能在 ${basePort}-${basePort + 99} 范围内找到可用端口`);
}

function resolveTargetWorktree(args = {}) {
  const repoRoot = resolveRepoRoot(args.repoPath);
  if (!repoRoot) throw new Error('未找到有效的 Git 仓库路径');

  if (args.worktreePath && fs.existsSync(args.worktreePath)) {
    const wtPath = normalizeDisplayPath(path.resolve(args.worktreePath));
    const cur = runGit(['branch', '--show-current'], wtPath, 3000);
    return {
      repoRoot,
      worktreePath: wtPath,
      branchName: String(args.branchName || (cur.ok ? cur.stdout.trim() : '')).trim(),
    };
  }

  if (args.branchName) {
    const cfg = loadConfig();
    const wts = listWorktrees(repoRoot, cfg);
    const matched = wts.find((w) => !w.isMain && w.branch === args.branchName && fs.existsSync(w.path));
    if (matched) {
      return { repoRoot, worktreePath: matched.path, branchName: matched.branch };
    }
  }

  throw new Error('未找到对应的隔离目录（Worktree），请先挂载该分支的隔离目录');
}

async function startWorktreeDev(args = {}) {
  const { repoRoot, worktreePath, branchName } = resolveTargetWorktree(args);
  if (normalizeComparePath(worktreePath) === normalizeComparePath(repoRoot)) {
    throw new Error('主仓库不通过本工具托管启动，请针对隔离目录（Worktree）启动独立预览服务');
  }

  const key = normalizeComparePath(worktreePath);
  if (startingWorktrees.has(key)) {
    return startingWorktrees.get(key);
  }

  const runPromise = (async () => {
    let allocatedPort = null;
    try {
      // 1. 自动确保 node_modules 与子模块环境就绪
      await prepareWorktreeEnv(repoRoot, worktreePath);

      const reqEnvMode = String(args.envMode || '').trim();
      const spec = detectProjectDevSpec(worktreePath, reqEnvMode);
      const devMap = syncDevServersState();
      const prev = devMap[key];

      // 若已在相同 envMode 运行中，直接返回复用
      if (prev && prev.status === 'running' && prev.pid && isPidAlive(prev.pid)) {
        if (prev.envMode === spec.envMode && (!args.port || Number(args.port) === Number(prev.port))) {
          return {
            started: true,
            alreadyRunning: true,
            ...prev,
            message: `该隔离分支已在运行中：${prev.url}（PID ${prev.pid}，环境 ${prev.envLabel || prev.envMode}）`,
          };
        }
        // 切换环境或端口时先停旧进程
        killProcessTree(prev.pid);
      }

      const port = await allocateDevPort(worktreePath, spec.basePort, args.port, devMap);
      allocatedPort = port;
      inFlightPorts.add(port);

      const url = spec.buildUrl(port);
      const logDir = path.join(worktreePath, '.ai-tmp');
      ensureDir(logDir);
      const logFile = normalizeDisplayPath(path.join(logDir, `dev-server-${port}.log`));
      const logFd = fs.openSync(logFile, 'w');

      const preloadArgs = fs.existsSync(NO_OPEN_PRELOAD_PATH) ? ['-r', NO_OPEN_PRELOAD_PATH] : [];
      const spawnArgs = [...preloadArgs, ...spec.cliArgs, ...spec.portArgs(port)];
      const child = spawn(process.execPath, spawnArgs, {
        cwd: worktreePath,
        env: {
          ...process.env,
          ...spec.extraEnv,
          SESSION_WORKTREE_NO_OPEN: '1',
          SESSION_WORKTREE_WEBPACK_FIX: '1',
          SESSION_WORKTREE_PATH: worktreePath,
        },
        detached: true,
        windowsHide: true,
        stdio: ['ignore', logFd, logFd],
      });
      child.unref();
      try {
        fs.closeSync(logFd);
      } catch {
        // ignore
      }

      // 立即落盘占用状态，防止窗口期内并发重复拉起或端口撞车
      const record = {
        worktreePath,
        repoRoot,
        branchName,
        pid: child.pid,
        port,
        envMode: spec.envMode,
        envLabel: spec.envLabel || spec.envMode.toUpperCase(),
        scriptName: spec.scriptName || '',
        framework: spec.framework,
        url,
        logFile,
        status: 'running',
        ready: false,
        startedAt: new Date().toISOString(),
      };
      const initState = loadState();
      initState.devServers = initState.devServers || {};
      initState.devServers[key] = record;
      saveState(initState);

      // 短暂等待 1200ms 检测是否秒崩
      await new Promise((r) => setTimeout(r, 1200));
      if (!isPidAlive(child.pid)) {
        const failState = loadState();
        if (failState.devServers && failState.devServers[key]?.pid === child.pid) {
          failState.devServers[key].status = 'stopped';
          failState.devServers[key].pid = null;
          failState.devServers[key].ready = false;
          failState.devServers[key].stoppedAt = new Date().toISOString();
          saveState(failState);
        }
        let tail = '';
        try {
          tail = fs.readFileSync(logFile, 'utf8').slice(-800);
        } catch {
          // ignore
        }
        throw new Error(`开发服务器启动后立即退出（端口 ${port}）。日志尾部：\n${tail || '（无输出）'}`);
      }

      // 如果极快编译完成，顺手校准真实端口
      const detected = extractActualDevUrlFromLog(logFile);
      if (detected) {
        record.port = detected.port;
        record.url = detected.url;
        record.ready = true;
        const freshState = loadState();
        freshState.devServers = freshState.devServers || {};
        freshState.devServers[key] = record;
        saveState(freshState);
      }

      return {
        started: true,
        alreadyRunning: false,
        ...record,
        message: `已在后台启动 ${branchName || worktreePath} 独立预览服务：${record.url}（环境：${spec.envLabel || spec.envMode.toUpperCase()}，PID：${child.pid}，首次编译约需 15~30 秒）`,
      };
    } finally {
      if (allocatedPort !== null) inFlightPorts.delete(allocatedPort);
    }
  })();

  startingWorktrees.set(key, runPromise);
  try {
    return await runPromise;
  } finally {
    startingWorktrees.delete(key);
  }
}

function stopWorktreeDev(args = {}) {
  const devMap = syncDevServersState();
  let targetKey = '';

  if (args.worktreePath) {
    targetKey = normalizeComparePath(args.worktreePath);
  } else if (args.branchName) {
    for (const [k, info] of Object.entries(devMap)) {
      if (info && info.branchName === args.branchName) {
        targetKey = k;
        break;
      }
    }
  }

  const entry = targetKey ? devMap[targetKey] : null;
  if (!entry) {
    return { stopped: false, message: '未找到运行中的托管服务记录' };
  }

  const wasAlive = entry.pid && isPidAlive(entry.pid);
  if (wasAlive) {
    killProcessTree(entry.pid);
  }

  const state = loadState();
  if (state.devServers && state.devServers[targetKey]) {
    state.devServers[targetKey] = {
      ...state.devServers[targetKey],
      pid: null,
      status: 'stopped',
      ready: false,
      stoppedAt: new Date().toISOString(),
    };
    saveState(state);
  }

  return {
    stopped: true,
    wasAlive: Boolean(wasAlive),
    worktreePath: entry.worktreePath,
    branchName: entry.branchName,
    port: entry.port,
    message: wasAlive
      ? `已停止 ${entry.branchName || entry.worktreePath} 的预览服务（端口 ${entry.port}）`
      : `服务原已停止，已同步清理运行状态（端口 ${entry.port}）`,
  };
}

async function createOrRenameBranch(args) {
  const config = loadConfig();
  const repoRoot = resolveRepoRoot(args.repoPath);
  if (!repoRoot) {
    throw new Error('未找到有效的 Git 仓库，请先在设置中配置默认仓库路径。');
  }

  const branchName = String(args.branchName || '').trim();
  const err = validateBranchName(branchName);
  if (err) throw new Error(err);

  recordRecentRepo(repoRoot);

  // Case 1: Rename branch in an existing worktree
  if (args.worktreePath && fs.existsSync(args.worktreePath) && args.action !== 'create') {
    const targetPath = normalizeDisplayPath(path.resolve(args.worktreePath));
    const curRes = runGit(['branch', '--show-current'], targetPath, 4000);
    const oldBranch = curRes.ok ? curRes.stdout.trim() : '';
    if (oldBranch === branchName) {
      return {
        action: 'noop',
        repoRoot,
        worktreePath: targetPath,
        branchName,
        message: `当前分支已经是 ${branchName}`,
      };
    }
    const ren = runGit(['branch', '-m', branchName], targetPath, 6000);
    if (!ren.ok) {
      throw new Error(`重命名分支失败：${ren.stderr}`);
    }
    if (args.taskId) {
      bindTaskWorktree(args.taskId, { branchName, worktreePath: targetPath, repoPath: repoRoot });
    }
    return {
      action: 'renamed',
      repoRoot,
      worktreePath: targetPath,
      oldBranch,
      branchName,
      message: `已将分支 ${oldBranch || '(detached)'} 重命名为 ${branchName}`,
    };
  }

  // Case 2: Create a new worktree & branch from baseRef
  ensureExcludeEntry(repoRoot, config.worktreeRootDir);
  const baseOverride = args.baseBranch ? { ...config, baseBranch: args.baseBranch } : config;
  const { baseRef, fetchedFromRemote, fetchNote } = resolveBaseRef(repoRoot, baseOverride, false);
  if (!baseRef) {
    throw new Error('未找到有效的基准分支（master/main/HEAD），请确认仓库已有提交记录。');
  }

  const worktreeBase = resolveWorktreeBaseDir(repoRoot, config.worktreeRootDir);
  ensureDir(worktreeBase);

  let folder = buildWorktreeFolderName(branchName);
  let wtPath = path.join(worktreeBase, folder);
  if (fs.existsSync(wtPath)) {
    wtPath = path.join(worktreeBase, `${folder}-${crypto.randomBytes(2).toString('hex')}`);
  }

  const remoteName = config.remote || 'origin';
  const hasRemote = Boolean(remoteName && runGit(['remote', 'get-url', remoteName], repoRoot, 3000).ok);
  if (hasRemote) {
    // 尝试同步远端同名分支（远端不存在则静默跳过）
    runGit(['fetch', remoteName, branchName], repoRoot, Math.min(config.fetchTimeoutMs || 8000, 8000));
  }

  const branchExists = runGit(['rev-parse', '--verify', '--quiet', `refs/heads/${branchName}`], repoRoot, 3000).ok;
  const remoteBranchRef = hasRemote ? `${remoteName}/${branchName}` : '';
  const remoteBranchExists = Boolean(
    hasRemote && runGit(['rev-parse', '--verify', '--quiet', `refs/remotes/${remoteBranchRef}`], repoRoot, 3000).ok
  );

  // 若目标分支正被主仓库占着，尝试在主仓库干净的前提下自动切回基准分支释放，否则友好报错
  if (branchExists) {
    const mainCur = runGit(['branch', '--show-current'], repoRoot, 3000);
    if (mainCur.ok && mainCur.stdout.trim() === branchName) {
      const mainSt = runGit(['status', '--porcelain'], repoRoot, 4000);
      const mainDirty = mainSt.ok && mainSt.stdout.trim().length > 0;
      if (mainDirty) {
        throw new Error(`主仓库当前正停留在分支 ${branchName} 且存在未提交改动，请先处理主仓库改动或切换主仓库分支后再挂载独立 Worktree。`);
      }
      const fallbackBranch = config.baseBranch || 'master';
      const sw = runGit(['checkout', fallbackBranch], repoRoot, 8000);
      if (!sw.ok) {
        const det = runGit(['checkout', '--detach'], repoRoot, 8000);
        if (!det.ok) {
          throw new Error(`主仓库当前占用分支 ${branchName}，自动切离失败：${det.stderr}`);
        }
      }
    }
  }

  const gitArgs = branchExists
    ? ['worktree', 'add', wtPath, branchName]
    : remoteBranchExists
      ? ['worktree', 'add', '--track', '-b', branchName, wtPath, remoteBranchRef]
      : ['worktree', 'add', '-b', branchName, wtPath, baseRef];

  const addRes = runGit(gitArgs, repoRoot, 20000);
  if (!addRes.ok) {
    throw new Error(`创建 Worktree 失败：${addRes.stderr}`);
  }

  let remoteSyncNote = '';
  if (branchExists && remoteBranchExists) {
    const ffRes = runGit(['merge', '--ff-only', remoteBranchRef], wtPath, 8000);
    if (ffRes.ok) {
      if (!/Already up to date/i.test(ffRes.stdout)) {
        remoteSyncNote = `（已快进同步 ${remoteBranchRef}）`;
      }
    } else {
      remoteSyncNote = `（提示：本地 ${branchName} 与 ${remoteBranchRef} 存在分叉，已保留本地提交未覆盖）`;
    }
  }

  const displayPath = normalizeDisplayPath(wtPath);
  const envInit = await prepareWorktreeEnv(repoRoot, wtPath, { maxWaitMs: 2500 });

  let sheetWriteBackNote = '';
  if (args.taskId) {
    bindTaskWorktree(args.taskId, { branchName, worktreePath: displayPath, repoPath: repoRoot });
    if (config.autoWriteBackSheet !== false) {
      try {
        const stNow = loadState();
        const taskObj = stNow.tasks.find((t) => t.id === args.taskId);
        if (taskObj && !taskObj.sheetSynced && (taskObj.devcollabId || taskObj.isHistoricalBug)) {
          const wb = appendSheetRowTool({ id: taskObj.id, repoPath: repoRoot });
          if (wb.ok && wb.appended) sheetWriteBackNote = ` ${wb.message}`;
          else if (wb.locked) sheetWriteBackNote = ` （提示：${wb.message}）`;
        }
      } catch {
        // 回写失败不阻断建分支
      }
    }
  }

  return {
    action: 'created',
    repoRoot,
    worktreePath: displayPath,
    branchName,
    baseRef: remoteBranchExists && !branchExists ? remoteBranchRef : baseRef,
    fetchedFromRemote,
    fetchNote,
    envReady: envInit.envReady,
    envCloningInBackground: Boolean(envInit.cloningInBackground),
    nodeModulesMode: envInit.nodeModulesMode || '',
    envWarnings: envInit.warnings,
    message: (branchExists
      ? `已基于已有本地分支 ${branchName}${remoteSyncNote} 挂载独立 Worktree${envInit.cloningInBackground ? '（正在后台硬链克隆依赖）' : '并配好运行环境'}：${displayPath}`
      : remoteBranchExists
        ? `已检出远端已有分支 ${remoteBranchRef} 并挂载独立 Worktree${envInit.cloningInBackground ? '（正在后台硬链克隆依赖）' : '并配好运行环境'}：${displayPath}`
        : `已基于 ${baseRef}${fetchedFromRemote ? '（已同步最新）' : ''} 创建分支 ${branchName} 及 Worktree${envInit.cloningInBackground ? '（正在后台硬链克隆依赖）' : '并配好运行环境'}：${displayPath}`) + sheetWriteBackNote,
  };
}

async function removeWorktree(args) {
  const repoRoot = resolveRepoRoot(args.repoPath);
  if (!repoRoot) throw new Error('未找到有效的 Git 仓库');
  const wtPath = String(args.worktreePath || '').trim();
  if (!wtPath) throw new Error('缺少 worktreePath');

  if (normalizeComparePath(wtPath) === normalizeComparePath(repoRoot)) {
    throw new Error('禁止删除主仓库目录');
  }

  let branchName = String(args.branchName || '').trim();
  if (fs.existsSync(wtPath)) {
    if (!branchName) {
      const b = runGit(['branch', '--show-current'], wtPath, 3000);
      if (b.ok) branchName = b.stdout.trim();
    }
    const st = runGit(['status', '--porcelain'], wtPath, 4000);
    const dirtyFiles = st.ok && st.stdout.trim() ? st.stdout.split(/\r?\n/).filter(Boolean) : [];
    if (dirtyFiles.length > 0 && !args.force) {
      return {
        removed: false,
        requiresForce: true,
        dirtyCount: dirtyFiles.length,
        dirtyFiles: dirtyFiles.slice(0, 30),
        message: `该 Worktree 存在 ${dirtyFiles.length} 个未提交改动，请确认后再强制移除。`,
      };
    }

    // 1. 移除前取消进行中的依赖克隆并停止托管 dev server 进程树释放文件锁
    cancelActiveEnvPreparation(wtPath);
    stopWorktreeDev({ worktreePath: wtPath, branchName });

    // 2. 秒级摘除软链或异步移出实体硬链 node_modules（绝不触碰主仓库且防同步删上万文件卡顿）
    const trashParent = path.dirname(wtPath);
    await evictDirInBackground(path.join(wtPath, 'node_modules'), trashParent);

    // 3. 清理本地克隆的子模块目录（防止 git worktree remove 报 containing submodules）
    const subPaths = parseGitmodulePaths(wtPath);
    for (const sub of subPaths) {
      const wtSub = path.join(wtPath, sub);
      if (fs.existsSync(wtSub)) {
        try {
          await evictDirInBackground(path.join(wtSub, 'node_modules'), trashParent);
          await evictDirInBackground(wtSub, trashParent);
        } catch {
          // ignore
        }
      }
    }
  }

  // 含子模块声明的仓库 git worktree remove 需带 --force（上方已完成未提交改动安全检查）
  const hasGitmodules = fs.existsSync(path.join(wtPath, '.gitmodules')) || fs.existsSync(path.join(repoRoot, '.gitmodules'));
  const rmArgs = args.force || hasGitmodules ? ['worktree', 'remove', '--force', wtPath] : ['worktree', 'remove', wtPath];
  const rmRes = runGit(rmArgs, repoRoot, 25000);
  if (!rmRes.ok && fs.existsSync(wtPath)) {
    // 兜底：若仅剩 .ai-tmp 等忽略文件导致目录未空，手动清理后 prune
    try {
      await evictDirInBackground(path.join(wtPath, 'node_modules'), path.dirname(wtPath));
      await evictDirInBackground(wtPath, path.dirname(wtPath));
    } catch {
      // ignore
    }
    runGit(['worktree', 'prune'], repoRoot, 8000);
    if (fs.existsSync(wtPath)) {
      throw new Error(`移除 Worktree 失败：${rmRes.stderr}`);
    }
  } else {
    if (fs.existsSync(wtPath)) {
      try {
        await evictDirInBackground(wtPath, path.dirname(wtPath));
      } catch {
        // ignore
      }
    }
    runGit(['worktree', 'prune'], repoRoot, 8000);
  }

  // 同步清理托管服务记录，并解除关联任务的 worktreePath（保留任务历史与 branchName）
  const state = loadState();
  const key = normalizeComparePath(wtPath);
  if (state.devServers && state.devServers[key]) {
    delete state.devServers[key];
  }
  for (const t of state.tasks || []) {
    if (t.worktreePath && normalizeComparePath(t.worktreePath) === key) {
      t.worktreePath = '';
    }
  }
  saveState(state);

  let branchDeleted = false;
  let branchNote = '';
  if (args.deleteBranch && branchName) {
    const delFlag = args.forceDeleteBranch ? '-D' : '-d';
    const delRes = runGit(['branch', delFlag, branchName], repoRoot, 5000);
    if (delRes.ok) {
      branchDeleted = true;
    } else {
      branchNote = `Worktree 已移除，但本地分支 ${branchName} 未删除（可能尚未合并）：${delRes.stderr}`;
    }
  }

  return {
    removed: true,
    worktreePath: normalizeDisplayPath(wtPath),
    branchName,
    branchDeleted,
    message: branchNote || `已安全停止服务并移除 Worktree${branchDeleted ? `，同时删除分支 ${branchName}` : ''}`,
  };
}

function parseNameStatusOutput(text) {
  const map = new Map();
  if (!text) return map;
  for (const rawLine of text.split(/\r?\n/)) {
    const line = rawLine.trimEnd();
    if (!line) continue;
    const parts = line.split('\t');
    if (parts.length < 2) continue;
    const rawStatus = parts[0].trim();
    const status = rawStatus.charAt(0) || 'M';
    if ((status === 'R' || status === 'C') && parts.length >= 3) {
      const oldPath = parts[1];
      const newPath = parts[2];
      map.set(newPath, { path: newPath, oldPath, status });
    } else {
      const filePath = parts[1];
      map.set(filePath, { path: filePath, oldPath: '', status });
    }
  }
  return map;
}

function parseNumstatOutput(text, statusMap) {
  const files = [];
  const seen = new Set();
  if (text) {
    for (const rawLine of text.split(/\r?\n/)) {
      const line = rawLine.trimEnd();
      if (!line) continue;
      const parts = line.split('\t');
      if (parts.length < 3) continue;
      const addStr = parts[0];
      const delStr = parts[1];
      const isBinary = addStr === '-' && delStr === '-';
      const additions = isBinary ? 0 : (Number.parseInt(addStr, 10) || 0);
      const deletions = isBinary ? 0 : (Number.parseInt(delStr, 10) || 0);
      // numstat rename path may look like "a/{old => new}/b" or plain path
      let filePath = parts.slice(2).join('\t');
      let oldPath = '';
      if (filePath.includes(' => ')) {
        // Resolve brace syntax "dir/{a => b}/file" or plain "a => b"
        const braceMatch = filePath.match(/^(.*)\{(.*) => (.*)\}(.*)$/);
        if (braceMatch) {
          oldPath = `${braceMatch[1]}${braceMatch[2]}${braceMatch[4]}`.replace(/\/+/g, '/');
          filePath = `${braceMatch[1]}${braceMatch[3]}${braceMatch[4]}`.replace(/\/+/g, '/');
        } else {
          const arrowParts = filePath.split(' => ');
          oldPath = arrowParts[0];
          filePath = arrowParts[1] || filePath;
        }
      }
      const meta = statusMap.get(filePath);
      seen.add(filePath);
      files.push({
        path: filePath,
        oldPath: meta?.oldPath || oldPath,
        status: meta?.status || 'M',
        additions,
        deletions,
        isBinary,
      });
    }
  }
  for (const [p, meta] of statusMap.entries()) {
    if (!seen.has(p)) {
      files.push({
        path: p,
        oldPath: meta.oldPath || '',
        status: meta.status || 'M',
        additions: 0,
        deletions: 0,
        isBinary: false,
      });
    }
  }
  return files;
}

function readSingleFilePatch(gitCwd, baseRef, targetRef, filePath, wtExists) {
  const MAX_PATCH_CHARS = 350000;
  let patch = '';
  let isBinary = false;
  if (baseRef && targetRef) {
    const r = runGit(['diff', '--no-color', '-U3', `${baseRef}...${targetRef}`, '--', filePath], gitCwd, 10000);
    if (r.ok) patch = r.stdout;
  }
  if (!patch && wtExists) {
    const rWork = runGit(['diff', '--no-color', '-U3', 'HEAD', '--', filePath], gitCwd, 10000);
    if (rWork.ok && rWork.stdout) {
      patch = rWork.stdout;
    } else {
      const fullPath = path.join(gitCwd, filePath);
      if (fs.existsSync(fullPath) && fs.statSync(fullPath).isFile()) {
        const buf = fs.readFileSync(fullPath);
        if (buf.includes(0)) {
          isBinary = true;
        } else {
          const lines = buf.toString('utf8').split(/\r?\n/);
          patch = `diff --git a/${filePath} b/${filePath}\nnew file mode 100644\n--- /dev/null\n+++ b/${filePath}\n@@ -0,0 +1,${lines.length} @@\n${lines.map((l) => `+${l}`).join('\n')}`;
        }
      }
    }
  }
  if (!isBinary && /^Binary files .* differ$/m.test(patch)) {
    isBinary = true;
  }
  let truncated = false;
  if (patch.length > MAX_PATCH_CHARS) {
    patch = patch.slice(0, MAX_PATCH_CHARS);
    truncated = true;
  }
  return { filePath, patch, isBinary, truncated };
}

function splitUnifiedDiffByFile(fullDiff, maxPerFile = 350000, maxTotal = 260000) {
  const patches = {};
  const truncatedFiles = {};
  if (!fullDiff) return { patches, truncatedFiles };
  const chunks = fullDiff.split(/(?=^diff --git )/m);
  let totalUsed = 0;
  let loadedCount = 0;
  for (const rawChunk of chunks) {
    const chunk = rawChunk.trimEnd();
    if (!chunk.startsWith('diff --git ')) continue;
    const firstLineEnd = chunk.indexOf('\n');
    const header = firstLineEnd >= 0 ? chunk.slice(0, firstLineEnd) : chunk;
    // Match `+++ b/<path>` or `--- a/<path>` for exact unquoted path, fallback to header
    let filePath = '';
    const plusMatch = chunk.match(/^\+\+\+ b\/(.+)$/m);
    if (plusMatch) {
      filePath = plusMatch[1].trim();
    } else {
      const minusMatch = chunk.match(/^--- a\/(.+)$/m);
      if (minusMatch) {
        filePath = minusMatch[1].trim();
      } else {
        const hdrMatch = header.match(/^diff --git a\/.+ b\/(.+)$/);
        if (hdrMatch) filePath = hdrMatch[1].trim();
      }
    }
    if (!filePath) continue;
    if (/^Binary files .* differ$/m.test(chunk) || /^GIT binary patch$/m.test(chunk)) continue;
    if (loadedCount > 0 && totalUsed >= maxTotal) break;
    let body = chunk;
    if (body.length > maxPerFile) {
      body = body.slice(0, maxPerFile);
      truncatedFiles[filePath] = true;
    }
    if (loadedCount > 0 && totalUsed + body.length > maxTotal) continue;
    patches[filePath] = body;
    totalUsed += body.length;
    loadedCount++;
  }
  return { patches, truncatedFiles };
}

function getWorktreeDiff(args) {
  const config = loadConfig();
  const repoRoot = resolveRepoRoot(args.repoPath);
  const wtPath = String(args.worktreePath || '').trim();
  const wtExists = Boolean(wtPath && fs.existsSync(wtPath));
  const reqBranch = String(args.branchName || '').trim();
  const gitBaseCwd = repoRoot || (wtExists ? wtPath : '');
  if (!gitBaseCwd) {
    throw new Error('未找到有效的 Git 仓库或 Worktree 路径');
  }

  let targetRef = '';
  let resolvedBranch = reqBranch;
  let gitCwd = gitBaseCwd;
  let useWorktreeStatus = false;

  if (reqBranch) {
    const remote = config.remote || 'origin';
    const hasLocal = runGit(['rev-parse', '--verify', '--quiet', `refs/heads/${reqBranch}`], gitBaseCwd, 4000).ok;
    const hasRemote = !hasLocal && runGit(['rev-parse', '--verify', '--quiet', `refs/remotes/${remote}/${reqBranch}`], gitBaseCwd, 4000).ok;
    if (hasLocal) {
      targetRef = reqBranch;
    } else if (hasRemote) {
      targetRef = `${remote}/${reqBranch}`;
    } else if (wtExists) {
      targetRef = 'HEAD';
      gitCwd = wtPath;
    } else {
      throw new Error(`本地与远端均未找到分支 ${reqBranch}，且隔离目录已移除`);
    }
    if (wtExists) {
      const curWtBranch = runGit(['branch', '--show-current'], wtPath, 3000);
      if (curWtBranch.ok && curWtBranch.stdout.trim() === reqBranch) {
        gitCwd = wtPath;
        useWorktreeStatus = true;
      }
    }
  } else if (wtExists) {
    gitCwd = wtPath;
    targetRef = 'HEAD';
    useWorktreeStatus = true;
    const curWtBranch = runGit(['branch', '--show-current'], wtPath, 3000);
    if (curWtBranch.ok && curWtBranch.stdout.trim()) {
      resolvedBranch = curWtBranch.stdout.trim();
    }
  } else {
    throw new Error('请提供有效的分支名（branchName）或存在的 Worktree 路径');
  }

  const { baseRef } = resolveBaseRef(repoRoot || gitCwd, config, true);
  const effectiveBase = baseRef || 'HEAD~1';

  // 单文件按需拉取模式
  const singleFile = String(args.filePath || '').trim();
  if (singleFile) {
    const fileRes = readSingleFilePatch(gitCwd, effectiveBase, targetRef, singleFile, useWorktreeStatus);
    return {
      branchName: resolvedBranch || targetRef,
      targetRef,
      baseRef: effectiveBase,
      worktreePath: wtExists ? normalizeDisplayPath(wtPath) : '',
      ...fileRes,
    };
  }

  const status = useWorktreeStatus ? runGit(['status', '--short'], wtPath, 5000) : { ok: true, stdout: '' };
  const commits = baseRef
    ? runGit(['log', '--oneline', `${baseRef}..${targetRef}`, '-n', '30'], gitCwd, 5000)
    : runGit(['log', '--oneline', targetRef, '-n', '15'], gitCwd, 5000);
  const diffStat = baseRef
    ? runGit(['diff', '--stat=120', `${baseRef}...${targetRef}`], gitCwd, 8000)
    : runGit(['diff', '--stat=120'], gitCwd, 8000);

  const nameStatusRes = baseRef
    ? runGit(['diff', '--name-status', `${baseRef}...${targetRef}`], gitCwd, 8000)
    : { ok: false, stdout: '' };
  const numstatRes = baseRef
    ? runGit(['diff', '--numstat', `${baseRef}...${targetRef}`], gitCwd, 8000)
    : { ok: false, stdout: '' };

  const statusMap = parseNameStatusOutput(nameStatusRes.ok ? nameStatusRes.stdout : '');
  const files = parseNumstatOutput(numstatRes.ok ? numstatRes.stdout : '', statusMap);

  // 若隔离目录存在且有未提交改动，补充进文件列表（标注 uncommitted）
  if (useWorktreeStatus && status.ok && status.stdout) {
    const fileSet = new Set(files.map((f) => f.path));
    for (const line of status.stdout.split(/\r?\n/)) {
      if (!line.trim()) continue;
      const xy = line.slice(0, 2).trim();
      const rawPath = line.slice(3).trim().replace(/^"|"$/g, '');
      const fPath = rawPath.includes(' -> ') ? rawPath.split(' -> ').pop() : rawPath;
      if (fPath && !fileSet.has(fPath)) {
        fileSet.add(fPath);
        files.push({
          path: fPath,
          oldPath: '',
          status: xy.includes('?') ? 'A' : xy.includes('D') ? 'D' : 'M',
          additions: 0,
          deletions: 0,
          isBinary: false,
          uncommittedOnly: true,
        });
      }
    }
  }

  // 单次 git diff 批量提取并按文件拆分（避免 Windows 逐文件 spawn 慢）
  const fullDiffRes = baseRef
    ? runGit(['diff', '--no-color', '-U3', `${baseRef}...${targetRef}`], gitCwd, 15000)
    : { ok: false, stdout: '' };
  const { patches: filePatches, truncatedFiles } = splitUnifiedDiffByFile(
    fullDiffRes.ok ? fullDiffRes.stdout : '',
    350000,
    260000
  );

  // 若首个文本文件超出批量预算，单独补拉首个文件确保首屏立刻有内容
  const firstText = files.find((f) => !f.isBinary);
  if (firstText && filePatches[firstText.path] === undefined) {
    const p = readSingleFilePatch(gitCwd, effectiveBase, targetRef, firstText.path, useWorktreeStatus);
    if (!p.isBinary) {
      filePatches[firstText.path] = p.patch;
      if (p.truncated) truncatedFiles[firstText.path] = true;
    } else {
      firstText.isBinary = true;
    }
  }

  const totalAdditions = files.reduce((s, f) => s + (f.additions || 0), 0);
  const totalDeletions = files.reduce((s, f) => s + (f.deletions || 0), 0);

  return {
    branchName: resolvedBranch || targetRef,
    targetRef,
    worktreePath: wtExists ? normalizeDisplayPath(wtPath) : '',
    worktreeExists: wtExists,
    baseRef: effectiveBase,
    uncommitted: status.ok ? status.stdout : '',
    commits: commits.ok ? commits.stdout : '',
    diffStat: diffStat.ok ? diffStat.stdout : '',
    files,
    filePatches,
    truncatedFiles,
    summary: {
      totalFiles: files.length,
      totalAdditions,
      totalDeletions,
    },
  };
}

function bindTaskWorktree(taskId, info) {
  withStateLock(() => {
    const state = loadState();
    const task = state.tasks.find((t) => t.id === taskId);
    if (!task) return;
    if (info.branchName) task.branchName = info.branchName;
    if (info.worktreePath) task.worktreePath = info.worktreePath;
    if (info.repoPath) task.repoPath = info.repoPath;
    task.updatedAt = new Date().toISOString();
    saveState(state);
  });
}

function findLocalSheetPath(cfg) {
  const candidates = [];
  if (cfg?.sheetUrl) candidates.push(String(cfg.sheetUrl).trim());
  if (Array.isArray(cfg?.sheetUrls)) {
    for (const u of cfg.sheetUrls) {
      if (u) candidates.push(String(u).trim());
    }
  }
  return candidates.find((p) => p && !/^https?:\/\//i.test(p) && /\.xlsx$/i.test(p)) || '';
}

function appendSheetRowTool(args = {}) {
  const cfg = loadConfig();
  const state = loadState();
  const task = (args.id || args.branchName)
    ? state.tasks.find((t) => (args.id && t.id === args.id) || (args.branchName && t.branchName === args.branchName))
    : null;

  const filePath = String(args.filePath || findLocalSheetPath(cfg) || '').trim();
  if (!filePath) {
    return { ok: false, appended: false, message: '未配置本地 .xlsx 表格路径，请在设置页填写本地表格路径后再回写。' };
  }

  const branchName = String(args.branchName || task?.branchName || '').trim();
  const title = String(args.title || task?.title || '').trim();
  const zentaoUrl = String(args.zentaoUrl ?? task?.zentaoUrl ?? '').trim();
  const docUrl = String(args.docUrl ?? task?.docUrl ?? '').trim();
  const apiDocUrl = String(args.apiDocUrl ?? task?.apiDocUrl ?? '').trim();
  const aiFlag = String(args.aiFlag ?? '').trim();
  const remarkParts = [];
  if (args.remark !== undefined) {
    if (String(args.remark).trim()) remarkParts.push(String(args.remark).trim());
  } else {
    if (task?.remark) remarkParts.push(task.remark);
    if (task?.devcollabCode && !String(task?.remark || '').includes(task.devcollabCode)) {
      remarkParts.push(`DevCollab:${task.devcollabCode}`);
    }
  }

  const res = appendRowToXlsx(filePath, {
    sheetName: args.sheetName || '',
    repoPath: args.repoPath || task?.repoPath || cfg.defaultRepoPath || '',
    branchName,
    title,
    zentaoUrl,
    docUrl,
    apiDocUrl,
    aiFlag,
    frontendOnly: args.frontendOnly !== undefined ? args.frontendOnly : Boolean(task?.frontendOnly),
    remark: remarkParts.join(' | '),
    force: Boolean(args.force),
  });

  if (task && res.ok) {
    withStateLock(() => {
      const s = loadState();
      const target = s.tasks.find((t) => t.id === task.id);
      if (target) {
        target.sheetSynced = true;
        target.updatedAt = new Date().toISOString();
        saveState(s);
      }
    });
  }

  return res;
}

function mergeDevcollabItem(items, incoming) {
  const list = Array.isArray(items) ? items.map((x) => ({ ...x })) : [];
  if (!incoming || (!incoming.id && !incoming.code)) return list;
  const idx = list.findIndex(
    (x) => (incoming.id && x.id === incoming.id) || (incoming.code && x.code && x.code === incoming.code)
  );
  if (idx >= 0) {
    const prev = list[idx];
    list[idx] = {
      id: incoming.id || prev.id || '',
      kind: incoming.kind || prev.kind || '',
      code: incoming.code || prev.code || '',
      title: incoming.title || prev.title || '',
      requirementId: incoming.requirementId || prev.requirementId || '',
      state: incoming.state || prev.state || '',
    };
  } else {
    list.push({
      id: incoming.id || '',
      kind: incoming.kind || '',
      code: incoming.code || '',
      title: incoming.title || '',
      requirementId: incoming.requirementId || '',
      state: incoming.state || '',
    });
  }
  return list;
}

function extractRequirementCode(code) {
  const cleaned = String(code || '').trim();
  if (!cleaned) return '';
  // 研发任务编号如 P1009-59-T3 / P1021-4-T4 -> 去掉末尾 -T<数字> 得到需求号 P1009-59 / P1021-4
  return cleaned.replace(/-T\d+$/i, '');
}

function extractZentaoId(zentaoUrl) {
  const s = String(zentaoUrl || '').trim();
  if (!s) return '';
  const m = s.match(/(?:bug|task|story)-view-(\d+)/i) || s.match(/\bV?(\d{4,7})\b/i);
  return m ? m[1] : '';
}

function deriveDevcollabBranchName(raw, config = loadConfig()) {
  const prefix = String(config.branchPrefix || 'dev-').trim();
  const reqCode = extractRequirementCode(raw?.requirementCode || '');
  const dcCode = String(raw?.devcollabCode || '').trim();
  const kind = String(raw?.devcollabKind || '').trim().toLowerCase();

  // 1. 优先使用关联需求编号（如 P1009-59）
  if (reqCode) {
    return `${prefix}${reqCode}`;
  }

  // 2. 研发任务或带 -T<数字> 后缀的编号（如 P1009-59-T3 -> <prefix>P1009-59）
  if (dcCode && (kind === 'task' || /-T\d+$/i.test(dcCode))) {
    const baseCode = extractRequirementCode(dcCode);
    if (baseCode) return `${prefix}${baseCode}`;
  }

  // 3. 历史 Bug 若有禅道 ID 则用 <prefix>V<禅道ID>，否则回退 <prefix><DevCollab编号>
  if (raw?.isHistoricalBug) {
    const zId = extractZentaoId(raw?.zentaoUrl);
    if (zId) return `${prefix}V${zId}`;
  }
  if (dcCode) {
    return `${prefix}${dcCode}`;
  }
  return '';
}

function upsertTasks(args) {
  return withStateLock(() => {
    const cfg = loadConfig();
    const state = loadState();
    const items = Array.isArray(args.tasks) ? args.tasks : [];
    let added = 0;
    let updated = 0;

    for (const raw of items) {
      let branchName = String(raw.branchName || '').trim();
      const title = String(raw.title || '').trim();
      const devcollabId = String(raw.devcollabId || '').trim();
      const devcollabCode = String(raw.devcollabCode || '').trim();
      if (!branchName && !raw.overwriteEmpty && (devcollabId || devcollabCode || raw.requirementCode)) {
        branchName = deriveDevcollabBranchName(raw, cfg);
      }
      if (!branchName && !title && !devcollabId) continue;

      const existing = state.tasks.find(
        (t) =>
          (raw.id && t.id === raw.id) ||
          (devcollabId && (t.devcollabId === devcollabId || (Array.isArray(t.devcollabItems) && t.devcollabItems.some((d) => d.id === devcollabId)))) ||
          (branchName && t.branchName && t.branchName.toLowerCase() === branchName.toLowerCase())
      );
      const now = new Date().toISOString();
      const overwriteEmpty = Boolean(raw.overwriteEmpty);

      if (existing) {
        normalizeTaskDevcollabItems(existing);
        if (raw.branchName !== undefined && (overwriteEmpty || branchName)) existing.branchName = branchName;

        // 判断是否为同一分支新追加的另一个 DevCollab 项（避免覆写原标题与旧缺陷关联）
        const isAdditionalDevcollab = Boolean(
          devcollabId &&
          existing.devcollabItems.length > 0 &&
          !existing.devcollabItems.some((d) => d.id === devcollabId) &&
          !overwriteEmpty
        );

        if (raw.title !== undefined && (overwriteEmpty || title)) {
          if (isAdditionalDevcollab && existing.title && !existing.title.includes(title)) {
            existing.title = `${existing.title} / ${title}`;
          } else {
            existing.title = title;
          }
        }
        if (raw.docUrl !== undefined && (overwriteEmpty || String(raw.docUrl || '').trim())) {
          existing.docUrl = String(raw.docUrl || '').trim();
        }
        if (raw.apiDocUrl !== undefined && (overwriteEmpty || String(raw.apiDocUrl || '').trim())) {
          existing.apiDocUrl = String(raw.apiDocUrl || '').trim();
        }
        if (raw.zentaoUrl !== undefined && (overwriteEmpty || String(raw.zentaoUrl || '').trim())) {
          existing.zentaoUrl = String(raw.zentaoUrl || '').trim();
        }
        if (raw.remark !== undefined && (overwriteEmpty || String(raw.remark || '').trim())) {
          existing.remark = String(raw.remark || '').trim();
        }
        if (raw.aiFlag !== undefined) existing.aiFlag = String(raw.aiFlag || '').trim();
        if (raw.frontendOnly !== undefined) existing.frontendOnly = Boolean(raw.frontendOnly);
        if (raw.status) existing.status = raw.status;
        if (raw.repoPath !== undefined && (overwriteEmpty || String(raw.repoPath || '').trim())) {
          existing.repoPath = raw.repoPath ? normalizeDisplayPath(raw.repoPath) : '';
        }

        // DevCollab 多项无损合并（保留旧关联，不覆盖同分支其他缺陷）
        if (Array.isArray(raw.devcollabItems)) {
          let mergedItems = overwriteEmpty ? [] : existing.devcollabItems;
          for (const it of raw.devcollabItems) {
            mergedItems = mergeDevcollabItem(mergedItems, it);
          }
          existing.devcollabItems = mergedItems;
        }
        if (devcollabId || devcollabCode) {
          existing.devcollabItems = mergeDevcollabItem(existing.devcollabItems, {
            id: devcollabId,
            kind: String(raw.devcollabKind || '').trim(),
            code: devcollabCode,
            title,
            requirementId: String(raw.requirementId || '').trim(),
            state: String(raw.devcollabState || '').trim(),
          });
          existing.devcollabId = devcollabId || existing.devcollabId;
          if (raw.devcollabKind !== undefined) existing.devcollabKind = String(raw.devcollabKind || '').trim();
          if (raw.devcollabCode !== undefined) existing.devcollabCode = devcollabCode;
          if (raw.requirementId !== undefined) existing.requirementId = String(raw.requirementId || '').trim();
          if (raw.devcollabState !== undefined) existing.devcollabState = String(raw.devcollabState || '').trim();
        }
        if (raw.isHistoricalBug !== undefined) existing.isHistoricalBug = Boolean(raw.isHistoricalBug);
        if (raw.sheetSynced !== undefined) existing.sheetSynced = Boolean(raw.sheetSynced);

        if (raw.source) {
          const prevSrc = existing.source || 'sheet';
          if (prevSrc !== raw.source && (prevSrc === 'sheet' || prevSrc === 'devcollab') && (raw.source === 'sheet' || raw.source === 'devcollab')) {
            existing.source = 'merged';
          } else if (prevSrc !== 'merged') {
            existing.source = raw.source;
          }
        }

        existing.updatedAt = now;
        updated++;
      } else {
        const inferredSource = raw.source || (devcollabId ? 'devcollab' : 'sheet');
        let devcollabItems = Array.isArray(raw.devcollabItems)
          ? raw.devcollabItems.filter((x) => x && (x.id || x.code))
          : [];
        if (devcollabId || devcollabCode) {
          devcollabItems = mergeDevcollabItem(devcollabItems, {
            id: devcollabId,
            kind: String(raw.devcollabKind || '').trim(),
            code: devcollabCode,
            title: title || branchName || devcollabId,
            requirementId: String(raw.requirementId || '').trim(),
            state: String(raw.devcollabState || '').trim(),
          });
        }
        state.tasks.unshift({
          id: raw.id || `task-${crypto.randomBytes(4).toString('hex')}`,
          source: inferredSource,
          branchName,
          title: title || branchName || devcollabId,
          docUrl: String(raw.docUrl || '').trim(),
          apiDocUrl: String(raw.apiDocUrl || '').trim(),
          zentaoUrl: String(raw.zentaoUrl || '').trim(),
          remark: String(raw.remark || '').trim(),
          aiFlag: String(raw.aiFlag || '待执行').trim(),
          frontendOnly: Boolean(raw.frontendOnly),
          devcollabKind: String(raw.devcollabKind || '').trim(),
          devcollabId,
          devcollabCode,
          devcollabItems,
          requirementId: String(raw.requirementId || '').trim(),
          devcollabState: String(raw.devcollabState || '').trim(),
          isHistoricalBug: Boolean(raw.isHistoricalBug),
          sheetSynced: raw.sheetSynced !== undefined ? Boolean(raw.sheetSynced) : inferredSource === 'sheet',
          status: raw.status || 'pending',
          repoPath: raw.repoPath ? normalizeDisplayPath(raw.repoPath) : '',
          worktreePath: raw.worktreePath ? normalizeDisplayPath(raw.worktreePath) : '',
          conversationId: raw.conversationId || '',
          startedAt: raw.startedAt || '',
          progressText: raw.progressText || '',
          progressPercent: Number.isFinite(Number(raw.progressPercent)) ? Number(raw.progressPercent) : null,
          progressLogs: Array.isArray(raw.progressLogs) ? raw.progressLogs.slice(-10) : [],
          commitSummary: raw.commitSummary || '',
          lastError: raw.lastError || '',
          createdAt: now,
          updatedAt: now,
        });
        added++;
      }
    }

    state.lastSyncAt = new Date().toISOString();
    saveState(state);
    return { added, updated, total: state.tasks.length, tasks: state.tasks };
  });
}

function updateTaskStatus(args) {
  return withStateLock(() => {
    const state = loadState();
    const task = state.tasks.find(
      (t) => (args.id && t.id === args.id) || (args.branchName && t.branchName === args.branchName)
    );
    if (!task) throw new Error('未找到对应任务');

    const now = new Date().toISOString();
    const prevStatus = task.status;

    if (args.status) task.status = args.status;
    if (args.worktreePath !== undefined) task.worktreePath = normalizeDisplayPath(args.worktreePath);
    if (args.conversationId !== undefined) task.conversationId = String(args.conversationId || '');
    if (args.commitSummary !== undefined) task.commitSummary = String(args.commitSummary || '');
    if (args.lastError !== undefined) task.lastError = String(args.lastError || '');

    if (args.status === 'running' && (prevStatus !== 'running' || !task.startedAt)) {
      task.startedAt = args.startedAt || now;
    }

    if (args.status === 'pending') {
      if (args.conversationId === undefined) task.conversationId = '';
      if (args.progressText === undefined) task.progressText = '';
      if (args.progressPercent === undefined) task.progressPercent = null;
      if (args.lastError === undefined) task.lastError = '';
      task.startedAt = '';
      task.progressLogs = [];
    }

    if (args.progressPercent !== undefined) {
      if (args.progressPercent === null || args.progressPercent === '') {
        task.progressPercent = null;
      } else {
        const pct = Math.round(Number(args.progressPercent));
        if (Number.isFinite(pct)) {
          task.progressPercent = Math.min(100, Math.max(0, pct));
        }
      }
    }

    if (args.progressText !== undefined) {
      const text = String(args.progressText || '').trim();
      task.progressText = text;
      if (text) {
        const logs = Array.isArray(task.progressLogs) ? [...task.progressLogs] : [];
        const last = logs[logs.length - 1];
        if (!last || last.text !== text || last.percent !== task.progressPercent) {
          logs.push({ at: now, text, percent: task.progressPercent ?? null });
        }
        task.progressLogs = logs.slice(-10);
      }
    }

    if (args.status === 'review') {
      if (args.progressPercent === undefined) task.progressPercent = 100;
      if (args.progressText === undefined) task.progressText = '已完成本地提交，等待审阅';
    } else if (args.status === 'done') {
      if (args.progressPercent === undefined) task.progressPercent = 100;
      if (args.progressText === undefined) task.progressText = '已审阅通过';
    }

    task.updatedAt = now;
    saveState(state);
    return task;
  });
}

function deleteTask(args) {
  return withStateLock(() => {
    const state = loadState();
    const before = state.tasks.length;
    state.tasks = state.tasks.filter(
      (t) => t.id !== args.id && (!args.branchName || t.branchName !== args.branchName)
    );
    saveState(state);
    return { deleted: before - state.tasks.length, total: state.tasks.length };
  });
}

async function probeConversationAlive(conversationId) {
  const lsAddr = process.env.ANTIGRAVITY_LS_ADDRESS;
  const csrf = process.env.ANTIGRAVITY_CSRF_TOKEN;
  if (!lsAddr || !csrf || !conversationId) return null;
  try {
    const ctrl = new AbortController();
    const timer = setTimeout(() => ctrl.abort(), 2000);
    try {
      const resp = await fetch(`http://${lsAddr}/product.v1.ConversationService/GetConversation`, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'Connect-Protocol-Version': '1',
          'x-antigravity-csrf-token': csrf,
        },
        body: JSON.stringify({ conversationId }),
        signal: ctrl.signal,
      });
      if (resp.status === 404) return { alive: false, reason: '后台会话已不存在' };
      if (!resp.ok) return null;
      const data = await resp.json();
      const conv = data?.conversation || data;
      const runState = String(conv?.runState || conv?.status || '').toUpperCase();
      if (['FAILED', 'CANCELLED', 'ERROR', 'TERMINATED'].some((s) => runState.includes(s))) {
        return { alive: false, reason: `后台会话状态为 ${runState}` };
      }
      if (['IDLE', 'COMPLETED', 'DONE', 'WAITING_FOR_USER'].some((s) => runState.includes(s))) {
        return { alive: false, idle: true, reason: `后台会话已停止运行（${runState}）且未提交审阅` };
      }
      return { alive: true };
    } finally {
      clearTimeout(timer);
    }
  } catch {
    return null;
  }
}

async function reconcileRunningTasks() {
  const cfg = loadConfig();
  const timeoutMinutes = Math.max(10, Number.parseInt(cfg.runningTimeoutMinutes, 10) || 90);
  const timeoutMs = timeoutMinutes * 60 * 1000;
  const snapshot = loadState();
  const running = snapshot.tasks.filter((t) => t.status === 'running');
  if (running.length === 0) return [];

  const toFail = [];
  const now = Date.now();
  for (const t of running) {
    const lastTs = new Date(t.updatedAt || t.startedAt || t.createdAt || 0).getTime();
    const silentMs = Number.isFinite(lastTs) && lastTs > 0 ? Math.max(0, now - lastTs) : 0;

    if (silentMs >= timeoutMs) {
      toFail.push({
        id: t.id,
        reason: `后台会话超过 ${timeoutMinutes} 分钟未上报进度，已自动回收并发槽（请检查会话日志或重新派发）`,
      });
      continue;
    }

    if (t.conversationId && !String(t.conversationId).startsWith('local-') && silentMs >= 180000) {
      const probe = await probeConversationAlive(t.conversationId);
      if (probe && probe.alive === false) {
        toFail.push({
          id: t.id,
          reason: `${probe.reason}，已自动释放并发槽（可重新派发或手动查看隔离目录）`,
        });
      }
    }
  }

  if (toFail.length === 0) return [];

  const recovered = [];
  withStateLock(() => {
    const state = loadState();
    const tsIso = new Date().toISOString();
    for (const item of toFail) {
      const target = state.tasks.find((t) => t.id === item.id && t.status === 'running');
      if (!target) continue;
      target.status = 'failed';
      target.lastError = item.reason;
      target.progressText = '会话异常或超时，已自动回收';
      target.updatedAt = tsIso;
      recovered.push({ id: target.id, branchName: target.branchName, reason: item.reason });
    }
    if (recovered.length > 0) saveState(state);
  });
  return recovered;
}

function getTaskDevcollabItems(task) {
  normalizeTaskDevcollabItems(task);
  return Array.isArray(task.devcollabItems) ? task.devcollabItems : [];
}

function buildAutoTaskPrompt(task, repoRoot, worktreePath, config = loadConfig()) {
  const dcItems = getTaskDevcollabItems(task);
  const hasDevcollab = dcItems.length > 0 || Boolean(task.devcollabId);
  const defectItems = dcItems.filter((x) => x.kind === 'defect' || (!x.kind && task.devcollabKind === 'defect'));
  const isDefect = defectItems.length > 0 || task.devcollabKind === 'defect';
  const isFrontendOnly = Boolean(task.frontendOnly);
  const autoStatus = config.devcollabAutoStatus || 'start_only';
  const isAutoRetest = autoStatus === 'auto_retest';

  const lines = [
    isAutoRetest
      ? `你正在执行由 session-worktree 自动派发的后台开发任务，请严格在专属隔离目录中完成开发、自测与测试环境交付闭环。`
      : `你正在执行由 session-worktree 自动派发的后台开发任务，请严格在专属隔离目录中完成，并在本地 commit 后停止等待用户审阅（严禁 git push）。`,
    ``,
    `## 任务信息`,
    `- 需求/缺陷说明：${task.title}`,
    `- 目标分支：${task.branchName}`,
    `- 主仓库目录：${repoRoot}`,
    `- 专属隔离目录（Worktree）：${worktreePath}`,
  ];
  if (hasDevcollab) {
    if (dcItems.length > 1) {
      lines.push(`- 关联 DevCollab 条目（共 ${dcItems.length} 项，请全部排查处理）：`);
      for (const item of dcItems) {
        lines.push(`  * [${item.kind === 'defect' ? '缺陷' : '任务'}] ${item.code || item.id}（UUID: ${item.id}）：${item.title || ''}${item.requirementId ? ` / 关联需求 ${item.requirementId}` : ''}`);
      }
    } else {
      const only = dcItems[0] || { id: task.devcollabId, kind: task.devcollabKind, code: task.devcollabCode, requirementId: task.requirementId };
      lines.push(`- DevCollab 来源：${only.kind === 'defect' ? '缺陷 (defect)' : '任务 (task)'}${only.code ? ` / 编号 ${only.code}` : ''}（ID: ${only.id}）`);
      if (only.requirementId || task.requirementId) lines.push(`- DevCollab 关联需求 ID：${only.requirementId || task.requirementId}`);
    }
    if (task.isHistoricalBug) lines.push(`- 历史缺陷标记：是（已新建独立修复分支，非近期未上线需求引发）`);
  }
  if (isFrontendOnly) lines.push(`- 是否纯前端：是（纯前端需求，无需后端联调文档，请直接基于需求文档与现有前端/既有接口实现）`);
  if (task.docUrl) lines.push(`- 需求文档：${task.docUrl}`);
  if (task.apiDocUrl) lines.push(`- 后端联调文档：${task.apiDocUrl}（请直接通过 feishu MCP 或 read_file 读取，不要打开浏览器）`);
  if (task.zentaoUrl) lines.push(`- 禅道链接：${task.zentaoUrl}`);
  if (task.remark) lines.push(`- 备注：${task.remark}`);

  const readCalls = dcItems.length > 0
    ? dcItems.map((it) => (it.kind === 'defect' ? `\`get_defect(defectId="${it.id}")\`` : `\`get_task(taskId="${it.id}")\``)).join('、')
    : (isDefect ? `\`get_defect(defectId="${task.devcollabId}")\`` : `\`get_task(taskId="${task.devcollabId}")\``);

  const startDefectHint =
    isDefect && (autoStatus === 'start_only' || autoStatus === 'auto_retest')
      ? `\n   - 读取缺陷详情后，若缺陷处于待处理（triage）状态，主动调用 \`devcollab\` 的 \`update_defect_state({ defectId: "<UUID>", action: "start" })\` 标记为「修复中」（注意不要传 \`lockVersion\`）。`
      : '';

  const docRule = hasDevcollab
    ? `3. **优先读取 DevCollab 详情与相关文档**：\n   - 先调用 \`devcollab\` MCP 读取最新上下文（${readCalls}${task.requirementId ? ` 与 \`get_requirement(requirementId="${task.requirementId}")\`` : ''}），完整获取需求正文（\`purpose / changeSpec / impactScope / acceptance\`）、缺陷复现步骤或外链 PRD/原型；${startDefectHint}\n   - 若附带需求文档或后端联调文档，按规范读取（飞书用 feishu MCP、本地 md 用 read_file、Apifox 用 CLI/MCP，**阅读接口联调文档严禁打开浏览器**）；\n   - 若本次为**纯前端改动或界面缺陷修复**（无需新增/变更后端接口），可直接推进开发；若确认依赖新后端接口但缺少联调文档，则停止开发并调用 \`update_task_status\` 保持 \`pending\`（在 \`lastError\` 注明等待补齐后端联调文档）。`
    : isFrontendOnly
      ? `3. **纯前端需求（无需后端联调文档）**：表格已明确标记「是否纯前端 = 是」，请直接读取需求文档（飞书用 feishu MCP + \`node ai/scripts/feishu_doc_images.js\` 提取正文图片，企微文档走对应脚本/浏览器含配图）并基于现有前端代码与既有接口/字典直接推进开发，**切勿因缺少后端联调文档而中止开发**。`
      : `3. 必须先核对需求文档与后端联调文档是否齐全：若缺少后端联调文档，直接停止开发并调用 \`update_task_status\` 保持 \`pending\`（注明等待后端联调文档）。读取需求文档（企微文档走浏览器含配图，飞书用 feishu MCP）与后端联调文档（飞书用 feishu MCP、本地 md 用 read_file、Apifox 用 CLI/MCP，**阅读接口联调文档严禁打开浏览器**）。`;

  let devcollabStep = '';
  if (hasDevcollab) {
    const targetListDesc = dcItems.length > 0
      ? dcItems.map((it) => `${it.kind === 'defect' ? 'defectId' : 'taskId'}: "${it.id}" (${it.code || it.kind})`).join('；')
      : `${isDefect ? 'defectId' : 'taskId'}: "${task.devcollabId}"`;

    if (isAutoRetest) {
      devcollabStep = `\n9. **测试环境发布与 DevCollab 自动流转复测（\`auto_retest\` 模式）**：\n   - 本地 commit 完成后，按仓库 \`/hjerp-devcollab-fix\` 规范执行：推送 \`${task.branchName}\` → 运行 \`npm run mr\` 合入 \`test\`（若遇冲突，基于最新 \`origin/test\` 建 \`merge/${task.branchName}-to-test\` 临时分支智能解冲突后再 \`npm run mr\`，严禁直接 push test 或把 test 反合进开发分支）→ 执行 \`python ai/skills/hjerp-devcollab-fix/scripts/jenkins_build.py\` 等待 \`k8s-test-erp-web\` 构建 SUCCESS；\n   - 构建成功后，对本任务关联的全部 DevCollab 条目（${targetListDesc}）逐一调用 \`log_operation\`（\`kind: "implementation"\`、\`detail\` 为 JSON 对象 \`{ branch, commit, files, jenkins }\`），若为缺陷则接着调用 \`update_defect_state\`（\`action: "submit_retest"\`、\`resolution: "fixed"\`、\`reason\` 写明修复说明与 Jenkins 构建号，**严禁传 \`lockVersion\`**）；\n   - 全部完成后将工作台状态更新为 \`done\`。`;
    } else {
      devcollabStep = `\n9. **回写 DevCollab 操作日志（${autoStatus === 'start_only' ? '开发开始已标修复中，复测交由审阅台一键触发' : '仅写日志不改线上状态'}）**：本地 commit 并更新工作台为 \`review\` 后，对本任务关联的全部 DevCollab 条目（${targetListDesc}）调用 \`devcollab\` 的 \`log_operation\`（\`kind: "implementation"\`、\`summary\` 填一句话实现摘要、\`detail\` 必须为 JSON 对象 \`{ branch, commit, files }\`）。**此时不要调用 \`update_defect_state(submit_retest)\` 或 \`update_task_state\` 推进完成状态**，由用户审阅通过后一键发布测试环境并提交复测。`;
    }
  }

  lines.push(
    ``,
    `## 执行规范`,
    `1. 所有文件读取、修改、命令执行一律在 \`${worktreePath}\` 内完成，严禁修改主仓库 \`${repoRoot}\`。若仓库存在 \`ai/memory/MEMORY.md\` 与 \`CLAUDE.md\`，先读取并严格遵守。`,
    `2. **阶段进度实时上报**：执行过程中请在以下关键节点调用 \`update_task_status\`（传 \`id: "${task.id}"\`、\`status: "running"\`、\`progressText\`、\`progressPercent\`）向审阅台实时更新进度：\n   - 读取完需求与接口文档并理清方案时：\`progressPercent: 20\`，\`progressText: "已读完需求与接口文档，开始编写代码"\`\n   - 核心代码编写完成准备检查时：\`progressPercent: 55\`，\`progressText: "代码编写完成，开始 ESLint 检查"\`\n   - 进入浏览器自测阶段时：\`progressPercent: 80\`，\`progressText: "ESLint 通过，开始浏览器自测验收"\``,
    docRule,
    `4. 严格按需求/缺陷描述与后端联调文档编写真实接口与业务代码，并完成改动文件的 ESLint 检查。`,
    `5. **托管端口浏览器自测**：先提炼「验收清单」（覆盖复现路径修复、必填项空提交拦截与红字消除、字段联动显隐/禁用、数值边界/精度换算、弹窗重开清残留、接口请求路径与发包参数对齐联调文档）；**需要启动前端服务时，必须调用 \`session-worktree_worktree\` 的 \`start_worktree_dev\`（传入 \`worktreePath: "${worktreePath}"\`）由工作台自动分配独立端口托管启动（严禁裸跑 \`npm run dev\` 抢占 8443）**，逐条实测打钩（✓/✗），任何一项不通过当场修复复测至全绿；自测结束后**务必调用 \`stop_worktree_dev\` 关闭本次预览服务**。`,
    isAutoRetest
      ? `6. 全部自测通过后，在 \`${worktreePath}\` 执行 \`git add\` 与 \`git commit\`（Conventional Commits 规范），再进入步骤 9 完成 test 合并、Jenkins 构建与复测回传。`
      : `6. 全部自测通过后，仅在本地执行 \`git -C "${worktreePath}" add\` 与 \`git -C "${worktreePath}" commit\`（Conventional Commits 规范），**严禁执行 git push**。`,
    `7. **保留隔离目录 \`${worktreePath}\` 供用户多分支并行启动验收（严禁自动执行 \`git worktree remove\`）**；确认 \`git -C "${worktreePath}" status -s\` 完全干净，并确认预览服务已关闭。`,
    `8. 调用 MCP 工具 \`update_task_status\`，将任务 id \`${task.id}\` 更新为 \`${isAutoRetest ? 'review' : 'review'}\`（完成步骤 9 后再置为 \`done\`），保留 \`worktreePath: "${worktreePath}"\`，并在 \`commitSummary\` 中按 **Markdown 分组清单格式** 撰写：\n   - 首行写明：\`本地 commit: \\\`<hash>\\\`（\\\`${task.branchName}\\\`，共 N 个文件${isAutoRetest ? '' : '，未 push'}）\`\n   - 按业务模块/页面用 \`### 1. 模块名（X 个文件）\` 分组，紧跟一行 \`**对应**：一句话说明本模块需求\`\n   - 每文件一条 \`- \\\`相对路径\\\` (+增 -删)：一句话说明改了什么\`\n   - 末尾加 \`### 验收结果\`，逐条列出 ESLint 与浏览器自测项（\`- ✓ TC-01：...\` / \`- ✗ ...\`）\n   若阻塞或失败，更新为 \`failed\` 并写明 \`lastError\`。${devcollabStep}`
  );
  return lines.join('\n');
}

function buildPublishRetestPrompt(task, repoRoot, worktreePath) {
  const dcItems = getTaskDevcollabItems(task);
  const defectItems = dcItems.filter((x) => x.kind === 'defect' || (!x.kind && task.devcollabKind === 'defect'));
  const targetDir = worktreePath && fs.existsSync(worktreePath) ? worktreePath : repoRoot;
  const lines = [
    `请为已审阅通过的任务执行「合并到 test → Jenkins 测试环境构建 → DevCollab 回传复测」完整发布闭环（严格遵循 \`/hjerp-devcollab-fix\` 规范）：`,
    ``,
    `## 任务信息`,
    `- 工作台任务 ID：\`${task.id}\``,
    `- 目标分支：\`${task.branchName}\``,
    `- 执行目录：\`${targetDir}\`（主仓库：\`${repoRoot}\`）`,
    `- 需求/缺陷说明：${task.title}`,
  ];
  if (dcItems.length > 0) {
    lines.push(`- 关联 DevCollab 条目（共 ${dcItems.length} 项）：`);
    for (const it of dcItems) {
      lines.push(`  * [${it.kind === 'defect' ? '缺陷' : '任务'}] ${it.code || it.id}（UUID: ${it.id}）：${it.title || ''}`);
    }
  }
  lines.push(
    ``,
    `## 执行步骤`,
    `1. **校验工作区与分支**：在 \`${targetDir}\` 确认当前分支为 \`${task.branchName}\` 且 \`git status -s\` 干净（如有未提交改动先停止并提示用户）。`,
    `2. **推送分支并合并到 \`test\`（严禁直接 \`git push origin test\`）**：`,
    `   - 推送当前分支：\`git -C "${targetDir}" push -u origin ${task.branchName}\`；`,
    `   - 运行 \`npm run mr\` 将 \`${task.branchName}\` 合并到 \`test\`；`,
    `   - 若提示与 \`test\` 存在冲突：按 \`/hjerp-devcollab-fix\` 4.2 流程，基于最新 \`origin/test\` 建临时分支 \`merge/${task.branchName}-to-test\`，合并 \`${task.branchName}\` 并智能解冲突（保留双方有效逻辑；仅 \`ai/memory/\` 冲突可用 \`node ai/scripts/memory_merge_resolve.js\`），校验通过后推送临时分支并走 \`npm run mr\` 合入 \`test\`，最后切回 \`${task.branchName}\`（严禁把 \`test\` 反合进原分支）。`,
    `3. **触发并轮询 Jenkins 构建**：运行 \`python ai/skills/hjerp-devcollab-fix/scripts/jenkins_build.py\`（或通过 \`npm run mr\` 自动触发），等待 \`k8s-test-erp-web\` 构建完成并记录构建号与 \`SUCCESS\` 结果。`,
    defectItems.length > 0
      ? `4. **回传 DevCollab 日志并提交复测**：对上述全部 ${defectItems.length} 个关联缺陷逐一执行：\n   - 调用 \`devcollab\` 的 \`log_operation\`（\`kind: "implementation"\`、\`defectId: "<UUID>"\`、\`summary\`、\`detail\` 为 JSON 对象含 \`branch / commits / files / jenkins\`）；\n   - 调用 \`devcollab\` 的 \`update_defect_state\`（\`defectId: "<UUID>"\`、\`action: "submit_retest"\`、\`resolution: "fixed"\`、\`reason\` 写明修复说明、部署分支与 Jenkins 构建号；**严禁传 \`lockVersion\`**）。`
      : dcItems.length > 0
        ? `4. **回传 DevCollab 日志**：对关联条目调用 \`devcollab\` 的 \`log_operation\`（\`kind: "implementation"\`、\`detail\` 含 \`branch / commits / jenkins\`）。`
        : `4. **跳过 DevCollab 回传**：本任务未绑定 DevCollab 条目。`,
    `5. **更新工作台状态**：调用 \`session-worktree_worktree\` 的 \`update_task_status\` 将任务 \`${task.id}\` 置为 \`done\`，并在 \`progressText\` 记录合并与 Jenkins 构建号。`
  );
  return lines.join('\n');
}

async function createBackgroundConversation(title, prompt, tags = ['session-worktree-auto']) {
  const lsAddr = process.env.ANTIGRAVITY_LS_ADDRESS;
  const csrf = process.env.ANTIGRAVITY_CSRF_TOKEN;
  const projectId = process.env.ANTIGRAVITY_PROJECT_ID;
  if (!lsAddr || !csrf) {
    return { conversationId: '', dispatchMode: 'prompt_only' };
  }
  try {
    const payload = {
      title: String(title || '').slice(0, 80),
      tags,
      prompt: [{ text: prompt }],
    };
    if (projectId) payload.projectId = projectId;

    const resp = await fetch(`http://${lsAddr}/product.v1.ConversationService/CreateConversation`, {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'Connect-Protocol-Version': '1',
        'x-antigravity-csrf-token': csrf,
      },
      body: JSON.stringify(payload),
    });
    if (resp.ok) {
      const data = await resp.json();
      const conversationId = data?.conversation?.id || '';
      if (conversationId) {
        return { conversationId, dispatchMode: 'conversation_started' };
      }
    }
  } catch {
    // Fallback to prompt_only
  }
  return { conversationId: '', dispatchMode: 'prompt_only' };
}

const ACTIVE_PUBLISH_TASKS = new Set();

function runCmdAsync(cmd, args, cwd, timeoutMs = 120000) {
  return new Promise((resolve) => {
    let stdout = '';
    let stderr = '';
    let settled = false;
    const child = spawn(cmd, args, {
      cwd,
      windowsHide: true,
      env: { ...process.env, PYTHONIOENCODING: 'utf-8' },
    });
    const timer = timeoutMs > 0
      ? setTimeout(() => {
        if (!settled) {
          settled = true;
          try { child.kill(); } catch {}
          resolve({ ok: false, code: -1, stdout, stderr: `${stderr}\n命令执行超时 (${Math.round(timeoutMs / 1000)}s)` });
        }
      }, timeoutMs)
      : null;

    child.stdout?.on('data', (chunk) => { stdout += chunk.toString('utf8'); });
    child.stderr?.on('data', (chunk) => { stderr += chunk.toString('utf8'); });
    child.on('error', (err) => {
      if (settled) return;
      settled = true;
      if (timer) clearTimeout(timer);
      resolve({ ok: false, code: -1, stdout, stderr: err?.message || String(err) });
    });
    child.on('close', (code) => {
      if (settled) return;
      settled = true;
      if (timer) clearTimeout(timer);
      resolve({ ok: code === 0, code: code ?? -1, stdout, stderr });
    });
  });
}

function resolveGlabBin() {
  if (process.platform === 'win32') {
    const homeBin = path.join(process.env.USERPROFILE || '', '.glab-bin', 'glab.exe');
    if (fs.existsSync(homeBin)) return homeBin;
  }
  return 'glab';
}

async function resolvePythonBin(cwd) {
  for (const bin of process.platform === 'win32' ? ['python', 'python3'] : ['python3', 'python']) {
    const res = await runCmdAsync(bin, ['--version'], cwd, 5000);
    if (res.ok) return bin;
  }
  return '';
}

async function mergeMrWithRetry(glabBin, mrIid, cwd) {
  const tryOnce = async () => {
    let res = await runCmdAsync(glabBin, ['mr', 'merge', String(mrIid), '--yes', '--auto-merge=false'], cwd, 30000);
    let out = `${res.stdout || ''}\n${res.stderr || ''}`.trim();
    if (res.ok) return { ok: true, out, isConflict: false };
    if (/unknown flag|bad flag/i.test(out)) {
      res = await runCmdAsync(glabBin, ['mr', 'merge', String(mrIid), '--yes'], cwd, 30000);
      out = `${res.stdout || ''}\n${res.stderr || ''}`.trim();
      if (res.ok) return { ok: true, out, isConflict: false };
    }
    const isConflict = /conflict|cannot be merged due to conflict|resolve the conflict/i.test(out);
    const isRetryable = /\b(422|405|406)\b|branch cannot be merged|checking|unchecked|not mergeable yet/i.test(out);
    return { ok: false, out, isConflict, isRetryable };
  };

  let delay = 1500;
  let last = { ok: false, out: '', isConflict: false };
  for (let i = 0; i < 7; i += 1) {
    await new Promise((r) => setTimeout(r, delay));
    last = await tryOnce();
    if (last.ok || last.isConflict || !last.isRetryable) {
      return last;
    }
    // 探测 GitLab MR 详情确认是否真冲突
    const detail = await runCmdAsync(glabBin, ['api', `projects/:id/merge_requests/${mrIid}`], cwd, 15000);
    if (detail.ok) {
      try {
        const info = JSON.parse(detail.stdout);
        if (info.has_conflicts === true || info.detailed_merge_status === 'conflict') {
          return { ok: false, out: 'GitLab 检测到合并冲突 (has_conflicts: true)', isConflict: true };
        }
      } catch {}
    }
    delay = Math.min(Math.round(delay * 1.6), 8000);
  }
  return last;
}

async function runDirectPublishPipeline(task, repoRoot, wtPath) {
  const targetDir = wtPath && fs.existsSync(wtPath) ? wtPath : repoRoot;
  const branch = String(task.branchName || '').trim();
  const glabBin = resolveGlabBin();

  const stepProgress = (percent, text) => {
    try {
      updateTaskStatus({
        id: task.id,
        status: 'running',
        worktreePath: wtPath || task.worktreePath,
        conversationId: `local-publish-${task.id}`,
        progressPercent: percent,
        progressText: text,
        lastError: '',
      });
    } catch {}
  };

  try {
    // 1. 推送分支到远端
    stepProgress(15, `正在推送分支 ${branch} 到 origin...`);
    const pushRes = await runCmdAsync('git', ['push', '-u', 'origin', branch], targetDir, 60000);
    if (!pushRes.ok) {
      throw new Error(`推送分支失败：${(pushRes.stderr || pushRes.stdout || '').trim().slice(0, 300)}`);
    }

    // 2. 拉取最新 origin/test 判断增量并创建/合并 MR
    stepProgress(35, `已推送 ${branch}，正在检查与 test 的差异并创建 MR...`);
    await runCmdAsync('git', ['fetch', 'origin', 'test'], targetDir, 30000);
    const aheadRes = await runCmdAsync('git', ['rev-list', '--count', `origin/test..${branch}`], targetDir, 10000);
    const aheadCount = aheadRes.ok ? Number.parseInt(aheadRes.stdout.trim(), 10) : 1;

    let mrNote = '已合并到 test';
    if (aheadCount === 0) {
      mrNote = 'test 已包含该分支代码（跳过重复 MR）';
    } else {
      const commitSubjRes = await runCmdAsync('git', ['log', '-1', '--format=%s', branch], targetDir, 10000);
      const mrTitle = ((commitSubjRes.ok && commitSubjRes.stdout.trim()) || task.title || `feat: merge ${branch}`).slice(0, 240);
      const createRes = await runCmdAsync(
        glabBin,
        ['mr', 'create', '--source-branch', branch, '--target-branch', 'test', '--title', mrTitle, '--yes'],
        targetDir,
        30000
      );
      const createOut = `${createRes.stdout || ''}\n${createRes.stderr || ''}`.trim();
      let mrIid = '';
      let mrUrl = '';

      if (createRes.ok) {
        mrUrl = (createOut.match(/https?:\/\/[^\s]+/) || [])[0] || '';
        mrIid = (createOut.match(/\/merge_requests\/(\d+)/) || [])[1] || '';
      } else if (/already exists/i.test(createOut)) {
        mrIid = (createOut.match(/!(\d+)/) || createOut.match(/\/merge_requests\/(\d+)/) || [])[1] || '';
        mrUrl = (createOut.match(/https?:\/\/[^\s]+/) || [])[0] || '';
      } else {
        throw new Error(`创建 MR 到 test 失败：${createOut.slice(0, 300)}`);
      }

      if (!mrIid) {
        throw new Error(`创建 MR 成功但未能解析 MR 编号：${createOut.slice(0, 300)}`);
      }

      stepProgress(50, `已创建 MR !${mrIid}，正在等待 GitLab 自动合入 test...`);
      const mergeRes = await mergeMrWithRetry(glabBin, mrIid, targetDir);
      if (!mergeRes.ok) {
        if (mergeRes.isConflict) {
          throw new Error(
            `与 test 存在代码冲突（MR !${mrIid}${mrUrl ? ` ${mrUrl}` : ''}），请在对话中执行 /hjerp-devcollab-fix 4.2 建临时分支 merge/${branch}-to-test 解冲突后合并。`
          );
        }
        throw new Error(`自动合并 MR !${mrIid} 失败：${mergeRes.out.slice(0, 300)}`);
      }
      mrNote = `MR !${mrIid} 已合入 test`;
    }

    // 3. 触发并轮询 Jenkins 测试环境构建
    let jenkinsNote = '';
    const jenkinsScript = path.join(repoRoot, 'ai', 'skills', 'hjerp-devcollab-fix', 'scripts', 'jenkins_build.py');
    const jenkinsCfg = path.join(repoRoot, '.jenkins.local.json');
    if (fs.existsSync(jenkinsScript) && fs.existsSync(jenkinsCfg)) {
      const pyBin = await resolvePythonBin(repoRoot);
      if (!pyBin) {
        jenkinsNote = '（未检测到 python，跳过 Jenkins 自动触发）';
      } else {
        stepProgress(70, `${mrNote}，正在触发并等待 Jenkins 测试环境构建...`);
        const jkRes = await runCmdAsync(pyBin, [jenkinsScript, '--env', 'test'], repoRoot, 660000);
        const jkOut = `${jkRes.stdout || ''}\n${jkRes.stderr || ''}`.trim();
        const buildMatch = jkOut.match(/build #(\d+)/i) || jkOut.match(/nextBuildNumber=(\d+)/i);
        const buildNum = buildMatch ? `#${buildMatch[1]}` : '';
        if (!jkRes.ok) {
          throw new Error(`${mrNote}，但 Jenkins 构建失败${buildNum ? ` (${buildNum})` : ''}：${jkOut.slice(-300)}`);
        }
        jenkinsNote = `Jenkins k8s-test-erp-web ${buildNum} SUCCESS`.trim();
      }
    } else {
      jenkinsNote = '未配置 .jenkins.local.json（已跳过 Jenkins 构建）';
    }

    // 4. 若关联 DevCollab 缺陷，自动回传日志并 submit_retest
    const dcItems = getTaskDevcollabItems(task);
    const defectItems = dcItems.filter((x) => x.kind === 'defect' || (!x.kind && task.devcollabKind === 'defect'));
    const dcScript = path.join(repoRoot, 'ai', 'skills', 'hjerp-devcollab-fix', 'scripts', 'devcollab_mcp.py');
    let dcNote = '';
    if (defectItems.length > 0 && fs.existsSync(dcScript)) {
      const pyBin = await resolvePythonBin(repoRoot);
      if (pyBin) {
        stepProgress(90, `${jenkinsNote}，正在回传 DevCollab 复测状态...`);
        const filesRes = await runCmdAsync('git', ['diff', '--name-only', `origin/master...${branch}`], targetDir, 10000);
        const files = filesRes.ok ? filesRes.stdout.split(/\r?\n/).map((s) => s.trim()).filter(Boolean) : [];
        const failedCodes = [];
        for (const it of defectItems) {
          const code = it.code || it.id;
          if (!code) continue;
          const dcArgs = [
            dcScript, 'retest',
            '--code', String(code),
            '--summary', `${task.title || branch}（${mrNote}）`,
            '--reason', `已修复并合入 test（${branch}，${jenkinsNote || mrNote}），请复测。`,
            '--jenkins', jenkinsNote || mrNote,
          ];
          if (files.length > 0) dcArgs.push('--files', ...files.slice(0, 20));
          const dcRes = await runCmdAsync(pyBin, dcArgs, repoRoot, 30000);
          if (!dcRes.ok) failedCodes.push(code);
        }
        dcNote = failedCodes.length > 0
          ? `；DevCollab 部分回传失败(${failedCodes.join(',')})`
          : `；已回传 ${defectItems.length} 项 DevCollab 待复测`;
      }
    }

    updateTaskStatus({
      id: task.id,
      status: 'done',
      worktreePath: wtPath || task.worktreePath,
      conversationId: '',
      progressPercent: 100,
      progressText: `发布完成：${mrNote} · ${jenkinsNote}${dcNote}`,
      lastError: '',
    });
  } catch (err) {
    updateTaskStatus({
      id: task.id,
      status: 'review',
      worktreePath: wtPath || task.worktreePath,
      conversationId: '',
      progressPercent: 0,
      progressText: '发布中断，请查看错误原因',
      lastError: err?.message || String(err),
    });
  } finally {
    ACTIVE_PUBLISH_TASKS.delete(task.id);
  }
}

async function publishAndRetestTool(args = {}) {
  const state = loadState();
  const task = state.tasks.find(
    (t) => (args.id && t.id === args.id) || (args.branchName && t.branchName === args.branchName)
  );
  if (!task) throw new Error('未找到对应任务');
  if (!String(task.branchName || '').trim()) {
    throw new Error('该任务未配置分支名，无法发布到 test');
  }
  if (ACTIVE_PUBLISH_TASKS.has(task.id)) {
    return {
      ok: true,
      taskId: task.id,
      branchName: task.branchName,
      dispatchMode: 'direct_pipeline',
      message: `${task.branchName} 正在后台执行合并与 Jenkins 构建，请稍候刷新查看进度。`,
    };
  }
  const repoRoot = resolveRepoRoot(args.repoPath || task.repoPath);
  if (!repoRoot) throw new Error('未找到有效的 Git 仓库路径');
  const wtPath = task.worktreePath && fs.existsSync(task.worktreePath) ? task.worktreePath : '';
  const checkDir = wtPath || repoRoot;
  const st = runGit(['status', '--porcelain'], checkDir, 4000);
  const dirtyFiles = st.ok && st.stdout.trim() ? st.stdout.split(/\r?\n/).filter(Boolean) : [];
  if (dirtyFiles.length > 0 && !args.allowDirty) {
    return {
      ok: false,
      dirtyCount: dirtyFiles.length,
      dirtyFiles: dirtyFiles.slice(0, 20),
      message: `目录 ${checkDir} 存在 ${dirtyFiles.length} 个未提交改动，请先提交或清理后再发布到 test。`,
    };
  }

  ACTIVE_PUBLISH_TASKS.add(task.id);
  updateTaskStatus({
    id: task.id,
    status: 'running',
    worktreePath: wtPath || task.worktreePath,
    conversationId: `local-publish-${task.id}`,
    progressPercent: 10,
    progressText: `开始发布 ${task.branchName}（推送 → 合并 test → Jenkins 构建）...`,
    lastError: '',
  });

  // 后台异步执行真实合并与构建流水线，不阻塞 MCP 响应
  setImmediate(() => {
    runDirectPublishPipeline(task, repoRoot, wtPath);
  });

  return {
    ok: true,
    taskId: task.id,
    branchName: task.branchName,
    repoRoot,
    worktreePath: wtPath,
    dispatchMode: 'direct_pipeline',
    devcollabItems: getTaskDevcollabItems(task),
    message: `已在后台启动 ${task.branchName} 发布流水线：推送分支 → 自动 MR 合入 test → Jenkins 测试环境构建。`,
  };
}

async function dispatchTask(args) {
  const cfg = loadConfig();
  const maxConcurrency = Math.min(5, Math.max(1, Number.parseInt(cfg.maxConcurrency, 10) || 2));
  // 派发前自动回收僵尸/超时 running 任务，避免并发槽被永久占满
  await reconcileRunningTasks();
  const state = loadState();
  const task = state.tasks.find(
    (t) => (args.id && t.id === args.id) || (args.branchName && t.branchName === args.branchName)
  );
  if (!task) throw new Error('未找到对应任务');

  const runningTasks = state.tasks.filter((t) => t.status === 'running' && t.id !== task.id);
  if (!args.force && runningTasks.length >= maxConcurrency) {
    return {
      queued: true,
      task,
      runningCount: runningTasks.length,
      maxConcurrency,
      message: `当前已有 ${runningTasks.length}/${maxConcurrency} 个任务正在并行执行，任务 ${task.branchName || task.id} 已保留在队列中排队，前序任务完成后将自动接力执行。`,
    };
  }

  const repoRoot = resolveRepoRoot(args.repoPath || task.repoPath);
  if (!repoRoot) throw new Error('未找到有效的 Git 仓库路径');
  if (!String(task.branchName || '').trim()) {
    const derived = deriveDevcollabBranchName(task, cfg);
    if (derived) {
      task.branchName = derived;
      bindTaskWorktree(task.id, { branchName: derived });
    } else {
      throw new Error('该任务尚未确定目标分支名，请先在审阅台点击「编辑」填写分支名后再派发。');
    }
  }

  let wtPath = task.worktreePath;
  if (!wtPath || !fs.existsSync(wtPath)) {
    const created = await createOrRenameBranch({
      action: 'create',
      repoPath: repoRoot,
      branchName: task.branchName,
      taskId: task.id,
    });
    wtPath = created.worktreePath;
    // 确保 node_modules 硬链克隆尽量就绪，减少后台 AI 启动即跑 eslint/dev 撞空目录
    await prepareWorktreeEnv(repoRoot, wtPath, { maxWaitMs: 15000 });
  } else {
    await prepareWorktreeEnv(repoRoot, wtPath, { maxWaitMs: 15000 });
  }

  // DevCollab 新任务或历史 Bug 建分支时，自动无损回写到本地 Excel 表格（去重、锁文件安全跳过不阻断开发）
  let sheetWriteBackNote = '';
  const latestTask = loadState().tasks.find((t) => t.id === task.id) || task;
  if ((latestTask.devcollabId || latestTask.isHistoricalBug) && !latestTask.sheetSynced && cfg.autoWriteBackSheet !== false) {
    try {
      const wb = appendSheetRowTool({ id: task.id, repoPath: repoRoot });
      if (wb.ok && wb.appended) {
        sheetWriteBackNote = ` ${wb.message}`;
      } else if (wb.locked) {
        sheetWriteBackNote = ` （提示：${wb.message}）`;
      }
    } catch {
      // 回写表格失败不阻断派发
    }
  }

  const prompt = buildAutoTaskPrompt(task, repoRoot, wtPath, cfg);

  // Try creating a background Antigravity conversation directly via ConversationService
  const { conversationId, dispatchMode } = await createBackgroundConversation(
    `[Auto] ${task.branchName} ${task.title}`,
    prompt,
    ['session-worktree-auto']
  );

  if (dispatchMode === 'conversation_started') {
    updateTaskStatus({
      id: task.id,
      status: 'running',
      worktreePath: wtPath,
      conversationId,
      progressText: '已启动后台会话，准备读取需求与代码',
      progressPercent: 5,
      lastError: '',
    });
  } else {
    // MCP 进程未拿到 ConversationService 凭据时，严禁假标为 running；
    // 保留 pending 状态并回写已就绪的 worktreePath，由面板/调用方通过宿主对话兜底创建新会话。
    updateTaskStatus({
      id: task.id,
      status: 'pending',
      worktreePath: wtPath,
      lastError: '',
    });
  }

  withStateLock(() => {
    const s2 = loadState();
    s2.lastRunAt = new Date().toISOString();
    saveState(s2);
  });

  return {
    taskId: task.id,
    branchName: task.branchName,
    title: task.title,
    worktreePath: wtPath,
    conversationId,
    dispatchMode,
    requiresConversationStart: dispatchMode !== 'conversation_started',
    prompt,
    message:
      (dispatchMode === 'conversation_started'
        ? `已创建 Worktree 并启动后台会话（${conversationId}）自动执行，完成后将进入待审阅状态。`
        : `Worktree 已就绪（${wtPath}），正在通过宿主对话拉起独立后台会话...`) + sheetWriteBackNote,
  };
}

async function getDashboardState(args = {}) {
  const config = loadConfig();
  await reconcileRunningTasks();
  const repoRoot = resolveRepoRoot(args.repoPath);
  if (repoRoot) recordRecentRepo(repoRoot);
  const devMap = syncDevServersState();
  const freshState = loadState();
  const worktrees = repoRoot ? listWorktrees(repoRoot, config) : [];
  const { baseRef } = repoRoot ? resolveBaseRef(repoRoot, config, true) : { baseRef: config.baseBranch };

  const envOptionsCache = new Map();
  const getCachedEnvOptions = (dir) => {
    const key = normalizeComparePath(dir);
    if (!key) return [];
    if (!envOptionsCache.has(key)) {
      envOptionsCache.set(key, getPublicDevEnvOptions(dir));
    }
    return envOptionsCache.get(key);
  };
  const repoDevEnvOptions = repoRoot ? getCachedEnvOptions(repoRoot) : [];

  const enrichedWorktrees = worktrees.map((w) => ({
    ...w,
    devEnvOptions: w.isMain ? [] : getCachedEnvOptions(w.path || repoRoot),
  }));

  const enrichedTasks = freshState.tasks.map((t) => {
    const matchedWt = enrichedWorktrees.find(
      (w) =>
        (!w.isMain && t.worktreePath && normalizeComparePath(w.path) === normalizeComparePath(t.worktreePath)) ||
        (!w.isMain && t.branchName && w.branch === t.branchName)
    );
    const activeWtPath = matchedWt ? matchedWt.path : (t.worktreePath && fs.existsSync(t.worktreePath) ? t.worktreePath : '');
    const devServer = activeWtPath ? (devMap[normalizeComparePath(activeWtPath)] || null) : null;
    const taskEnvOptions = getCachedEnvOptions(activeWtPath || t.repoPath || repoRoot);
    return {
      ...t,
      activeWorktreePath: activeWtPath,
      devServer,
      devEnvOptions: taskEnvOptions,
    };
  });

  return {
    pluginVersion: readLocalPluginVersion(),
    repoRoot,
    baseRef: baseRef || config.baseBranch,
    config,
    patrolPrompt: buildPatrolPrompt(config),
    recentRepos: freshState.recentRepos,
    worktrees: enrichedWorktrees,
    tasks: enrichedTasks,
    devServers: devMap,
    devEnvOptions: repoDevEnvOptions,
    lastSyncAt: freshState.lastSyncAt,
    lastRunAt: freshState.lastRunAt,
    viewMode: args.mode || 'panel',
    initialTab: args.initialTab || 'queue',
    currentWorktreePath: args.currentWorktreePath ? normalizeDisplayPath(args.currentWorktreePath) : '',
    currentBranch: args.currentBranch || '',
  };
}

function readLocalPluginVersion() {
  try {
    const raw = fs.readFileSync(PLUGIN_MANIFEST_PATH, 'utf8').replace(/^\uFEFF/, '');
    const parsed = JSON.parse(raw);
    return String(parsed?.version || '0.0.0').trim().replace(/^v/i, '') || '0.0.0';
  } catch {
    return '0.0.0';
  }
}

function parseSemverTuple(raw) {
  const m = String(raw || '').trim().replace(/^v/i, '').match(/(\d+)\.(\d+)\.(\d+)/);
  return m ? [Number(m[1]), Number(m[2]), Number(m[3])] : [0, 0, 0];
}

function compareSemver(a, b) {
  const pa = parseSemverTuple(a);
  const pb = parseSemverTuple(b);
  for (let i = 0; i < 3; i += 1) {
    if (pa[i] !== pb[i]) return pa[i] - pb[i];
  }
  return 0;
}

function fileSha256(filePath) {
  try {
    return crypto.createHash('sha256').update(fs.readFileSync(filePath)).digest('hex');
  } catch {
    return '';
  }
}

function extractZipBuffer(buf, destDir) {
  let eocd = -1;
  const minOffset = Math.max(0, buf.length - 65557);
  for (let i = buf.length - 22; i >= minOffset; i -= 1) {
    if (buf.readUInt32LE(i) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) throw new Error('下载的压缩包格式无效（未找到 ZIP EOCD）');

  const cdCount = buf.readUInt16LE(eocd + 10);
  const cdOffset = buf.readUInt32LE(eocd + 16);
  const resolvedDest = path.resolve(destDir);
  let pos = cdOffset;

  for (let i = 0; i < cdCount; i += 1) {
    if (buf.readUInt32LE(pos) !== 0x02014b50) {
      throw new Error(`ZIP Central Directory 损坏 (index=${i})`);
    }
    const method = buf.readUInt16LE(pos + 10);
    const compSize = buf.readUInt32LE(pos + 20);
    const nameLen = buf.readUInt16LE(pos + 28);
    const extraLen = buf.readUInt16LE(pos + 30);
    const commentLen = buf.readUInt16LE(pos + 32);
    const localOffset = buf.readUInt32LE(pos + 42);
    const entryName = buf.subarray(pos + 46, pos + 46 + nameLen).toString('utf8').replace(/\\/g, '/');
    pos += 46 + nameLen + extraLen + commentLen;

    if (!entryName || entryName.endsWith('/')) continue;
    const safePath = path.resolve(resolvedDest, entryName);
    if (!safePath.startsWith(resolvedDest + path.sep)) {
      throw new Error(`非法压缩包路径：${entryName}`);
    }

    const lNameLen = buf.readUInt16LE(localOffset + 26);
    const lExtraLen = buf.readUInt16LE(localOffset + 28);
    const dataStart = localOffset + 30 + lNameLen + lExtraLen;
    const raw = buf.subarray(dataStart, dataStart + compSize);

    let out;
    if (method === 0) out = raw;
    else if (method === 8) out = zlib.inflateRawSync(raw);
    else throw new Error(`不支持的压缩方式 method=${method} (${entryName})`);

    fs.mkdirSync(path.dirname(safePath), { recursive: true });
    fs.writeFileSync(safePath, out);
  }
}

async function fetchJsonWithTimeout(url, headers = {}, timeoutMs = 8000) {
  const res = await fetch(url, {
    headers: { 'User-Agent': 'session-worktree-updater', 'Cache-Control': 'no-cache', ...headers },
    signal: AbortSignal.timeout(timeoutMs),
  });
  if (!res.ok) throw new Error(`HTTP ${res.status}`);
  return res.json();
}

async function fetchRemotePluginRelease() {
  const fallbackDownloadUrl = `https://github.com/${UPDATE_REPO}/releases/latest/download/${UPDATE_ASSET_NAME}`;
  const fallbackReleaseUrl = `https://github.com/${UPDATE_REPO}/releases`;
  const errors = [];

  try {
    const release = await fetchJsonWithTimeout(
      `https://api.github.com/repos/${UPDATE_REPO}/releases/latest`,
      { Accept: 'application/vnd.github+json' },
      7000
    );
    const rawTag = String(release?.tag_name || '').trim();
    const ver = rawTag.replace(/^v/i, '');
    if (ver) {
      const assets = Array.isArray(release?.assets) ? release.assets : [];
      const asset = assets.find((a) => a?.name === UPDATE_ASSET_NAME)
        || assets.find((a) => String(a?.name || '').endsWith('.zip'));
      return {
        remoteVersion: ver,
        tagName: rawTag || `v${ver}`,
        downloadUrl: asset?.browser_download_url || fallbackDownloadUrl,
        releaseUrl: release?.html_url || fallbackReleaseUrl,
        notes: String(release?.body || '').trim(),
        publishedAt: release?.published_at || '',
      };
    }
  } catch (err) {
    errors.push(`GitHub API: ${err?.message || err}`);
  }

  const rawManifestUrls = [
    `https://raw.githubusercontent.com/${UPDATE_REPO}/main/plugins/session-worktree/plugin.json?t=${Date.now()}`,
    `https://ghfast.top/https://raw.githubusercontent.com/${UPDATE_REPO}/main/plugins/session-worktree/plugin.json?t=${Date.now()}`,
  ];
  for (const url of rawManifestUrls) {
    try {
      const manifest = await fetchJsonWithTimeout(url, {}, 7000);
      const ver = String(manifest?.version || '').trim().replace(/^v/i, '');
      if (ver) {
        return {
          remoteVersion: ver,
          tagName: `v${ver}`,
          downloadUrl: fallbackDownloadUrl,
          releaseUrl: fallbackReleaseUrl,
          notes: '',
          publishedAt: '',
        };
      }
    } catch (err) {
      errors.push(`${url.includes('ghfast.top') ? '镜像' : 'Raw'}: ${err?.message || err}`);
    }
  }

  throw new Error(`无法获取远端版本信息（${errors.join('；')}）`);
}

async function checkPluginUpdate(args = {}) {
  const localVersion = readLocalPluginVersion();
  const force = Boolean(args?.force);
  const now = Date.now();

  if (!force && pluginUpdateCache && now - pluginUpdateCache.at < UPDATE_CACHE_TTL_MS) {
    const cached = pluginUpdateCache.data;
    return {
      ...cached,
      localVersion,
      hasUpdate: compareSemver(cached.remoteVersion, localVersion) > 0,
      fromCache: true,
    };
  }

  try {
    const remote = await fetchRemotePluginRelease();
    const hasUpdate = compareSemver(remote.remoteVersion, localVersion) > 0;
    const out = {
      ok: true,
      localVersion,
      remoteVersion: remote.remoteVersion,
      tagName: remote.tagName,
      hasUpdate,
      releaseUrl: remote.releaseUrl,
      downloadUrl: remote.downloadUrl,
      notes: remote.notes,
      publishedAt: remote.publishedAt,
      checkedAt: new Date(now).toISOString(),
      message: hasUpdate
        ? `发现新版本 v${remote.remoteVersion}（当前 v${localVersion}）`
        : `当前已是最新版本 v${localVersion}`,
    };
    pluginUpdateCache = { at: now, data: out };
    return out;
  } catch (err) {
    return {
      ok: false,
      localVersion,
      remoteVersion: '',
      hasUpdate: false,
      releaseUrl: `https://github.com/${UPDATE_REPO}/releases`,
      downloadUrl: `https://github.com/${UPDATE_REPO}/releases/latest/download/${UPDATE_ASSET_NAME}`,
      notes: '',
      checkedAt: new Date(now).toISOString(),
      error: err?.message || String(err),
      message: err?.message || '检查更新失败',
    };
  }
}

async function downloadUpdateZip(downloadUrl) {
  const fallbackDirect = `https://github.com/${UPDATE_REPO}/releases/latest/download/${UPDATE_ASSET_NAME}`;
  const candidates = [];
  const pushUnique = (u) => {
    if (u && !candidates.includes(u)) candidates.push(u);
  };
  pushUnique(downloadUrl);
  pushUnique(fallbackDirect);
  if (downloadUrl && !downloadUrl.startsWith('https://ghfast.top/')) {
    pushUnique(`https://ghfast.top/${downloadUrl}`);
  }
  pushUnique(`https://ghfast.top/${fallbackDirect}`);

  const errors = [];
  for (const url of candidates) {
    try {
      const resp = await fetch(url, {
        headers: { 'User-Agent': 'session-worktree-updater' },
        redirect: 'follow',
        signal: AbortSignal.timeout(35000),
      });
      if (!resp.ok) {
        errors.push(`${url.includes('ghfast.top') ? '镜像' : '直连'} HTTP ${resp.status}`);
        continue;
      }
      const buf = Buffer.from(await resp.arrayBuffer());
      if (buf.length < 22) {
        errors.push(`${url.includes('ghfast.top') ? '镜像' : '直连'} 返回内容过短`);
        continue;
      }
      return { buf, usedUrl: url };
    } catch (err) {
      errors.push(`${url.includes('ghfast.top') ? '镜像' : '直连'} ${err?.message || err}`);
    }
  }
  throw new Error(`下载更新包失败（${errors.join('；')}）`);
}

function runInstallScriptAsync(scriptPath, targetConfigDir) {
  return new Promise((resolve, reject) => {
    execFile(
      process.execPath,
      [scriptPath, '--non-interactive', `--target-config=${targetConfigDir}`],
      { timeout: 60000, windowsHide: true, maxBuffer: 4 * 1024 * 1024 },
      (err, stdout, stderr) => {
        if (err) {
          const detail = String(stderr || stdout || err.message || err).trim();
          reject(new Error(`安装脚本执行失败：${detail.slice(-400)}`));
        } else {
          resolve(String(stdout || '').trim());
        }
      }
    );
  });
}

async function applyPluginUpdate(args = {}) {
  if (pluginUpdatingLock) {
    throw new Error('正在执行更新，请稍候完成后再试');
  }
  pluginUpdatingLock = true;
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'session-worktree-update-'));
  try {
    const force = Boolean(args?.force);
    const previousVersion = readLocalPluginVersion();
    const check = await checkPluginUpdate({ force: true });

    if (!force && check.ok && !check.hasUpdate) {
      return {
        ok: true,
        updated: false,
        upToDate: true,
        previousVersion,
        version: previousVersion,
        remoteVersion: check.remoteVersion,
        needsRestart: false,
        releaseUrl: check.releaseUrl,
        notes: check.notes || '',
        message: `当前已是最新版本 v${previousVersion}，无需更新。`,
      };
    }

    const downloadUrl = check.downloadUrl
      || `https://github.com/${UPDATE_REPO}/releases/latest/download/${UPDATE_ASSET_NAME}`;

    const beforeServerHash = fileSha256(__filename);
    const beforeUiHash = fileSha256(UI_HTML_PATH);

    const { buf, usedUrl } = await downloadUpdateZip(downloadUrl);
    extractZipBuffer(buf, tmpDir);

    const candidateScripts = [
      path.join(tmpDir, 'session-worktree-plugin', 'install.mjs'),
      path.join(tmpDir, 'install.mjs'),
    ];
    let installScript = candidateScripts.find((p) => fs.existsSync(p)) || '';
    if (!installScript) {
      const entries = fs.readdirSync(tmpDir, { withFileTypes: true });
      for (const entry of entries) {
        if (entry.isDirectory()) {
          const nested = path.join(tmpDir, entry.name, 'install.mjs');
          if (fs.existsSync(nested)) {
            installScript = nested;
            break;
          }
        }
      }
    }
    if (!installScript) {
      throw new Error('更新包结构异常：未找到 install.mjs');
    }

    await runInstallScriptAsync(installScript, CONFIG_ROOT_DIR);

    const newVersion = readLocalPluginVersion();
    const afterServerHash = fileSha256(__filename);
    const afterUiHash = fileSha256(UI_HTML_PATH);
    const needsRestart = Boolean(beforeServerHash && afterServerHash && beforeServerHash !== afterServerHash);
    const uiChanged = Boolean(beforeUiHash && afterUiHash && beforeUiHash !== afterUiHash);

    pluginUpdateCache = null;

    const restartTip = needsRestart
      ? '后端服务已更新，请在 Antigravity 的 Plugins > Installed > MCP Servers 中重启 session-worktree_worktree（或重开会话）生效。'
      : uiChanged
        ? '界面文件已更新，关闭并重新打开面板即可加载新版界面。'
        : '所有文件均已与最新版本同步。';

    return {
      ok: true,
      updated: true,
      upToDate: false,
      previousVersion,
      version: newVersion,
      remoteVersion: check.remoteVersion || newVersion,
      needsRestart,
      uiChanged,
      usedMirror: usedUrl.includes('ghfast.top'),
      releaseUrl: check.releaseUrl || `https://github.com/${UPDATE_REPO}/releases`,
      notes: check.notes || '',
      message: `已更新至 v${newVersion}！${restartTip}`,
    };
  } finally {
    pluginUpdatingLock = false;
    try {
      fs.rmSync(tmpDir, { recursive: true, force: true });
    } catch {
      // ignore cleanup error
    }
  }
}

// ============================================================================
// MCP Tool Definitions
// ============================================================================
const TOOLS = [
  {
    name: 'open_worktree_panel',
    title: 'AI 需求自动巡检台',
    description: '打开 AI 需求自动巡检台可视化面板（需求队列审阅台、巡检规则与设置、隔离分支状态）。',
    inputSchema: {
      type: 'object',
      properties: {
        repoPath: { type: 'string', description: '可选：指定 Git 仓库路径' },
        initialTab: { type: 'string', enum: ['queue', 'settings', 'workspace'], description: '默认打开的标签页' },
        currentWorktreePath: { type: 'string', description: '当前会话所在隔离目录路径' },
        currentBranch: { type: 'string', description: '当前会话所在分支名' },
      },
    },
    _meta: {
      ui: { resourceUri: APP_URI },
      'com.google.antigravity/ui': {
        entrypoints: [
          { type: 'aux_pane', title: 'AI 需求自动巡检台' },
          { type: 'global', title: 'AI 需求自动巡检台' },
        ],
      },
    },
  },
  {
    name: 'open_branch_prompt',
    title: '新会话分支设置弹窗',
    description: '在当前对话中内联渲染“新会话建分支”可视化卡片，供用户输入新分支名或从表格需求一键带出分支名。',
    inputSchema: {
      type: 'object',
      properties: {
        repoPath: { type: 'string', description: '主仓库根目录路径' },
        currentWorktreePath: { type: 'string', description: '当前会话已创建的临时 worktree 路径' },
        currentBranch: { type: 'string', description: '当前临时分支名' },
      },
    },
    _meta: {
      ui: { resourceUri: APP_URI },
    },
  },
  {
    name: 'get_dashboard_state',
    title: '获取面板完整状态',
    description: '读取仓库 Worktree 列表、未提交状态、本地需求任务队列与插件配置。',
    inputSchema: {
      type: 'object',
      properties: {
        repoPath: { type: 'string' },
      },
    },
  },
  {
    name: 'create_or_rename_branch',
    title: '创建或重命名 Worktree 分支',
    description: '将指定 Worktree 的分支重命名，或基于最新 master 创建新的独立 Worktree 分支。',
    inputSchema: {
      type: 'object',
      properties: {
        action: { type: 'string', enum: ['rename', 'create'] },
        repoPath: { type: 'string' },
        worktreePath: { type: 'string' },
        branchName: { type: 'string' },
        baseBranch: { type: 'string' },
        taskId: { type: 'string' },
      },
      required: ['branchName'],
    },
  },
  {
    name: 'remove_worktree',
    title: '安全移除 Worktree',
    description: '检查未提交改动并安全移除指定 Worktree，可选同时删除本地分支。',
    inputSchema: {
      type: 'object',
      properties: {
        repoPath: { type: 'string' },
        worktreePath: { type: 'string' },
        branchName: { type: 'string' },
        force: { type: 'boolean' },
        deleteBranch: { type: 'boolean' },
        forceDeleteBranch: { type: 'boolean' },
      },
      required: ['worktreePath'],
    },
  },
  {
    name: 'prune_worktrees',
    title: '清理失效 Worktree 引用',
    description: '在目标仓库执行 git worktree prune。',
    inputSchema: {
      type: 'object',
      properties: {
        repoPath: { type: 'string' },
      },
    },
  },
  {
    name: 'get_worktree_diff',
    title: '查看分支/Worktree 改动详情与前后对比',
    description: '获取指定分支或 Worktree 的提交记录、改动文件列表及逐行前后代码 Diff，用于审阅（即使临时 Worktree 已清理也可按 branchName 精确查看）。',
    inputSchema: {
      type: 'object',
      properties: {
        repoPath: { type: 'string' },
        worktreePath: { type: 'string' },
        branchName: { type: 'string' },
        filePath: { type: 'string' },
      },
    },
  },
  {
    name: 'save_config',
    title: '保存插件配置',
    description: '更新 session-worktree 的配置项（基准分支、分支前缀、企微表格地址、模式开关等）。',
    inputSchema: {
      type: 'object',
      properties: {
        config: { type: 'object' },
      },
      required: ['config'],
    },
  },
  {
    name: 'upsert_tasks',
    title: '同步或导入需求任务',
    description: '批量新增或更新需求任务队列（支持字段：branchName、title、docUrl、apiDocUrl、zentaoUrl、remark、aiFlag、status）。',
    inputSchema: {
      type: 'object',
      properties: {
        tasks: { type: 'array', items: { type: 'object' } },
      },
      required: ['tasks'],
    },
  },
  {
    name: 'update_task_status',
    title: '更新任务状态与审阅摘要',
    description: '更新任务状态（pending / running / review / done / failed）、执行阶段进度及改动摘要。',
    inputSchema: {
      type: 'object',
      properties: {
        id: { type: 'string' },
        branchName: { type: 'string' },
        status: { type: 'string', enum: ['pending', 'running', 'review', 'done', 'failed'] },
        worktreePath: { type: 'string' },
        conversationId: { type: 'string' },
        progressText: { type: 'string', description: '当前执行阶段描述（用于面板实时展示进度）' },
        progressPercent: { type: 'number', description: '执行进度百分比（0~100）' },
        commitSummary: { type: 'string' },
        lastError: { type: 'string' },
      },
    },
  },
  {
    name: 'delete_task',
    title: '删除需求任务记录',
    description: '从本地队列中移除一条任务记录（不会删除 Git 分支）。',
    inputSchema: {
      type: 'object',
      properties: {
        id: { type: 'string' },
        branchName: { type: 'string' },
      },
    },
  },
  {
    name: 'dispatch_task',
    title: '派发任务到独立 Worktree 执行',
    description: '为待执行需求创建独立 Worktree 并配好运行环境，尝试自动拉起后台会话执行（本地 commit 后保留 Worktree 进入待审阅，不自动 push）。',
    inputSchema: {
      type: 'object',
      properties: {
        id: { type: 'string' },
        branchName: { type: 'string' },
        repoPath: { type: 'string' },
      },
    },
  },
  {
    name: 'prepare_worktree_env',
    title: '初始化 Worktree 独立运行环境',
    description: '为指定隔离目录自动挂接 node_modules 并离线检出子模块（隔离缓存），使其可直接独立运行。',
    inputSchema: {
      type: 'object',
      properties: {
        repoPath: { type: 'string' },
        worktreePath: { type: 'string' },
        branchName: { type: 'string' },
      },
    },
  },
  {
    name: 'start_worktree_dev',
    title: '后台启动 Worktree 独立预览服务',
    description: '在指定 Worktree 目录自动分配专属端口并在后台托管启动前端开发服务器（默认 Test 环境），支持多分支并行启动预览验收。',
    inputSchema: {
      type: 'object',
      properties: {
        repoPath: { type: 'string' },
        worktreePath: { type: 'string' },
        branchName: { type: 'string' },
        envMode: { type: 'string', description: '启动环境 key / scriptName / mode（如 test、newtest、uat、pre、prod 等，默认优先 test 或项目首个 dev 环境）' },
        port: { type: 'number', description: '可选：指定端口，不传则自动分配' },
      },
    },
  },
  {
    name: 'stop_worktree_dev',
    title: '停止 Worktree 后台预览服务',
    description: '精准停止指定 Worktree 正在后台运行的预览服务进程树。',
    inputSchema: {
      type: 'object',
      properties: {
        worktreePath: { type: 'string' },
        branchName: { type: 'string' },
      },
    },
  },
  {
    name: 'append_sheet_row',
    title: '无损回写新分支到本地 Excel 表格',
    description: '将新建的历史 Bug 或需求分支无损追加到本地 Excel (.xlsx) 对应工作表末尾（自动按分支名去重，100% 保留原有行背景色、样式与超链接）。',
    inputSchema: {
      type: 'object',
      properties: {
        id: { type: 'string', description: '可选：队列任务 ID（传入时自动读取该任务的分支与文档信息）' },
        filePath: { type: 'string', description: '可选：本地 .xlsx 文件路径，省略时自动取配置中的本地表格' },
        sheetName: { type: 'string', description: '可选：目标工作表名（如 erp_web / wms_web / wms_pda），省略时按 repoPath 自动映射' },
        repoPath: { type: 'string', description: '可选：仓库路径' },
        branchName: { type: 'string', description: '分支名称' },
        title: { type: 'string', description: '需求或缺陷说明' },
        zentaoUrl: { type: 'string', description: '禅道链接或单号' },
        docUrl: { type: 'string', description: '需求文档链接' },
        apiDocUrl: { type: 'string', description: '后端联调文档链接' },
        aiFlag: { type: 'string', description: '是否需要自动化开发（默认留空）' },
        remark: { type: 'string', description: '备注' },
      },
    },
  },
  {
    name: 'publish_and_retest',
    title: '合并 test 并构建提交复测',
    description: '校验已审阅任务分支工作区干净，生成「推送 → npm run mr 合入 test（含智能解冲突）→ Jenkins 构建 → DevCollab 回传日志并 submit_retest」的标准化闭环执行指令。',
    inputSchema: {
      type: 'object',
      properties: {
        id: { type: 'string', description: '队列任务 ID' },
        branchName: { type: 'string', description: '分支名称' },
        repoPath: { type: 'string', description: '可选：仓库路径' },
        allowDirty: { type: 'boolean', description: '是否允许未提交改动（默认 false）' },
      },
    },
  },
  {
    name: 'check_plugin_update',
    title: '检查插件新版本',
    description: '检查 wanqiswy/session-worktree-plugin 远端最新 Release 版本，对比本地版本号（支持国内镜像兜底）。',
    inputSchema: {
      type: 'object',
      properties: {
        force: { type: 'boolean', description: '是否忽略缓存强制向远端检测（默认 false）' },
      },
    },
  },
  {
    name: 'apply_plugin_update',
    title: '一键下载并安装插件更新',
    description: '自动下载最新 Release 压缩包（含国内镜像兜底），无损保留本地 config.json 与 data/state.json 并完成插件覆盖更新。',
    inputSchema: {
      type: 'object',
      properties: {
        force: { type: 'boolean', description: '即使版本号一致也强制重新下载安装（默认 false）' },
      },
    },
  },
];

async function handleToolCall(name, args = {}) {
  switch (name) {
    case 'open_worktree_panel': {
      const data = await getDashboardState({ ...args, mode: 'panel' });
      return {
        content: [
          {
            type: 'text',
            text: `已打开 AI 需求自动巡检台（仓库：${data.repoRoot || '未选择'}，共 ${data.tasks.length} 条需求任务，${data.worktrees.length} 个隔离工作区）。`,
          },
        ],
        structuredContent: data,
      };
    }
    case 'open_branch_prompt': {
      const data = await getDashboardState({ ...args, mode: 'create_branch', initialTab: 'workspace' });
      return {
        content: [
          {
            type: 'text',
            text: `已弹出新会话分支设置卡片（当前临时分支：${data.currentBranch || '未指定'}，隔离目录：${data.currentWorktreePath || '未指定'}）。请在上方卡片中输入目标分支名或选择需求。`,
          },
        ],
        structuredContent: data,
      };
    }
    case 'get_dashboard_state': {
      const data = await getDashboardState(args);
      return {
        content: [{ type: 'text', text: JSON.stringify(data) }],
        structuredContent: data,
      };
    }
    case 'create_or_rename_branch': {
      const res = await createOrRenameBranch(args);
      return {
        content: [{ type: 'text', text: res.message }],
        structuredContent: res,
      };
    }
    case 'remove_worktree': {
      const res = await removeWorktree(args);
      return {
        content: [{ type: 'text', text: res.message }],
        structuredContent: res,
      };
    }
    case 'prune_worktrees': {
      const repoRoot = resolveRepoRoot(args.repoPath);
      if (!repoRoot) throw new Error('未找到有效的 Git 仓库');
      const r = runGit(['worktree', 'prune'], repoRoot, 8000);
      if (!r.ok) throw new Error(r.stderr);
      return {
        content: [{ type: 'text', text: '已执行 git worktree prune 清理失效引用。' }],
        structuredContent: { ok: true, repoRoot },
      };
    }
    case 'get_worktree_diff': {
      const res = getWorktreeDiff(args);
      return {
        content: [{ type: 'text', text: res.diffStat || res.uncommitted || '无改动' }],
        structuredContent: res,
      };
    }
    case 'save_config': {
      const next = saveConfig(args.config || {});
      return {
        content: [{ type: 'text', text: `插件配置已保存，定时巡检已同步更新（${formatCronSummary(next.scheduleCron)}）。` }],
        structuredContent: { config: next },
      };
    }
    case 'upsert_tasks': {
      const res = upsertTasks(args);
      return {
        content: [{ type: 'text', text: `已同步任务队列：新增 ${res.added} 条，更新 ${res.updated} 条，共 ${res.total} 条。` }],
        structuredContent: res,
      };
    }
    case 'update_task_status': {
      const prevState = loadState();
      const prevTask = prevState.tasks.find(
        (t) => (args.id && t.id === args.id) || (args.branchName && t.branchName === args.branchName)
      );
      const prevStatus = prevTask ? prevTask.status : '';
      const task = updateTaskStatus(args);

      // 当前任务从 running 结束（review / done / failed）时，自动检查并发空位并接力派发下一个排队中的就绪任务
      let autoDispatched = null;
      let pendingRelay = null;
      if (prevStatus === 'running' && ['review', 'done', 'failed'].includes(task.status)) {
        try {
          await reconcileRunningTasks();
          const cfg = loadConfig();
          const maxConcurrency = Math.min(5, Math.max(1, Number.parseInt(cfg.maxConcurrency, 10) || 2));
          const curState = loadState();
          const runningCount = curState.tasks.filter((t) => t.status === 'running').length;
          if (runningCount < maxConcurrency) {
            // 严禁偷跑待人工确认的 DevCollab 独立项，且必须具备有效分支名与准入条件；单条异常继续尝试后续候选
            const candidates = [...curState.tasks]
              .reverse()
              .filter(
                (t) =>
                  t.status === 'pending' &&
                  t.id !== task.id &&
                  t.source !== 'devcollab' &&
                  Boolean(String(t.branchName || '').trim()) &&
                  (Boolean(String(t.apiDocUrl || '').trim()) || Boolean(t.frontendOnly))
              );
            for (const nextPending of candidates) {
              try {
                const res = await dispatchTask({ id: nextPending.id, repoPath: nextPending.repoPath });
                if (!res.queued && res.dispatchMode === 'conversation_started') {
                  autoDispatched = nextPending.branchName || nextPending.id;
                  break;
                } else if (!res.queued && res.requiresConversationStart) {
                  pendingRelay = {
                    taskId: res.taskId,
                    branchName: res.branchName,
                    title: res.title,
                    worktreePath: res.worktreePath,
                    prompt: res.prompt,
                  };
                  break;
                }
              } catch {
                // 单条候选异常跳过，继续尝试下一条合法任务
              }
            }
          }
        } catch {
          // 自动接力异常不阻塞主状态更新
        }
      }

      const relayNote = autoDispatched
        ? ` 已自动接力派发下一个排队任务：${autoDispatched}。`
        : pendingRelay
          ? ` 队列中有下一个就绪任务 ${pendingRelay.branchName}（Worktree 已就绪：${pendingRelay.worktreePath}），请通过 ConversationService/CreateConversation 为其启动新后台对话并回写 conversationId 与 status=running。`
          : '';
      return {
        content: [{ type: 'text', text: `已更新任务 ${task.branchName || task.id} 状态为 ${task.status}。${relayNote}` }],
        structuredContent: { task, autoDispatched, pendingRelay },
      };
    }
    case 'delete_task': {
      const res = deleteTask(args);
      return {
        content: [{ type: 'text', text: `已移除 ${res.deleted} 条任务记录。` }],
        structuredContent: res,
      };
    }
    case 'dispatch_task': {
      const res = await dispatchTask(args);
      return {
        content: [{ type: 'text', text: res.message }],
        structuredContent: res,
      };
    }
    case 'prepare_worktree_env': {
      const { repoRoot, worktreePath } = resolveTargetWorktree(args);
      const res = await prepareWorktreeEnv(repoRoot, worktreePath);
      return {
        content: [{ type: 'text', text: res.message }],
        structuredContent: res,
      };
    }
    case 'start_worktree_dev': {
      const res = await startWorktreeDev(args);
      return {
        content: [{ type: 'text', text: res.message }],
        structuredContent: res,
      };
    }
    case 'stop_worktree_dev': {
      const res = stopWorktreeDev(args);
      return {
        content: [{ type: 'text', text: res.message }],
        structuredContent: res,
      };
    }
    case 'append_sheet_row': {
      const res = appendSheetRowTool(args);
      return {
        content: [{ type: 'text', text: res.message }],
        structuredContent: res,
      };
    }
    case 'publish_and_retest': {
      const res = await publishAndRetestTool(args);
      return {
        content: [{ type: 'text', text: res.message }],
        structuredContent: res,
      };
    }
    case 'check_plugin_update': {
      const res = await checkPluginUpdate(args);
      return {
        content: [{ type: 'text', text: res.message || '' }],
        structuredContent: res,
      };
    }
    case 'apply_plugin_update': {
      const res = await applyPluginUpdate(args);
      return {
        content: [{ type: 'text', text: res.message || '' }],
        structuredContent: res,
      };
    }
    default:
      throw new Error(`未知工具: ${name}`);
  }
}

// ============================================================================
// Stdio JSON-RPC 2.0 Transport (supports newline-delimited & Content-Length)
// ============================================================================
let transportMode = 'ndjson';

function sendMessage(msg) {
  const json = JSON.stringify(msg);
  if (transportMode === 'lsp') {
    const bytes = Buffer.byteLength(json, 'utf8');
    process.stdout.write(`Content-Length: ${bytes}\r\n\r\n${json}`);
  } else {
    process.stdout.write(`${json}\n`);
  }
}

function sendResult(id, result) {
  sendMessage({ jsonrpc: '2.0', id, result });
}

function sendError(id, code, message) {
  sendMessage({ jsonrpc: '2.0', id, error: { code, message } });
}

async function handleRpc(msg) {
  if (!msg || typeof msg !== 'object') return;
  const { id, method, params } = msg;

  // Notifications have no id
  if (id === undefined || id === null) {
    return;
  }

  try {
    if (method === 'initialize') {
      const clientVersion = params?.protocolVersion || '2024-11-05';
      sendResult(id, {
        protocolVersion: clientVersion,
        capabilities: {
          tools: { listChanged: false },
          resources: { subscribe: false, listChanged: false },
        },
        serverInfo: {
          name: 'session-worktree-mcp',
          version: readLocalPluginVersion(),
        },
      });
      return;
    }

    if (method === 'ping') {
      sendResult(id, {});
      return;
    }

    if (method === 'tools/list') {
      sendResult(id, { tools: TOOLS });
      return;
    }

    if (method === 'tools/call') {
      const result = await handleToolCall(params?.name, params?.arguments || {});
      sendResult(id, result);
      return;
    }

    if (method === 'resources/list') {
      sendResult(id, {
        resources: [
          {
            uri: APP_URI,
            name: 'Worktree 可视化面板',
            description: 'session-worktree 可视化分支隔离、需求队列审阅台与插件设置界面',
            mimeType: 'text/html;profile=mcp-app',
          },
        ],
      });
      return;
    }

    if (method === 'resources/read') {
      if (params?.uri !== APP_URI) {
        sendError(id, -32602, `Unknown resource URI: ${params?.uri}`);
        return;
      }
      const html = fs.existsSync(UI_HTML_PATH)
        ? fs.readFileSync(UI_HTML_PATH, 'utf8')
        : '<!doctype html><html><body><h3>UI 正在初始化...</h3></body></html>';
      sendResult(id, {
        contents: [
          {
            uri: APP_URI,
            mimeType: 'text/html;profile=mcp-app',
            text: html,
            _meta: {
              ui: {
                prefersBorder: false,
              },
            },
          },
        ],
      });
      return;
    }

    sendError(id, -32601, `Method not found: ${method}`);
  } catch (err) {
    if (method === 'tools/call') {
      sendResult(id, {
        isError: true,
        content: [{ type: 'text', text: err?.message || String(err) }],
      });
    } else {
      sendError(id, -32603, err?.message || String(err));
    }
  }
}

let buffer = Buffer.alloc(0);

function processBuffer() {
  while (buffer.length > 0) {
    // Check if Content-Length framed
    const headStr = buffer.subarray(0, Math.min(buffer.length, 64)).toString('utf8');
    if (/^Content-Length:/i.test(headStr)) {
      transportMode = 'lsp';
      const sepIdx = buffer.indexOf('\r\n\r\n');
      if (sepIdx === -1) return;
      const header = buffer.subarray(0, sepIdx).toString('utf8');
      const m = header.match(/Content-Length:\s*(\d+)/i);
      if (!m) {
        buffer = buffer.subarray(sepIdx + 4);
        continue;
      }
      const len = Number.parseInt(m[1], 10);
      const total = sepIdx + 4 + len;
      if (buffer.length < total) return;
      const body = buffer.subarray(sepIdx + 4, total).toString('utf8');
      buffer = buffer.subarray(total);
      try {
        handleRpc(JSON.parse(body));
      } catch {
        // ignore malformed
      }
    } else {
      const nlIdx = buffer.indexOf(0x0a);
      if (nlIdx === -1) return;
      const line = buffer.subarray(0, nlIdx).toString('utf8').trim();
      buffer = buffer.subarray(nlIdx + 1);
      if (!line) continue;
      try {
        handleRpc(JSON.parse(line));
      } catch {
        // ignore malformed
      }
    }
  }
}

process.stdin.on('data', (chunk) => {
  buffer = Buffer.concat([buffer, chunk]);
  processBuffer();
});

process.stdin.on('end', () => {
  process.exit(0);
});
