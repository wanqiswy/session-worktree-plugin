import { execFileSync } from 'node:child_process';
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const PLUGIN_ROOT = path.resolve(__dirname, '..');
const DEBUG_LOG = path.join(PLUGIN_ROOT, 'debug.log');

function logDebug(msg, extra) {
  try {
    const line = `[${new Date().toISOString()}] ${msg}${extra !== undefined ? ` ${JSON.stringify(extra)}` : ''}\n`;
    fs.appendFileSync(DEBUG_LOG, line, 'utf8');
  } catch {
    // ignore
  }
}

function toLocalPath(raw) {
  if (typeof raw !== 'string' || !raw.trim()) return '';
  let p = raw.trim();
  if (p.startsWith('file://')) {
    try {
      p = fileURLToPath(p);
    } catch {
      p = decodeURIComponent(p.replace(/^file:\/\/\/?/, ''));
    }
  }
  // 兼容 /c:/foo 这类前导斜杠 Windows 路径
  if (process.platform === 'win32' && /^\/[a-zA-Z]:[\\/]/.test(p)) {
    p = p.slice(1);
  }
  return p;
}

const DEFAULT_CONFIG = {
  baseBranch: 'master',
  fallbackBranches: ['main'],
  remote: 'origin',
  fetchBeforeCreate: true,
  fetchTimeoutMs: 8000,
  worktreeRootDir: '.worktrees',
  tempBranchPrefix: 'session/tmp-',
  mode1Enabled: true,
};

function loadConfig() {
  try {
    const raw = fs.readFileSync(path.join(PLUGIN_ROOT, 'config.json'), 'utf8');
    return { ...DEFAULT_CONFIG, ...JSON.parse(raw) };
  } catch {
    return { ...DEFAULT_CONFIG };
  }
}

async function readStdinJson() {
  const chunks = [];
  for await (const chunk of process.stdin) {
    chunks.push(chunk);
  }
  const text = Buffer.concat(chunks).toString('utf8').trim();
  if (!text) return {};
  try {
    return JSON.parse(text);
  } catch {
    return {};
  }
}

function runGit(args, cwd, timeout = 15000) {
  try {
    const stdout = execFileSync('git', args, {
      cwd,
      timeout,
      encoding: 'utf8',
      stdio: ['ignore', 'pipe', 'pipe'],
      windowsHide: true,
    });
    return { ok: true, stdout: stdout.trim(), stderr: '' };
  } catch (err) {
    const stderr = (err.stderr ? String(err.stderr) : err.message || '').trim();
    return { ok: false, stdout: '', stderr };
  }
}

function normalizePathForCompare(p) {
  const resolved = path.resolve(p);
  return process.platform === 'win32' ? resolved.toLowerCase() : resolved;
}

function formatTimestamp(date = new Date()) {
  const pad = (n) => String(n).padStart(2, '0');
  return (
    `${date.getFullYear()}${pad(date.getMonth() + 1)}${pad(date.getDate())}` +
    `-${pad(date.getHours())}${pad(date.getMinutes())}`
  );
}

function buildShortId(conversationId) {
  if (typeof conversationId === 'string' && conversationId.trim()) {
    const cleaned = conversationId.replace(/[^a-zA-Z0-9]/g, '');
    if (cleaned.length >= 6) return cleaned.slice(0, 6).toLowerCase();
  }
  return crypto.randomBytes(3).toString('hex');
}

function ensureExcludeEntry(gitCommonDir, worktreeRootDir) {
  try {
    const infoDir = path.join(gitCommonDir, 'info');
    const excludeFile = path.join(infoDir, 'exclude');
    fs.mkdirSync(infoDir, { recursive: true });

    const entry = `${worktreeRootDir.replace(/\\/g, '/').replace(/\/+$/, '')}/`;
    let content = '';
    if (fs.existsSync(excludeFile)) {
      content = fs.readFileSync(excludeFile, 'utf8');
    }
    const lines = content.split(/\r?\n/).map((l) => l.trim());
    if (!lines.includes(entry) && !lines.includes(entry.replace(/\/$/, ''))) {
      const prefix = content.length > 0 && !content.endsWith('\n') ? '\n' : '';
      fs.appendFileSync(excludeFile, `${prefix}# Added by session-worktree plugin\n${entry}\n`, 'utf8');
    }
  } catch {
    // 写入 exclude 失败不阻塞主流程
  }
}

function resolveBaseRef(repoRoot, config) {
  const { remote, baseBranch, fallbackBranches, fetchBeforeCreate, fetchTimeoutMs } = config;
  const hasRemote = Boolean(remote && runGit(['remote', 'get-url', remote], repoRoot, 3000).ok);

  let fetchedFromRemote = false;
  let fetchNote = '';

  if (hasRemote && fetchBeforeCreate) {
    const fetchRes = runGit(['fetch', remote, baseBranch], repoRoot, fetchTimeoutMs);
    if (fetchRes.ok) {
      fetchedFromRemote = true;
    } else {
      fetchNote = `未拉取到最新 ${remote}/${baseBranch}（已自动回退）`;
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

function outputJson(obj) {
  process.stdout.write(`${JSON.stringify(obj)}\n`);
}

async function main() {
  const input = await readStdinJson();
  const config = loadConfig();

  if (config.mode1Enabled === false) {
    logDebug('skip: mode1Enabled is false');
    outputJson({});
    return;
  }

  const rawTarget = input.cwd || (Array.isArray(input.workspacePaths) ? input.workspacePaths[0] : '');
  const targetCwd = toLocalPath(rawTarget);
  logDebug('triggered', {
    hookEventName: input.hookEventName,
    conversationId: input.conversationId,
    cwd: input.cwd,
    workspacePaths: input.workspacePaths,
    resolvedTargetCwd: targetCwd,
  });

  if (!targetCwd || !fs.existsSync(targetCwd)) {
    logDebug('skip: targetCwd missing or not exists', { targetCwd });
    outputJson({});
    return;
  }

  // 1. 检查是否为 Git 仓库
  const topRes = runGit(['rev-parse', '--show-toplevel'], targetCwd, 3000);
  if (!topRes.ok || !topRes.stdout) {
    outputJson({});
    return;
  }
  const repoRoot = path.resolve(topRes.stdout);

  // 2. 检查是否已在 linked worktree 中（防止嵌套创建）
  const gitDirRes = runGit(['rev-parse', '--git-dir'], targetCwd, 3000);
  const gitCommonDirRes = runGit(['rev-parse', '--git-common-dir'], targetCwd, 3000);
  if (!gitDirRes.ok || !gitCommonDirRes.ok) {
    outputJson({});
    return;
  }
  const absGitDir = path.resolve(targetCwd, gitDirRes.stdout);
  const absGitCommonDir = path.resolve(targetCwd, gitCommonDirRes.stdout);

  if (normalizePathForCompare(absGitDir) !== normalizePathForCompare(absGitCommonDir)) {
    const curBranch = runGit(['branch', '--show-current'], targetCwd, 3000).stdout || '(detached HEAD)';
    outputJson({
      injectSteps: [
        {
          systemMessage: {
            systemMessage: `当前会话已位于独立的 Git Worktree 目录 (${repoRoot})，当前分支为 \`${curBranch}\`，无需重复创建。`,
            metadata: {
              user_markdown: `> **Session Worktree**：当前已在独立 worktree 中（分支 \`${curBranch}\`），跳过重复创建。`,
            },
          },
        },
      ],
    });
    return;
  }

  // 3. 确保 .worktrees/ 写入本地 .git/info/exclude
  ensureExcludeEntry(absGitCommonDir, config.worktreeRootDir);

  // 4. 拉取并解析基准分支
  const { baseRef, fetchedFromRemote, fetchNote } = resolveBaseRef(repoRoot, config);
  if (!baseRef) {
    outputJson({
      injectSteps: [
        {
          systemMessage: {
            systemMessage: `session-worktree 插件提示：仓库 ${repoRoot} 尚未有任何提交记录，无法自动创建 worktree 分支。`,
            metadata: {
              user_markdown: `> **Session Worktree**：仓库尚无提交记录，跳过自动创建分支。`,
            },
          },
        },
      ],
    });
    return;
  }

  // 5. 生成临时分支名与独立 worktree 路径
  const worktreeBaseDir = path.join(repoRoot, config.worktreeRootDir);
  fs.mkdirSync(worktreeBaseDir, { recursive: true });

  const ts = formatTimestamp();
  const shortId = buildShortId(input.conversationId);
  let suffix = `${ts}-${shortId}`;
  let branchName = `${config.tempBranchPrefix}${suffix}`;
  let worktreePath = path.join(worktreeBaseDir, `tmp-${suffix}`);

  // 避免极小概率重名冲突
  if (
    fs.existsSync(worktreePath) ||
    runGit(['rev-parse', '--verify', '--quiet', `refs/heads/${branchName}`], repoRoot, 3000).ok
  ) {
    const rand = crypto.randomBytes(2).toString('hex');
    suffix = `${ts}-${shortId}-${rand}`;
    branchName = `${config.tempBranchPrefix}${suffix}`;
    worktreePath = path.join(worktreeBaseDir, `tmp-${suffix}`);
  }

  // 6. 创建 worktree 与新分支
  const addRes = runGit(['worktree', 'add', '-b', branchName, worktreePath, baseRef], repoRoot, 15000);
  if (!addRes.ok) {
    outputJson({
      injectSteps: [
        {
          systemMessage: {
            systemMessage: `session-worktree 插件创建 worktree 失败：${addRes.stderr}。请按正常方式在当前工作区协助用户，或帮用户排查该 Git 错误。`,
            metadata: {
              user_markdown: `> **Session Worktree 创建失败**：\`${addRes.stderr}\``,
            },
          },
        },
      ],
    });
    return;
  }

  const displayWorktreePath = worktreePath.replace(/\\/g, '/');
  const displayRepoRoot = repoRoot.replace(/\\/g, '/');
  const baseDesc = fetchedFromRemote ? `${baseRef}（已同步最新）` : `${baseRef}${fetchNote ? `（${fetchNote}）` : ''}`;

  const modelInstruction = [
    `[Session Worktree 隔离环境已自动创建]`,
    `- 主仓库根目录：${displayRepoRoot}`,
    `- 本会话专属隔离目录（Worktree）：${displayWorktreePath}`,
    `- 当前临时分支：${branchName}（基于 ${baseDesc}）`,
    ``,
    `请严格遵守以下规则：`,
    `1. **模式一 · 首轮弹窗设置分支名**：`,
    `   - 如果用户已在第一条消息中明确指定了分支名，直接执行 \`git -C "${displayWorktreePath}" branch -m <新分支名>\` 改名并简明告知结果；`,
    `   - 如果用户未指定分支名，**务必立即调用 MCP 工具 \`open_branch_prompt\`**（服务器 \`session-worktree_worktree\`，传入 \`{"repoPath": "${displayRepoRoot}", "currentWorktreePath": "${displayWorktreePath}", "currentBranch": "${branchName}"}\`），在对话中弹出可视化建分支卡片供用户输入新分支名或从表格队列点选需求（如果该工具暂不可用，则退回文本询问分支名）。`,
    `2. **目录隔离**：本会话中所有代码读取、检索、修改、创建文件以及执行终端命令，一律在专属隔离目录 \`${displayWorktreePath}\` 中进行（终端命令先切换目录或使用 \`git -C "${displayWorktreePath}"\`），严禁直接修改主仓库 \`${displayRepoRoot}\` 中的文件，以免干扰其他并行会话。`,
    `3. **后续管理**：如需查看并行 Worktree、审阅台或修改插件配置，可调用 \`open_worktree_panel\` 打开可视化面板，或参考 \`worktree-manage\` 技能。`,
  ].join('\n');

  logDebug('created worktree', { branchName, worktreePath: displayWorktreePath, baseRef });

  outputJson({
    injectSteps: [
      {
        systemMessage: {
          systemMessage: modelInstruction,
        },
      },
    ],
  });
}

main().catch((err) => {
  logDebug('error', { message: err?.message || String(err) });
  outputJson({
    injectSteps: [
      {
        systemMessage: {
          systemMessage: `session-worktree 钩子异常：${err?.message || String(err)}`,
        },
      },
    ],
  });
});
