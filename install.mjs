#!/usr/bin/env node
/**
 * AI 需求自动巡检台 (session-worktree) 跨平台零依赖一键安装脚本
 * 支持 Windows / macOS / Linux，仅使用 Node.js 内置模块。
 *
 * 用法：
 *   交互式安装：node install.mjs
 *   非交互安装：node install.mjs --non-interactive [--branch-prefix=dev-xxx-] [--erp=...] [--wms=...] [--pda=...] [--sheet=...]
 *   指定配置目录：node install.mjs --target-config=/path/to/.gemini/config
 */

import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import readline from 'node:readline';
import { stdin as input, stdout as output } from 'node:process';
import { fileURLToPath, pathToFileURL } from 'node:url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

function parseCliArgs(argv) {
  const opts = {
    nonInteractive: false,
    targetConfig: '',
    branchPrefix: '',
    erp: '',
    wms: '',
    pda: '',
    sheet: '',
    overwriteConfig: false,
  };
  for (const arg of argv) {
    if (arg === '--non-interactive' || arg === '-y') opts.nonInteractive = true;
    else if (arg === '--overwrite-config') opts.overwriteConfig = true;
    else if (arg.startsWith('--target-config=')) opts.targetConfig = arg.slice('--target-config='.length).trim();
    else if (arg.startsWith('--branch-prefix=')) opts.branchPrefix = arg.slice('--branch-prefix='.length).trim();
    else if (arg.startsWith('--erp=')) opts.erp = arg.slice('--erp='.length).trim();
    else if (arg.startsWith('--wms=')) opts.wms = arg.slice('--wms='.length).trim();
    else if (arg.startsWith('--pda=')) opts.pda = arg.slice('--pda='.length).trim();
    else if (arg.startsWith('--sheet=')) opts.sheet = arg.slice('--sheet='.length).trim();
  }
  return opts;
}

function normalizePosixPath(p) {
  if (!p) return '';
  let cleaned = String(p).trim().replace(/^["']+|["']+$/g, '');
  if (!cleaned) return '';
  if (/^https?:\/\//i.test(cleaned)) return cleaned;
  return cleaned.replace(/\\/g, '/').replace(/\/+$/, '');
}

function toFileUri(p) {
  const norm = normalizePosixPath(p);
  if (!norm || /^https?:\/\//i.test(norm)) return '';
  try {
    return pathToFileURL(path.resolve(norm)).href;
  } catch {
    return '';
  }
}

function copyDirRecursive(srcDir, destDir, skipRelPaths = new Set(), baseDir = srcDir) {
  fs.mkdirSync(destDir, { recursive: true });
  for (const entry of fs.readdirSync(srcDir, { withFileTypes: true })) {
    const srcPath = path.join(srcDir, entry.name);
    const relPath = path.relative(baseDir, srcPath).replace(/\\/g, '/');
    if (skipRelPaths.has(relPath)) continue;
    const destPath = path.join(destDir, entry.name);
    if (entry.isDirectory()) {
      copyDirRecursive(srcPath, destPath, skipRelPaths, baseDir);
    } else {
      fs.copyFileSync(srcPath, destPath);
    }
  }
}

function replaceAllTokens(text, tokens) {
  let out = text;
  for (const [k, v] of Object.entries(tokens)) {
    out = out.split(k).join(v);
  }
  return out;
}

async function main() {
  const opts = parseCliArgs(process.argv.slice(2));
  const major = Number.parseInt(process.versions.node.split('.')[0], 10);
  if (Number.isFinite(major) && major < 18) {
    console.error(`[错误] 需要 Node.js >= 18，当前版本：${process.version}`);
    process.exit(1);
  }

  const configRoot = opts.targetConfig
    ? path.resolve(opts.targetConfig)
    : path.join(os.homedir(), '.gemini', 'config');

  const srcPluginDir = path.join(__dirname, 'plugins', 'session-worktree');
  const srcSidecarFile = path.join(__dirname, 'sidecars', 'session-worktree-auto-runner', 'sidecar.json');
  const destPluginDir = path.join(configRoot, 'plugins', 'session-worktree');
  const destSidecarDir = path.join(configRoot, 'sidecars', 'session-worktree-auto-runner');
  const destSidecarFile = path.join(destSidecarDir, 'sidecar.json');
  const destConfigPath = path.join(destPluginDir, 'config.json');

  if (!fs.existsSync(srcPluginDir) || !fs.existsSync(srcSidecarFile)) {
    console.error('[错误] 安装包结构不完整，请确保解压完整后再运行本脚本。');
    process.exit(1);
  }

  console.log('============================================================');
  console.log('  AI 需求自动巡检台 (session-worktree v2.3.0) 一键安装/升级向导');
  console.log('============================================================');
  console.log(`目标 Antigravity 配置目录: ${configRoot}\n`);

  const hasExistingConfig = fs.existsSync(destConfigPath);
  let existingConfig = {};
  if (hasExistingConfig) {
    try {
      existingConfig = JSON.parse(fs.readFileSync(destConfigPath, 'utf8').replace(/^\uFEFF/, ''));
    } catch {
      existingConfig = {};
    }
  }

  let branchPrefix = opts.branchPrefix || existingConfig.branchPrefix || '';
  let erpRepo = opts.erp || existingConfig?.repoMap?.ERP || existingConfig.defaultRepoPath || '';
  let wmsRepo = opts.wms || existingConfig?.repoMap?.WMS || '';
  let pdaRepo = opts.pda || existingConfig?.repoMap?.PDA || '';
  let sheetUrl = opts.sheet || existingConfig.sheetUrl || '';

  if (!opts.nonInteractive) {
    const rl = readline.createInterface({ input, output });
    const queuedLines = [];
    const waiters = [];
    let closed = false;

    rl.on('line', (line) => {
      if (waiters.length > 0) {
        waiters.shift()(line);
      } else {
        queuedLines.push(line);
      }
    });
    rl.on('close', () => {
      closed = true;
      while (waiters.length > 0) {
        waiters.shift()('');
      }
    });

    const readLine = (promptText) =>
      new Promise((resolve) => {
        output.write(promptText);
        if (queuedLines.length > 0) {
          const next = queuedLines.shift();
          if (!input.isTTY) output.write(`${next}\n`);
          resolve(next);
          return;
        }
        if (closed) {
          if (!input.isTTY) output.write('\n');
          resolve('');
          return;
        }
        waiters.push(resolve);
      });

    try {
      console.log('以下配置项均可直接回车跳过（后续可随时在「AI 需求自动巡检台 -> 巡检与设置」中修改）：\n');

      const ask = async (label, defVal) => {
        const hint = defVal ? ` [默认: ${defVal}]` : '';
        const ans = String(await readLine(`${label}${hint}: `)).trim();
        return ans || defVal || '';
      };

      branchPrefix = await ask('1. 个人分支前缀（如 dev-zhangsan-）', branchPrefix || 'dev-yourname-');
      erpRepo = normalizePosixPath(await ask('2. ERP 仓库本地路径（选填，如 C:/workspace/erp-web）', erpRepo));
      wmsRepo = normalizePosixPath(await ask('3. WMS 仓库本地路径（选填，如 C:/workspace/wms_web）', wmsRepo));
      pdaRepo = normalizePosixPath(await ask('4. PDA 仓库本地路径（选填，如 C:/workspace/wms-pda）', pdaRepo));
      sheetUrl = normalizePosixPath(await ask('5. 需求排期表路径或链接（本地 .xlsx / 企微 / 飞书，选填）', sheetUrl));
    } finally {
      rl.close();
    }
  } else {
    branchPrefix = branchPrefix || 'dev-yourname-';
    erpRepo = normalizePosixPath(erpRepo);
    wmsRepo = normalizePosixPath(wmsRepo);
    pdaRepo = normalizePosixPath(pdaRepo);
    sheetUrl = normalizePosixPath(sheetUrl);
  }

  // 1. 复制插件文件（若已存在 config.json 且未指定强制覆盖，保留后做合并）
  const skip = hasExistingConfig && !opts.overwriteConfig ? new Set(['config.json']) : new Set();
  copyDirRecursive(srcPluginDir, destPluginDir, skip);

  // 2. 合并写入 config.json
  const templateCfg = JSON.parse(fs.readFileSync(path.join(srcPluginDir, 'config.example.json'), 'utf8'));
  const devcollabProjectRepoMap = {
    ...(templateCfg.devcollabProjectRepoMap || {}),
    ...(existingConfig.devcollabProjectRepoMap || {}),
  };
  if (erpRepo && !Object.values(devcollabProjectRepoMap).includes(erpRepo)) devcollabProjectRepoMap['ERP'] = erpRepo;
  if (wmsRepo) devcollabProjectRepoMap['WMS'] = wmsRepo;
  if (pdaRepo) devcollabProjectRepoMap['PDA'] = pdaRepo;

  const prevSheetUrls = Array.isArray(existingConfig.sheetUrls) ? existingConfig.sheetUrls.filter(Boolean) : [];
  const mergedSheetUrls =
    !opts.sheet && prevSheetUrls.length > 1
      ? prevSheetUrls
      : (sheetUrl ? [sheetUrl] : prevSheetUrls);

  const mergedCfg = {
    ...templateCfg,
    ...(hasExistingConfig && !opts.overwriteConfig ? existingConfig : {}),
    branchPrefix: branchPrefix || templateCfg.branchPrefix,
    defaultRepoPath: erpRepo || wmsRepo || pdaRepo || existingConfig.defaultRepoPath || '',
    sheetUrl: mergedSheetUrls[0] || sheetUrl || '',
    sheetUrls: mergedSheetUrls,
    devcollabEnabled: existingConfig.devcollabEnabled !== undefined ? existingConfig.devcollabEnabled : true,
    autoWriteBackSheet: existingConfig.autoWriteBackSheet !== undefined ? existingConfig.autoWriteBackSheet : true,
    devcollabAutoStatus: existingConfig.devcollabAutoStatus || templateCfg.devcollabAutoStatus || 'start_only',
    runningTimeoutMinutes: existingConfig.runningTimeoutMinutes || templateCfg.runningTimeoutMinutes || 90,
    devcollabProjectRepoMap,
    repoMap: {
      ...(templateCfg.repoMap || {}),
      ...(existingConfig.repoMap || {}),
      ERP: erpRepo,
      WMS: wmsRepo,
      PDA: pdaRepo,
    },
  };
  fs.writeFileSync(destConfigPath, `${JSON.stringify(mergedCfg, null, 2)}\n`, 'utf8');

  // 3. 渲染安装 SKILL.md 中的脚本路径
  const parseScriptPath = normalizePosixPath(path.join(destPluginDir, 'scripts', 'parse-sheet-xlsx.mjs'));
  const destSkillPath = path.join(destPluginDir, 'skills', 'worktree-manage', 'SKILL.md');
  if (fs.existsSync(destSkillPath)) {
    const skillRaw = fs.readFileSync(destSkillPath, 'utf8');
    fs.writeFileSync(
      destSkillPath,
      replaceAllTokens(skillRaw, {
        '{{PARSE_SCRIPT_PATH}}': parseScriptPath,
      }),
      'utf8',
    );
  }

  // 4. 渲染并安装定时巡检 sidecar.json
  fs.mkdirSync(destSidecarDir, { recursive: true });
  const sidecarObj = JSON.parse(fs.readFileSync(srcSidecarFile, 'utf8'));
  const tokenMap = {
    '{{PARSE_SCRIPT_PATH}}': parseScriptPath,
    '{{ERP_REPO}}': erpRepo || '未配置（请先在 config.json 的 repoMap.ERP 或审阅台设置中填写）',
    '{{WMS_REPO}}': wmsRepo || '未配置（请先在 config.json 的 repoMap.WMS 中填写）',
    '{{PDA_REPO}}': pdaRepo || '未配置（请先在 config.json 的 repoMap.PDA 中填写）',
  };

  if (Array.isArray(sidecarObj.args)) {
    sidecarObj.args = sidecarObj.args.map((item) => (typeof item === 'string' ? replaceAllTokens(item, tokenMap) : item));
  }

  const workspaceUris = [erpRepo, pdaRepo, wmsRepo]
    .map((p) => toFileUri(p))
    .filter(Boolean);
  sidecarObj.agent_permissions = sidecarObj.agent_permissions || {};
  sidecarObj.agent_permissions.workspace_uris = Array.from(new Set(workspaceUris));

  fs.writeFileSync(destSidecarFile, `${JSON.stringify(sidecarObj, null, 2)}\n`, 'utf8');

  console.log('\n✅ 安装完成！已写入以下文件：');
  console.log(`   - 插件目录: ${destPluginDir}`);
  console.log(`   - 插件配置: ${destConfigPath}`);
  console.log(`   - 定时巡检: ${destSidecarFile}`);
  console.log('\n📌 下一步操作：');
  console.log('   1. 重启或刷新 Antigravity，即可在右侧面板「+」或左侧导航看到「AI 需求自动巡检台」。');
  console.log('   2. 打开「AI 需求自动巡检台 -> 巡检与设置」，核对你的表格链接、分支前缀与定时周期。');
  console.log('   3. 如需启用定时自动巡检，打开 Antigravity 的 Automations 面板，手动开启「AI 需求自动巡检」开关即可。');
  console.log('   4. 如需启用 DevCollab 双源同步，请在 ~/.gemini/config/mcp_config.json 中配置好 devcollab MCP（填入个人 Token）。');
  console.log('   5. 如需求/联调文档存放在飞书，请确认已在 Antigravity 中配置好 feishu MCP。\n');
}

main().catch((err) => {
  console.error('[安装失败]', err && err.message ? err.message : err);
  process.exit(1);
});
