#!/usr/bin/env node
/**
 * AI 需求自动巡检台 (session-worktree) 零依赖一键远程安装/更新脚本
 *
 * Windows (PowerShell):
 *   irm https://raw.githubusercontent.com/wanqiswy/session-worktree-plugin/main/update.js | node
 *
 * macOS / Linux / Git Bash:
 *   curl -fsSL https://raw.githubusercontent.com/wanqiswy/session-worktree-plugin/main/update.js | node
 */

(async () => {
  const fs = await import('node:fs');
  const os = await import('node:os');
  const path = await import('node:path');
  const zlib = await import('node:zlib');
  const { execFileSync } = await import('node:child_process');

  const REPO = 'wanqiswy/session-worktree-plugin';
  const ASSET_NAME = 'session-worktree-plugin.zip';
  const FALLBACK_ZIP_URL = `https://github.com/${REPO}/releases/latest/download/${ASSET_NAME}`;
  const API_LATEST_URL = `https://api.github.com/repos/${REPO}/releases/latest`;

  const major = Number.parseInt(process.versions.node.split('.')[0], 10);
  if (Number.isFinite(major) && major < 18) {
    console.error(`[错误] 需要 Node.js >= 18，当前版本：${process.version}`);
    process.exit(1);
  }

  function extractZipBuffer(buf, destDir) {
    let eocd = -1;
    const minOffset = Math.max(0, buf.length - 65557);
    for (let i = buf.length - 22; i >= minOffset; i--) {
      if (buf.readUInt32LE(i) === 0x06054b50) {
        eocd = i;
        break;
      }
    }
    if (eocd < 0) throw new Error('下载的压缩包格式无效（未找到 ZIP EOCD）');

    const cdCount = buf.readUInt16LE(eocd + 10);
    const cdOffset = buf.readUInt32LE(eocd + 16);
    let pos = cdOffset;

    for (let i = 0; i < cdCount; i++) {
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
      // Guard against zip slip
      const safePath = path.resolve(destDir, entryName);
      if (!safePath.startsWith(path.resolve(destDir) + path.sep)) {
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

  let versionTag = 'latest';
  let downloadUrl = FALLBACK_ZIP_URL;

  console.log(`\n正在检查 ${REPO} 最新版本...`);
  try {
    const resp = await fetch(API_LATEST_URL, {
      headers: { 'User-Agent': 'session-worktree-updater', Accept: 'application/vnd.github+json' },
    });
    if (resp.ok) {
      const release = await resp.json();
      if (release.tag_name) versionTag = release.tag_name;
      const asset = Array.isArray(release.assets)
        ? release.assets.find((a) => a.name === ASSET_NAME) || release.assets.find((a) => String(a.name || '').endsWith('.zip'))
        : null;
      if (asset && asset.browser_download_url) {
        downloadUrl = asset.browser_download_url;
      }
    }
  } catch {
    // Fallback to direct latest download URL
  }

  console.log(`准备下载版本：${versionTag}`);
  console.log(`下载地址：${downloadUrl}`);

  const zipResp = await fetch(downloadUrl, {
    headers: { 'User-Agent': 'session-worktree-updater' },
    redirect: 'follow',
  });
  if (!zipResp.ok) {
    throw new Error(`下载失败：HTTP ${zipResp.status} ${zipResp.statusText}`);
  }
  const zipBuf = Buffer.from(await zipResp.arrayBuffer());
  console.log(`下载完成（${(zipBuf.length / 1024).toFixed(1)} KB），正在解压并安装...`);

  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), 'session-worktree-update-'));
  try {
    extractZipBuffer(zipBuf, tmpDir);
    const installScript = path.join(tmpDir, 'session-worktree-plugin', 'install.mjs');
    if (!fs.existsSync(installScript)) {
      throw new Error('压缩包中未找到 session-worktree-plugin/install.mjs');
    }

    const extraArgs = process.argv.slice(2);
    const hasModeFlag = extraArgs.some((a) => a === '--non-interactive' || a === '-y');
    const installArgs = hasModeFlag ? extraArgs : ['--non-interactive', ...extraArgs];

    execFileSync(process.execPath, [installScript, ...installArgs], { stdio: 'inherit' });
    console.log(`🎉 已更新至 ${versionTag}！请在 Antigravity 的 Plugins > Installed > MCP Servers 中重启 session-worktree_worktree（或重开会话）即可生效。`);
  } finally {
    try {
      fs.rmSync(tmpDir, { recursive: true, force: true });
    } catch {
      // ignore cleanup errors
    }
  }
})().catch((err) => {
  console.error('\n[更新失败]', err && err.message ? err.message : err);
  process.exit(1);
});
