#!/usr/bin/env node
/**
 * 零依赖本地 Excel (.xlsx) 无损追加行脚本
 *
 * 设计原则：
 *   1. 纯 Node 内置模块读写 ZIP + OOXML，仅修改目标工作表 XML（在 </sheetData> 前追加一条 inlineStr 行）。
 *   2. 其余所有 ZIP 条目（xl/styles.xml、xl/sharedStrings.xml、所有既有行的背景填充色、超链接、公式、列宽等）
 *      原封不动逐字节保留，确保 100% 不破坏既有“标色=已上线”标记与样式。
 *   3. 自动按 branchName 去重（目标表已存在相同分支名时跳过不重复写）。
 *   4. 写入前写临时文件并校验结构，遇到 Excel/WPS 占用文件（EBUSY/EPERM）时安全返回 locked 状态，不损坏原文件。
 *
 * CLI 用法：
 *   node append-sheet-xlsx.mjs --file="<xlsxPath>" --json='<JSON对象>'
 *   JSON 字段：
 *     sheetName?  目标工作表名（省略时按 repoPath 自动映射 erp_web / wms_web / wms_pda）
 *     repoPath?   仓库路径（用于推导默认工作表）
 *     branchName  分支名称（必填）
 *     title       需求/缺陷说明
 *     zentaoUrl?  禅道链接或编号
 *     docUrl?     需求文档链接
 *     apiDocUrl?  后端联调文档链接
 *     aiFlag?     是否需要自动化开发（默认留空）
 *     remark?     备注
 */

import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import zlib from 'node:zlib';

const __appendFilename = fileURLToPath(import.meta.url);
const __appendDirname = path.dirname(__appendFilename);

function loadAppendPluginConfig() {
  try {
    return JSON.parse(fs.readFileSync(path.resolve(__appendDirname, '..', 'config.json'), 'utf8'));
  } catch {
    return {};
  }
}

const REPO_SHEET_MATCHERS = [
  { key: 'ERP', matchRepo: /(^|[\\/])[^\\/]*erp[^\\/]*$/i, matchSheet: /(^|[_-])erp([_-]?web)?$/i },
  { key: 'WMS', matchRepo: /wms[_-]?web/i, matchSheet: /(^|[_-])wms([_-]?web)?$/i },
  { key: 'PDA', matchRepo: /wms[-_]?pda|pda/i, matchSheet: /(^|[_-])(wms[-_]?)?pda$/i },
];

// Standard IEEE 802.3 CRC32 table
const CRC32_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) {
      c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
    }
    table[i] = c >>> 0;
  }
  return table;
})();

function crc32(buf) {
  let c = 0xffffffff;
  for (let i = 0; i < buf.length; i++) {
    c = CRC32_TABLE[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
  }
  return (c ^ 0xffffffff) >>> 0;
}

function decodeXmlEntities(str) {
  if (!str) return '';
  return String(str)
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_, dec) => String.fromCodePoint(parseInt(dec, 10)))
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&');
}

function escapeXmlText(str) {
  return String(str ?? '')
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function parseAttributes(attrStr) {
  const attrs = {};
  if (!attrStr) return attrs;
  const re = /([A-Za-z_][\w:.-]*)\s*=\s*"([^"]*)"/g;
  let m;
  while ((m = re.exec(attrStr)) !== null) {
    attrs[m[1]] = decodeXmlEntities(m[2]);
  }
  return attrs;
}

function colLettersToIndex(letters) {
  let n = 0;
  for (let i = 0; i < letters.length; i++) {
    n = n * 26 + (letters.charCodeAt(i) - 64);
  }
  return n - 1;
}

function indexToColLetters(index) {
  let n = index + 1;
  let s = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function readZipRawEntries(buf) {
  let eocd = -1;
  const minOffset = Math.max(0, buf.length - 65557);
  for (let i = buf.length - 22; i >= minOffset; i--) {
    if (buf.readUInt32LE(i) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) {
    throw new Error('无效的 .xlsx 文件：未找到 ZIP EOCD 记录');
  }

  const cdCount = buf.readUInt16LE(eocd + 10);
  const cdOffset = buf.readUInt32LE(eocd + 16);
  const entries = [];
  let pos = cdOffset;

  for (let i = 0; i < cdCount; i++) {
    if (buf.readUInt32LE(pos) !== 0x02014b50) {
      throw new Error(`ZIP Central Directory 损坏（index=${i}）`);
    }
    const versionMade = buf.readUInt16LE(pos + 4);
    const versionNeeded = buf.readUInt16LE(pos + 6);
    const flags = buf.readUInt16LE(pos + 8);
    const method = buf.readUInt16LE(pos + 10);
    const modTime = buf.readUInt16LE(pos + 12);
    const modDate = buf.readUInt16LE(pos + 14);
    const crc = buf.readUInt32LE(pos + 16);
    const compSize = buf.readUInt32LE(pos + 20);
    const uncompSize = buf.readUInt32LE(pos + 24);
    const nameLen = buf.readUInt16LE(pos + 28);
    const extraLen = buf.readUInt16LE(pos + 30);
    const commentLen = buf.readUInt16LE(pos + 32);
    const diskStart = buf.readUInt16LE(pos + 34);
    const internalAttr = buf.readUInt16LE(pos + 36);
    const externalAttr = buf.readUInt32LE(pos + 38);
    const localOffset = buf.readUInt32LE(pos + 42);

    const nameBuf = buf.subarray(pos + 46, pos + 46 + nameLen);
    const name = nameBuf.toString('utf8');
    const cdExtra = buf.subarray(pos + 46 + nameLen, pos + 46 + nameLen + extraLen);
    const comment = buf.subarray(pos + 46 + nameLen + extraLen, pos + 46 + nameLen + extraLen + commentLen);
    pos += 46 + nameLen + extraLen + commentLen;

    const lNameLen = buf.readUInt16LE(localOffset + 26);
    const lExtraLen = buf.readUInt16LE(localOffset + 28);
    const localExtra = buf.subarray(localOffset + 30 + lNameLen, localOffset + 30 + lNameLen + lExtraLen);
    const dataStart = localOffset + 30 + lNameLen + lExtraLen;
    const compressedData = buf.subarray(dataStart, dataStart + compSize);

    entries.push({
      name,
      nameBuf,
      versionMade,
      versionNeeded,
      flags: flags & ~0x0008, // clear data descriptor bit since we write sizes in local header
      method,
      modTime,
      modDate,
      crc,
      compSize,
      uncompSize,
      diskStart,
      internalAttr,
      externalAttr,
      cdExtra,
      localExtra,
      comment,
      compressedData,
    });
  }

  return entries;
}

function inflateEntryText(entry) {
  if (!entry) return '';
  if (entry.method === 0) return entry.compressedData.toString('utf8');
  if (entry.method === 8) return zlib.inflateRawSync(entry.compressedData).toString('utf8');
  throw new Error(`不支持的 ZIP 压缩方式 method=${entry.method} (${entry.name})`);
}

function replaceEntryText(entry, newText) {
  const raw = Buffer.from(newText, 'utf8');
  const deflated = zlib.deflateRawSync(raw);
  entry.method = 8;
  entry.flags = (entry.flags & ~0x0008);
  entry.crc = crc32(raw);
  entry.uncompSize = raw.length;
  entry.compSize = deflated.length;
  entry.compressedData = deflated;
}

function writeZipFromEntries(entries) {
  const localParts = [];
  const cdParts = [];
  let offset = 0;

  for (const e of entries) {
    const localHeader = Buffer.alloc(30);
    localHeader.writeUInt32LE(0x04034b50, 0);
    localHeader.writeUInt16LE(e.versionNeeded || 20, 4);
    localHeader.writeUInt16LE(e.flags, 6);
    localHeader.writeUInt16LE(e.method, 8);
    localHeader.writeUInt16LE(e.modTime, 10);
    localHeader.writeUInt16LE(e.modDate, 12);
    localHeader.writeUInt32LE(e.crc >>> 0, 14);
    localHeader.writeUInt32LE(e.compSize >>> 0, 18);
    localHeader.writeUInt32LE(e.uncompSize >>> 0, 22);
    localHeader.writeUInt16LE(e.nameBuf.length, 26);
    localHeader.writeUInt16LE(e.localExtra.length, 28);

    localParts.push(localHeader, e.nameBuf, e.localExtra, e.compressedData);

    const cdHeader = Buffer.alloc(46);
    cdHeader.writeUInt32LE(0x02014b50, 0);
    cdHeader.writeUInt16LE(e.versionMade || 20, 4);
    cdHeader.writeUInt16LE(e.versionNeeded || 20, 6);
    cdHeader.writeUInt16LE(e.flags, 8);
    cdHeader.writeUInt16LE(e.method, 10);
    cdHeader.writeUInt16LE(e.modTime, 12);
    cdHeader.writeUInt16LE(e.modDate, 14);
    cdHeader.writeUInt32LE(e.crc >>> 0, 16);
    cdHeader.writeUInt32LE(e.compSize >>> 0, 20);
    cdHeader.writeUInt32LE(e.uncompSize >>> 0, 24);
    cdHeader.writeUInt16LE(e.nameBuf.length, 28);
    cdHeader.writeUInt16LE(e.cdExtra.length, 30);
    cdHeader.writeUInt16LE(e.comment.length, 32);
    cdHeader.writeUInt16LE(e.diskStart || 0, 34);
    cdHeader.writeUInt16LE(e.internalAttr || 0, 36);
    cdHeader.writeUInt32LE(e.externalAttr || 0, 38);
    cdHeader.writeUInt32LE(offset >>> 0, 42);

    cdParts.push(cdHeader, e.nameBuf, e.cdExtra, e.comment);
    offset += localHeader.length + e.nameBuf.length + e.localExtra.length + e.compressedData.length;
  }

  const cdBuf = Buffer.concat(cdParts);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(0, 4);
  eocd.writeUInt16LE(0, 6);
  eocd.writeUInt16LE(entries.length, 8);
  eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(cdBuf.length >>> 0, 12);
  eocd.writeUInt32LE(offset >>> 0, 16);
  eocd.writeUInt16LE(0, 20);

  return Buffer.concat([...localParts, cdBuf, eocd]);
}

function parseSharedStrings(xml) {
  if (!xml) return [];
  const strings = [];
  const siRe = /<si\b[^>]*>([\s\S]*?)<\/si>/g;
  let m;
  while ((m = siRe.exec(xml)) !== null) {
    let text = '';
    const tRe = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
    let tm;
    while ((tm = tRe.exec(m[1])) !== null) {
      text += decodeXmlEntities(tm[1]);
    }
    strings.push(text);
  }
  return strings;
}

function parseRels(relsXml) {
  const map = new Map();
  if (!relsXml) return map;
  const relRe = /<Relationship\b([^>]*?)\/?>/g;
  let m;
  while ((m = relRe.exec(relsXml)) !== null) {
    const attrs = parseAttributes(m[1]);
    if (attrs.Id && attrs.Target) map.set(attrs.Id, attrs.Target);
  }
  return map;
}

function parseWorkbookSheets(entryMap) {
  const wbXml = inflateEntryText(entryMap.get('xl/workbook.xml'));
  const wbRels = parseRels(inflateEntryText(entryMap.get('xl/_rels/workbook.xml.rels')));
  const sheets = [];
  const sheetRe = /<sheet\b([^>]*?)\/?>/g;
  let m;
  while ((m = sheetRe.exec(wbXml)) !== null) {
    const attrs = parseAttributes(m[1]);
    const rId = attrs['r:id'] || attrs.id;
    let target = (wbRels.get(rId) || '').replace(/^\/+/, '');
    if (target && !target.startsWith('xl/')) target = `xl/${target}`;
    sheets.push({ name: attrs.name || '', sheetPath: target });
  }
  return sheets;
}

function normalizeHeaderKey(headerText) {
  const h = String(headerText || '').replace(/\s+/g, '').toLowerCase();
  if (!h) return '';
  if (h.includes('分支名称') || h.includes('分支名') || h === 'branch' || h === 'branchname') return 'branchName';
  if (h.includes('是否需要自动化开发') || h.includes('自动化开发')) return 'aiFlag';
  if (h.includes('是否纯前端') || h.includes('纯前端') || h === 'frontendonly') return 'frontendOnly';
  if (h.includes('后端联调') || h.includes('联调文档') || h.includes('接口文档') || h === 'apidocurl') return 'apiDocUrl';
  if (h.includes('需求文档') || h === 'docurl') return 'docUrl';
  if (h.includes('禅道') || h === 'zentaourl') return 'zentaoUrl';
  if (h.includes('需求说明') || h.includes('需求名称') || h.includes('标题')) return 'title';
  if (h.includes('备注') || h === 'remark') return 'remark';
  return '';
}

function resolveTargetSheet(sheets, sheetName, repoPath) {
  const cfg = loadAppendPluginConfig();
  const excludedRe = cfg.excludedSheetPattern ? new RegExp(cfg.excludedSheetPattern, 'i') : null;
  const notExcluded = (s) => !excludedRe || !excludedRe.test(s.name);
  if (sheetName) {
    const exact = sheets.find((s) => s.name.toLowerCase() === String(sheetName).trim().toLowerCase());
    if (exact) return exact;
  }
  const repo = String(repoPath || '').trim().replace(/\\/g, '/').replace(/\/+$/, '').toLowerCase();
  if (repo) {
    const cfgMap = cfg && typeof cfg.repoMap === 'object' && cfg.repoMap ? cfg.repoMap : {};
    for (const item of REPO_SHEET_MATCHERS) {
      const mapped = String(cfgMap[item.key] || '').trim().replace(/\\/g, '/').replace(/\/+$/, '').toLowerCase();
      if ((mapped && mapped === repo) || item.matchRepo.test(repo)) {
        const matched = sheets.find((s) => notExcluded(s) && item.matchSheet.test(s.name));
        if (matched) return matched;
      }
    }
  }
  return sheets.find((s) => notExcluded(s) && /(^|[_-])erp([_-]?web)?$/i.test(s.name)) || sheets.find(notExcluded) || sheets[0] || null;
}

function readCellText(cAttrs, cInner, sharedStrings) {
  const t = cAttrs.t || '';
  if (t === 's') {
    const vMatch = cInner.match(/<v>([\s\S]*?)<\/v>/);
    return vMatch ? String(sharedStrings[Number(vMatch[1])] ?? '').trim() : '';
  }
  if (t === 'inlineStr') {
    let text = '';
    const tRe = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
    let tm;
    while ((tm = tRe.exec(cInner)) !== null) text += decodeXmlEntities(tm[1]);
    return text.trim();
  }
  const vMatch = cInner.match(/<v>([\s\S]*?)<\/v>/);
  return vMatch ? decodeXmlEntities(vMatch[1]).trim() : '';
}

export function appendRowToXlsx(xlsxPath, rowData) {
  const absPath = path.resolve(xlsxPath);
  if (!fs.existsSync(absPath)) {
    return { ok: false, appended: false, message: `本地表格不存在：${absPath}` };
  }

  const branchName = String(rowData.branchName || '').trim();
  if (!branchName) {
    return { ok: false, appended: false, message: '缺少 branchName，无法回写表格' };
  }

  let origBuf;
  try {
    origBuf = fs.readFileSync(absPath);
  } catch (err) {
    const code = err?.code || '';
    const locked = code === 'EBUSY' || code === 'EPERM' || code === 'EACCES';
    return {
      ok: false,
      appended: false,
      locked,
      message: locked ? `本地表格正被占用（${code}），请先关闭 Excel/WPS 后再回写：${absPath}` : `读取表格失败：${err.message}`,
    };
  }

  const entries = readZipRawEntries(origBuf);
  const entryMap = new Map(entries.map((e) => [e.name, e]));
  const sharedStrings = parseSharedStrings(inflateEntryText(entryMap.get('xl/sharedStrings.xml')));
  const sheets = parseWorkbookSheets(entryMap);
  const targetSheet = resolveTargetSheet(sheets, rowData.sheetName, rowData.repoPath);
  if (!targetSheet || !entryMap.has(targetSheet.sheetPath)) {
    return { ok: false, appended: false, message: `未找到目标工作表（sheetName=${rowData.sheetName || ''}, repoPath=${rowData.repoPath || ''}）` };
  }

  const sheetEntry = entryMap.get(targetSheet.sheetPath);
  const sheetXml = inflateEntryText(sheetEntry);

  // Locate header row, lastNonEmptyRow, and check duplicate branchName
  let headerRowIdx = -1;
  let colMap = {};
  let maxRowIndex = 0;
  let lastNonEmptyRowIndex = 0;
  let duplicateRowIndex = -1;
  let seenRowCount = 0;

  const rowRe = /<row\b([^>]*)>([\s\S]*?)<\/row>/g;
  let rm;
  while ((rm = rowRe.exec(sheetXml)) !== null) {
    const rowAttrs = parseAttributes(rm[1]);
    const rIdx = Number(rowAttrs.r || 0);
    if (rIdx > maxRowIndex) maxRowIndex = rIdx;
    seenRowCount++;

    const cellsByCol = new Map();
    let hasAnyText = false;
    const cellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
    let cm;
    while ((cm = cellRe.exec(rm[2])) !== null) {
      const cAttrs = parseAttributes(cm[1]);
      const ref = String(cAttrs.r || '').toUpperCase();
      const colMatch = ref.match(/^([A-Z]+)(\d+)$/);
      if (!colMatch) continue;
      const colIdx = colLettersToIndex(colMatch[1]);
      const text = readCellText(cAttrs, cm[2] || '', sharedStrings);
      if (text) hasAnyText = true;
      cellsByCol.set(colIdx, text);
    }
    if (hasAnyText && rIdx > lastNonEmptyRowIndex) {
      lastNonEmptyRowIndex = rIdx;
    }

    if (headerRowIdx < 0 && seenRowCount <= 5) {
      const candidate = {};
      for (const [colIdx, text] of cellsByCol.entries()) {
        const key = normalizeHeaderKey(text);
        if (key && candidate[key] === undefined) candidate[key] = colIdx;
      }
      if (candidate.branchName !== undefined) {
        headerRowIdx = rIdx;
        colMap = candidate;
        continue;
      }
    }

    if (headerRowIdx >= 0 && colMap.branchName !== undefined) {
      const existingBranch = String(cellsByCol.get(colMap.branchName) || '').trim();
      if (existingBranch && existingBranch.toLowerCase() === branchName.toLowerCase()) {
        duplicateRowIndex = rIdx;
      }
    }
  }

  if (headerRowIdx < 0 || colMap.branchName === undefined) {
    return { ok: false, appended: false, message: `工作表「${targetSheet.name}」未找到“分支名称”表头列` };
  }

  if (duplicateRowIndex > 0 && !rowData.force) {
    return {
      ok: true,
      appended: false,
      duplicate: true,
      sheetName: targetSheet.name,
      rowIndex: duplicateRowIndex,
      branchName,
      message: `工作表「${targetSheet.name}」第 ${duplicateRowIndex} 行已存在分支 ${branchName}，已跳过重复回写。`,
    };
  }

  const newRowIndex = Math.max(lastNonEmptyRowIndex, headerRowIdx) + 1;
  const frontendOnlyStr =
    typeof rowData.frontendOnly === 'boolean'
      ? (rowData.frontendOnly ? '是' : '')
      : String(rowData.frontendOnly || '').trim();
  const fieldValues = {
    branchName,
    title: String(rowData.title || '').trim(),
    zentaoUrl: String(rowData.zentaoUrl || '').trim(),
    docUrl: String(rowData.docUrl || '').trim(),
    apiDocUrl: String(rowData.apiDocUrl || '').trim(),
    aiFlag: String(rowData.aiFlag ?? '').trim(),
    frontendOnly: frontendOnlyStr,
    remark: String(rowData.remark || '').trim(),
  };

  // Build ordered cells by column index (OOXML requires ascending column order in a row)
  const cellPairs = [];
  for (const [key, colIdx] of Object.entries(colMap)) {
    const val = fieldValues[key];
    if (val) {
      cellPairs.push({ colIdx, val });
    }
  }
  cellPairs.sort((a, b) => a.colIdx - b.colIdx);

  const cellsXml = cellPairs
    .map(({ colIdx, val }) => {
      const ref = `${indexToColLetters(colIdx)}${newRowIndex}`;
      return `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${escapeXmlText(val)}</t></is></c>`;
    })
    .join('');

  const newRowXml = `<row r="${newRowIndex}">${cellsXml}</row>`;

  const closeTagIdx = sheetXml.lastIndexOf('</sheetData>');
  if (closeTagIdx < 0) {
    return { ok: false, appended: false, message: `工作表「${targetSheet.name}」缺少 </sheetData> 节点` };
  }

  // 若目标行号后存在末尾带格式的空白行，原地替换该空行或在顺序位置插入，避免 OOXML 行号乱序
  let updatedSheetXml;
  const existingEmptyRowRe = new RegExp(`<row\\b[^>]*\\br="${newRowIndex}"[^>]*>(?:[\\s\\S]*?<\\/row>)?|<row\\b[^>]*\\br="${newRowIndex}"[^>]*\\/>`);
  if (existingEmptyRowRe.test(sheetXml)) {
    updatedSheetXml = sheetXml.replace(existingEmptyRowRe, newRowXml);
  } else {
    const nextRowRe = /<row\b([^>]*)>/g;
    let insertPos = closeTagIdx;
    let nrm;
    while ((nrm = nextRowRe.exec(sheetXml)) !== null) {
      const nr = Number(parseAttributes(nrm[1]).r || 0);
      if (nr > newRowIndex) {
        insertPos = nrm.index;
        break;
      }
    }
    updatedSheetXml = sheetXml.slice(0, insertPos) + newRowXml + sheetXml.slice(insertPos);
  }

  // Update <dimension ref="A1:I165"/> if present
  updatedSheetXml = updatedSheetXml.replace(
    /(<dimension\b[^>]*\bref=")([A-Z]+\d+):([A-Z]+)(\d+)(")/,
    (_, pre, startRef, endCol, endRow, post) => {
      const nextEndRow = Math.max(Number(endRow), newRowIndex);
      return `${pre}${startRef}:${endCol}${nextEndRow}${post}`;
    }
  );

  replaceEntryText(sheetEntry, updatedSheetXml);
  const nextZipBuf = writeZipFromEntries(entries);

  // Write via temp file in same dir, then replace atomically
  const tmpPath = path.join(path.dirname(absPath), `.~append-${process.pid}-${Date.now()}.xlsx.tmp`);
  try {
    fs.writeFileSync(tmpPath, nextZipBuf);
    // Sanity check: re-parse ZIP entries of temp file before replacing original
    const verifyEntries = readZipRawEntries(fs.readFileSync(tmpPath));
    if (verifyEntries.length !== entries.length) {
      throw new Error('回写自检失败：ZIP 条目数不一致');
    }
    try {
      fs.renameSync(tmpPath, absPath);
    } catch (renameErr) {
      // On Windows, renameSync over existing file can throw EPERM/EEXIST/EBUSY; try copyFileSync fallback
      if (renameErr?.code === 'EBUSY' || renameErr?.code === 'EPERM' || renameErr?.code === 'EACCES') {
        try {
          fs.copyFileSync(tmpPath, absPath);
          fs.unlinkSync(tmpPath);
        } catch (copyErr) {
          throw copyErr;
        }
      } else {
        throw renameErr;
      }
    }
  } catch (err) {
    try {
      if (fs.existsSync(tmpPath)) fs.unlinkSync(tmpPath);
    } catch {
      // ignore cleanup error
    }
    const code = err?.code || '';
    const locked = code === 'EBUSY' || code === 'EPERM' || code === 'EACCES';
    return {
      ok: false,
      appended: false,
      locked,
      message: locked
        ? `无法回写本地表格（文件正被 Excel/WPS 占用，${code}），原文件未受损。请关闭表格后重试：${absPath}`
        : `回写本地表格失败：${err.message || err}`,
    };
  }

  return {
    ok: true,
    appended: true,
    duplicate: false,
    file: absPath,
    sheetName: targetSheet.name,
    rowIndex: newRowIndex,
    branchName,
    message: `已无损回写到「${path.basename(absPath)}」工作表「${targetSheet.name}」第 ${newRowIndex} 行（分支：${branchName}）。`,
  };
}

// CLI entrypoint
if (process.argv[1] && path.resolve(process.argv[1]) === path.resolve(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1'))) {
  const args = process.argv.slice(2);
  let filePath = '';
  let jsonStr = '';
  for (const arg of args) {
    if (arg.startsWith('--file=')) filePath = arg.slice('--file='.length);
    else if (arg.startsWith('--json=')) jsonStr = arg.slice('--json='.length);
  }
  if (!filePath || !jsonStr) {
    console.error('用法: node append-sheet-xlsx.mjs --file="<xlsxPath>" --json=\'{"branchName":"...","title":"..."}\'');
    process.exit(1);
  }
  try {
    const payload = JSON.parse(jsonStr);
    const res = appendRowToXlsx(filePath, payload);
    console.log(JSON.stringify(res, null, 2));
    if (!res.ok) process.exit(1);
  } catch (err) {
    console.error(JSON.stringify({ ok: false, appended: false, message: err.message || String(err) }));
    process.exit(1);
  }
}
