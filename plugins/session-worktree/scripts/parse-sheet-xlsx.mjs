#!/usr/bin/env node
/**
 * 零依赖企微/Excel (.xlsx) 需求表格高速解析脚本
 *
 * 用法：
 *   node parse-sheet-xlsx.mjs <xlsxPath1> [xlsxPath2 ...] [--trigger=是] [--keep | --delete]
 *
 * 核心行为：
 *   1. 纯 Node 内置模块解析 .xlsx（ZIP + OOXML），提取全部工作表、单元格文本、真实超链接 URL 及单元格背景色。
 *   2. 自动跳过「已标背景颜色」的行（约定：标色 = 已上线，无需巡检开发）。
 *   3. 自动映射三大主仓库（ERP / WMS / PDA）并按准入门槛分类（readyTasks / waitingApiDocTasks / skippedColoredTriggeredTasks）。
 *   4. 默认安全保留传入的 .xlsx 文件（适合本地长期维护的表格）；仅在显式传入 --delete 时才在 finally 中清理浏览器临时导出的文件。
 */

import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import zlib from 'node:zlib';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

function loadPluginConfig() {
  const cfgPath = path.resolve(__dirname, '..', 'config.json');
  try {
    return JSON.parse(fs.readFileSync(cfgPath, 'utf8'));
  } catch {
    return {};
  }
}

function buildRepoMap(overrides = {}) {
  const cfg = loadPluginConfig();
  const cfgMap = cfg && typeof cfg.repoMap === 'object' && cfg.repoMap ? cfg.repoMap : {};
  const erp = overrides.ERP || cfgMap.ERP || cfg.defaultRepoPath || '';
  const wms = overrides.WMS || cfgMap.WMS || '';
  const pda = overrides.PDA || cfgMap.PDA || '';
  return [
    { key: 'ERP', match: /(^|[_-])erp([_-]?web)?$/i, repoPath: erp },
    { key: 'WMS', match: /(^|[_-])wms([_-]?web)?$/i, repoPath: wms },
    { key: 'PDA', match: /(^|[_-])(wms[-_]?)?pda$/i, repoPath: pda },
  ];
}

let REPO_MAP = buildRepoMap();

// 可选排除工作表正则（可在 config.json 中配置 excludedSheetPattern）
const cfgForExclude = loadPluginConfig();
const EXCLUDED_SHEET_RE = cfgForExclude.excludedSheetPattern ? new RegExp(cfgForExclude.excludedSheetPattern, 'i') : null;

function resolveRepoPath(sheetName) {
  const name = String(sheetName || '').trim();
  if (!name || (EXCLUDED_SHEET_RE && EXCLUDED_SHEET_RE.test(name))) return null;
  for (const item of REPO_MAP) {
    if (item.match.test(name)) return item.repoPath;
  }
  return null;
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

function unzipEntries(buf) {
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
  const entries = new Map();
  let pos = cdOffset;

  for (let i = 0; i < cdCount; i++) {
    if (buf.readUInt32LE(pos) !== 0x02014b50) {
      throw new Error(`ZIP Central Directory 损坏（index=${i}）`);
    }
    const method = buf.readUInt16LE(pos + 10);
    const compSize = buf.readUInt32LE(pos + 20);
    const nameLen = buf.readUInt16LE(pos + 28);
    const extraLen = buf.readUInt16LE(pos + 30);
    const commentLen = buf.readUInt16LE(pos + 32);
    const localOffset = buf.readUInt32LE(pos + 42);
    const name = buf.subarray(pos + 46, pos + 46 + nameLen).toString('utf8');
    pos += 46 + nameLen + extraLen + commentLen;

    if (name.endsWith('/')) continue;

    const lNameLen = buf.readUInt16LE(localOffset + 26);
    const lExtraLen = buf.readUInt16LE(localOffset + 28);
    const dataStart = localOffset + 30 + lNameLen + lExtraLen;
    const raw = buf.subarray(dataStart, dataStart + compSize);

    let data;
    if (method === 0) {
      data = raw;
    } else if (method === 8) {
      data = zlib.inflateRawSync(raw);
    } else {
      throw new Error(`不支持的 ZIP 压缩方式 method=${method} (${name})`);
    }
    entries.set(name, data.toString('utf8'));
  }

  return entries;
}

function parseSharedStrings(xml) {
  if (!xml) return [];
  const strings = [];
  const siRe = /<si\b[^>]*>([\s\S]*?)<\/si>/g;
  let m;
  while ((m = siRe.exec(xml)) !== null) {
    const inner = m[1];
    let text = '';
    const tRe = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
    let tm;
    while ((tm = tRe.exec(inner)) !== null) {
      text += decodeXmlEntities(tm[1]);
    }
    strings.push(text);
  }
  return strings;
}

function isWhiteOrTransparentRgb(rgb) {
  const v = String(rgb || '').trim().toUpperCase();
  if (!v) return true;
  if (v === 'FFFFFF' || v === 'FFFFFFFF' || v === '00FFFFFF' || v === '00000000') return true;
  // 8 位 ARGB 且 alpha = 00（全透明）
  if (v.length === 8 && v.startsWith('00')) return true;
  return false;
}

function parseStyleFillMap(stylesXml) {
  // 返回 cellXf index => { colored: boolean, fillColor: string }
  const xfFillMap = [];
  if (!stylesXml) return xfFillMap;

  const fills = [];
  const fillsBlock = stylesXml.match(/<fills\b[^>]*>([\s\S]*?)<\/fills>/);
  if (fillsBlock) {
    const fillRe = /<fill\b[^>]*\/>|<fill\b[^>]*>([\s\S]*?)<\/fill>/g;
    let fm;
    while ((fm = fillRe.exec(fillsBlock[1])) !== null) {
      const inner = fm[1] || '';
      const pfMatch = inner.match(/<patternFill\b([^>]*?)(?:\/>|>([\s\S]*?)<\/patternFill>)/);
      if (!pfMatch) {
        fills.push({ colored: false, fillColor: '' });
        continue;
      }
      const pfAttrs = parseAttributes(pfMatch[1]);
      const pfInner = pfMatch[2] || '';
      const pType = String(pfAttrs.patternType || '').toLowerCase();

      // Excel 保留的 none / gray125 不是用户手动标色
      if (!pType || pType === 'none' || pType === 'gray125') {
        fills.push({ colored: false, fillColor: '' });
        continue;
      }

      const fgMatch = pfInner.match(/<fgColor\b([^>]*?)\/?>/);
      const bgMatch = pfInner.match(/<bgColor\b([^>]*?)\/?>/);
      const fgAttrs = fgMatch ? parseAttributes(fgMatch[1]) : {};
      const bgAttrs = bgMatch ? parseAttributes(bgMatch[1]) : {};

      if (fgAttrs.rgb) {
        const colored = !isWhiteOrTransparentRgb(fgAttrs.rgb);
        fills.push({ colored, fillColor: colored ? `#${fgAttrs.rgb.slice(-6)}` : '' });
      } else if (fgAttrs.theme !== undefined) {
        // theme="0" 通常是背景白色（带 tint 变灰才算着色）
        const isPlainWhiteTheme = fgAttrs.theme === '0' && (!fgAttrs.tint || Number(fgAttrs.tint) === 0);
        fills.push({
          colored: !isPlainWhiteTheme,
          fillColor: isPlainWhiteTheme ? '' : `theme:${fgAttrs.theme}${fgAttrs.tint ? `(${fgAttrs.tint})` : ''}`,
        });
      } else if (fgAttrs.indexed !== undefined) {
        // indexed 64 = System Foreground, 65 = System Background, 9 = White
        const idx = Number(fgAttrs.indexed);
        const colored = idx !== 64 && idx !== 65 && idx !== 9;
        fills.push({ colored, fillColor: colored ? `indexed:${idx}` : '' });
      } else if (bgAttrs.rgb && !isWhiteOrTransparentRgb(bgAttrs.rgb)) {
        fills.push({ colored: true, fillColor: `#${bgAttrs.rgb.slice(-6)}` });
      } else {
        fills.push({ colored: false, fillColor: '' });
      }
    }
  }

  const xfsBlock = stylesXml.match(/<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/);
  if (xfsBlock) {
    const xfRe = /<xf\b([^>]*?)(?:\/>|>[\s\S]*?<\/xf>)/g;
    let xm;
    while ((xm = xfRe.exec(xfsBlock[1])) !== null) {
      const attrs = parseAttributes(xm[1]);
      const fillId = Number(attrs.fillId || 0);
      xfFillMap.push(fills[fillId] || { colored: false, fillColor: '' });
    }
  }

  return xfFillMap;
}

function parseRels(relsXml) {
  const map = new Map();
  if (!relsXml) return map;
  const relRe = /<Relationship\b([^>]*?)\/?>/g;
  let m;
  while ((m = relRe.exec(relsXml)) !== null) {
    const attrs = parseAttributes(m[1]);
    if (attrs.Id && attrs.Target) {
      map.set(attrs.Id, attrs.Target);
    }
  }
  return map;
}

function parseWorkbookSheets(entries) {
  const wbXml = entries.get('xl/workbook.xml') || '';
  const wbRels = parseRels(entries.get('xl/_rels/workbook.xml.rels') || '');
  const sheets = [];
  const sheetRe = /<sheet\b([^>]*?)\/?>/g;
  let m;
  while ((m = sheetRe.exec(wbXml)) !== null) {
    const attrs = parseAttributes(m[1]);
    const rId = attrs['r:id'] || attrs.id;
    let target = wbRels.get(rId) || '';
    target = target.replace(/^\/+/, '');
    if (target && !target.startsWith('xl/')) {
      target = `xl/${target}`;
    }
    const baseName = path.posix.basename(target);
    const dirName = path.posix.dirname(target);
    const relsPath = target ? `${dirName}/_rels/${baseName}.rels` : '';
    sheets.push({
      name: attrs.name || '',
      sheetPath: target,
      relsPath,
    });
  }
  return sheets;
}

function parseHyperlinks(sheetXml, sheetRels) {
  const links = new Map();
  const hlBlock = sheetXml.match(/<hyperlinks\b[^>]*>([\s\S]*?)<\/hyperlinks>/);
  if (!hlBlock) return links;
  const hlRe = /<hyperlink\b([^>]*?)\/?>/g;
  let m;
  while ((m = hlRe.exec(hlBlock[1])) !== null) {
    const attrs = parseAttributes(m[1]);
    const ref = attrs.ref;
    const rId = attrs['r:id'];
    const target = (rId && sheetRels.get(rId)) || attrs.location || '';
    if (ref && target) {
      links.set(ref.toUpperCase(), target.trim());
    }
  }
  return links;
}

function extractFormulaHyperlink(formulaText) {
  if (!formulaText) return '';
  const m = formulaText.match(/HYPERLINK\s*\(\s*"([^"]+)"/i);
  return m ? m[1].trim() : '';
}

function extractUrlFromText(text) {
  const s = String(text || '').trim();
  const m = s.match(/https?:\/\/[^\s"'<>]+/i);
  return m ? m[0] : '';
}

function colLettersToIndex(letters) {
  let n = 0;
  for (let i = 0; i < letters.length; i++) {
    n = n * 26 + (letters.charCodeAt(i) - 64);
  }
  return n - 1;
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
  if (h.includes('上线时间')) return 'onlineTime';
  return '';
}

function parseSheetRows(sheetXml, sharedStrings, xfFillMap, hyperlinks) {
  const rows = [];
  const rowRe = /<row\b([^>]*)>([\s\S]*?)<\/row>/g;
  let rm;

  while ((rm = rowRe.exec(sheetXml)) !== null) {
    const rowAttrs = parseAttributes(rm[1]);
    const rowIndex = Number(rowAttrs.r || 0);
    const rowStyleIdx = rowAttrs.s !== undefined ? Number(rowAttrs.s) : -1;
    const rowStyleFill = rowStyleIdx >= 0 ? xfFillMap[rowStyleIdx] : null;
    const cellsByCol = new Map();
    const rowLevelColored = Boolean(rowStyleFill && rowStyleFill.colored);
    let rowColored = rowLevelColored;
    let rowFillColor = rowColored ? rowStyleFill.fillColor : '';

    const cellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
    let cm;
    while ((cm = cellRe.exec(rm[2])) !== null) {
      const cAttrs = parseAttributes(cm[1]);
      const cInner = cm[2] || '';
      const ref = String(cAttrs.r || '').toUpperCase();
      const colMatch = ref.match(/^([A-Z]+)(\d+)$/);
      if (!colMatch) continue;
      const colIdx = colLettersToIndex(colMatch[1]);
      const sIdx = cAttrs.s !== undefined ? Number(cAttrs.s) : 0;
      const styleInfo = xfFillMap[sIdx] || { colored: false, fillColor: '' };

      let value = '';
      const t = cAttrs.t || '';
      if (t === 's') {
        const vMatch = cInner.match(/<v>([\s\S]*?)<\/v>/);
        if (vMatch) {
          value = sharedStrings[Number(vMatch[1])] ?? '';
        }
      } else if (t === 'inlineStr') {
        const tRe = /<t\b[^>]*>([\s\S]*?)<\/t>/g;
        let tm;
        while ((tm = tRe.exec(cInner)) !== null) {
          value += decodeXmlEntities(tm[1]);
        }
      } else {
        const vMatch = cInner.match(/<v>([\s\S]*?)<\/v>/);
        if (vMatch) value = decodeXmlEntities(vMatch[1]);
      }

      const fMatch = cInner.match(/<f\b[^>]*>([\s\S]*?)<\/f>/);
      const formulaUrl = fMatch ? extractFormulaHyperlink(decodeXmlEntities(fMatch[1])) : '';
      const linkUrl = hyperlinks.get(ref) || formulaUrl || '';

      if (styleInfo.colored && !rowColored) {
        rowColored = true;
        rowFillColor = styleInfo.fillColor;
      }

      cellsByCol.set(colIdx, {
        ref,
        text: String(value || '').trim(),
        url: linkUrl,
        colored: styleInfo.colored,
        fillColor: styleInfo.fillColor,
      });
    }

    rows.push({
      rowIndex,
      rowLevelColored,
      colored: rowColored,
      fillColor: rowFillColor,
      cells: cellsByCol,
    });
  }

  return rows;
}

function analyzeWorkbook(xlsxPath, triggerFlag) {
  const buf = fs.readFileSync(xlsxPath);
  const entries = unzipEntries(buf);
  const sharedStrings = parseSharedStrings(entries.get('xl/sharedStrings.xml') || '');
  const xfFillMap = parseStyleFillMap(entries.get('xl/styles.xml') || '');
  const sheets = parseWorkbookSheets(entries);

  const sheetSummaries = [];
  const readyTasks = [];
  const waitingApiDocTasks = [];
  const skippedColoredTriggeredTasks = [];
  const uncoloredIndex = [];

  for (const sheet of sheets) {
    const sheetXml = entries.get(sheet.sheetPath);
    if (!sheetXml) continue;
    const sheetRels = parseRels(entries.get(sheet.relsPath) || '');
    const hyperlinks = parseHyperlinks(sheetXml, sheetRels);
    const rows = parseSheetRows(sheetXml, sharedStrings, xfFillMap, hyperlinks);
    const repoPath = resolveRepoPath(sheet.name);

    // 在前 5 行中定位表头行
    let headerRowIdx = -1;
    let colMap = {};
    let rawHeaders = [];
    for (let i = 0; i < Math.min(5, rows.length); i++) {
      const candidate = {};
      const hdrs = [];
      for (const [colIdx, cell] of rows[i].cells.entries()) {
        if (cell.text) hdrs.push(cell.text);
        const key = normalizeHeaderKey(cell.text);
        if (key && candidate[key] === undefined) {
          candidate[key] = colIdx;
        }
      }
      if (candidate.branchName !== undefined || candidate.aiFlag !== undefined) {
        headerRowIdx = i;
        colMap = candidate;
        rawHeaders = hdrs;
        break;
      }
    }

    let totalDataRows = 0;
    let skippedColoredRows = 0;
    let uncoloredRows = 0;

    if (headerRowIdx >= 0 && colMap.aiFlag !== undefined && repoPath) {
      for (let i = headerRowIdx + 1; i < rows.length; i++) {
        const row = rows[i];
        const getCell = (key) => (colMap[key] !== undefined ? row.cells.get(colMap[key]) : null);
        const branchCell = getCell('branchName');
        const titleCell = getCell('title');
        const aiFlagCell = getCell('aiFlag');

        const branchName = branchCell ? branchCell.text : '';
        const title = titleCell ? titleCell.text : '';
        const aiFlag = aiFlagCell ? aiFlagCell.text : '';

        if (!branchName && !title && !aiFlag) continue;
        totalDataRows++;

        const isTriggered = aiFlag === triggerFlag || aiFlag.includes(triggerFlag);

        // 约定：行级标色，或核心列（分支名称/需求说明/上线时间）标了背景颜色，视为已上线并跳过；
        // 备注列等非核心列局部高亮不再误判整行已上线。
        const onlineTimeCell = getCell('onlineTime');
        const coreColoredCell = [branchCell, titleCell, onlineTimeCell].find((c) => c && c.colored);
        const isRowOnlineColored = Boolean(row.rowLevelColored || coreColoredCell);
        const effectiveFillColor = row.rowLevelColored
          ? row.fillColor
          : (coreColoredCell ? coreColoredCell.fillColor : '');

        if (isRowOnlineColored) {
          skippedColoredRows++;
          if (isTriggered) {
            skippedColoredTriggeredTasks.push({
              sheetName: sheet.name,
              repoPath,
              rowIndex: row.rowIndex,
              branchName,
              title,
              aiFlag,
              fillColor: effectiveFillColor,
              reason: '行已标色（视为已上线），自动跳过',
            });
          }
          continue;
        }

        uncoloredRows++;

        const docCell = getCell('docUrl');
        const apiDocCell = getCell('apiDocUrl');
        const zentaoCell = getCell('zentaoUrl');
        const remarkCell = getCell('remark');
        const frontendOnlyCell = getCell('frontendOnly');

        const docUrl = (docCell && (docCell.url || extractUrlFromText(docCell.text) || docCell.text)) || '';
        const apiDocUrl = (apiDocCell && (apiDocCell.url || extractUrlFromText(apiDocCell.text) || apiDocCell.text)) || '';
        const zentaoUrl = (zentaoCell && (zentaoCell.url || extractUrlFromText(zentaoCell.text) || zentaoCell.text)) || '';
        const remark = (remarkCell && remarkCell.text) || '';
        const frontendOnlyText = (frontendOnlyCell && frontendOnlyCell.text) || '';
        const frontendOnly =
          Boolean(frontendOnlyText) &&
          !/^(否|不是|非纯前端|false|0|n|no)$/i.test(frontendOnlyText) &&
          (/(^|[^非不])(是|纯前端)/i.test(frontendOnlyText) || /^(true|1|y|yes)$/i.test(frontendOnlyText));

        const task = {
          sheetName: sheet.name,
          repoPath,
          rowIndex: row.rowIndex,
          branchName,
          title,
          docUrl,
          apiDocUrl,
          zentaoUrl,
          remark,
          aiFlag,
          frontendOnly,
        };

        uncoloredIndex.push(task);
        if (!isTriggered) continue;

        if (apiDocUrl || frontendOnly) {
          readyTasks.push(task);
        } else {
          waitingApiDocTasks.push(task);
        }
      }
    }

    sheetSummaries.push({
      sheetName: sheet.name,
      repoPath,
      hasAiFlagColumn: colMap.aiFlag !== undefined,
      headers: rawHeaders,
      totalDataRows,
      skippedColoredRows,
      uncoloredRows,
    });
  }

  return {
    file: path.basename(xlsxPath),
    sheets: sheetSummaries,
    readyTasks,
    waitingApiDocTasks,
    skippedColoredTriggeredTasks,
    uncoloredIndex,
  };
}

function main() {
  const startedAt = Date.now();
  const args = process.argv.slice(2);
  let triggerFlag = '是';
  let keepFiles = true;
  const repoOverrides = {};
  const files = [];

  for (const arg of args) {
    if (arg.startsWith('--trigger=')) {
      triggerFlag = arg.slice('--trigger='.length).trim() || '是';
    } else if (arg.startsWith('--erp=')) {
      repoOverrides.ERP = arg.slice('--erp='.length).trim();
    } else if (arg.startsWith('--wms=')) {
      repoOverrides.WMS = arg.slice('--wms='.length).trim();
    } else if (arg.startsWith('--pda=')) {
      repoOverrides.PDA = arg.slice('--pda='.length).trim();
    } else if (arg === '--keep') {
      keepFiles = true;
    } else if (arg === '--delete') {
      keepFiles = false;
    } else if (!arg.startsWith('--')) {
      files.push(path.resolve(arg));
    }
  }
  REPO_MAP = buildRepoMap(repoOverrides);

  if (files.length === 0) {
    console.error('用法: node parse-sheet-xlsx.mjs <xlsxPath1> [xlsxPath2 ...] [--trigger=是] [--keep | --delete]');
    process.exit(1);
  }

  const results = [];
  const errors = [];
  const deletedFiles = [];

  try {
    for (const filePath of files) {
      try {
        results.push(analyzeWorkbook(filePath, triggerFlag));
      } catch (err) {
        errors.push({ file: filePath, error: err && err.message ? err.message : String(err) });
      }
    }
  } finally {
    if (!keepFiles) {
      for (const filePath of files) {
        try {
          if (fs.existsSync(filePath)) {
            fs.unlinkSync(filePath);
            deletedFiles.push(filePath);
          }
        } catch (err) {
          errors.push({ file: filePath, error: `删除临时文件失败: ${err.message || err}` });
        }
      }
    }
  }

  const output = {
    triggerFlag,
    elapsedMs: Date.now() - startedAt,
    sheets: results.flatMap((r) => r.sheets),
    readyTasks: results.flatMap((r) => r.readyTasks),
    waitingApiDocTasks: results.flatMap((r) => r.waitingApiDocTasks),
    skippedColoredTriggeredTasks: results.flatMap((r) => r.skippedColoredTriggeredTasks),
    uncoloredIndex: results.flatMap((r) => r.uncoloredIndex),
    deletedFiles,
    errors,
  };

  console.log(JSON.stringify(output, null, 2));
  if (errors.length > 0 && results.length === 0) {
    process.exit(1);
  }
}

main();
