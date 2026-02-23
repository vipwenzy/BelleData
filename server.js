const express = require('express');
const path = require('path');
const fs = require('fs');
const XLSX = require('xlsx');

const app = express();
const PORT = process.env.PORT || 3000;
const DATA_DIR = path.join(__dirname, 'Data');
const REPORT_DIR = path.join(__dirname, 'Report');
const REPORT_FILE_PREFIX = 'report_';
const REPORT_FILE_EXT = '.json';

// 品牌标准名与别名映射（用于识别行）
const BRAND_MAP = {
  '集团整体': ['集团', '集团整体', '合计', '大盘', '整体', '总计'],
  'OGR': ['OGR'],
  'SKAP': ['SKAP', '圣伽步'],
  'Bata': ['Bata', '拔佳'],
  '美丽宝': ['美丽宝', 'Mirabell']
};

const BRAND_ORDER = ['集团整体', 'OGR', 'Bata', 'SKAP', '美丽宝'];
const CORE_BRANDS = ['OGR', 'SKAP', 'Bata', '美丽宝'];

function normalizeBrand(raw) {
  if (!raw || typeof raw !== 'string') return null;
  const s = String(raw).trim();
  for (const [standard, aliases] of Object.entries(BRAND_MAP)) {
    if (aliases.some(a => s === a || s.includes(a))) return standard;
  }
  return null;
}

function findColumnIndex(headerRow, keywords, excludeKeywords = []) {
  for (let i = 0; i < headerRow.length; i++) {
    const cell = String(headerRow[i] || '').trim();
    if (excludeKeywords.some(e => cell.includes(e))) continue;
    if (keywords.some(k => cell.includes(k))) return i;
  }
  return -1;
}

function parseNumber(val) {
  if (val == null || val === '') return null;
  if (typeof val === 'number' && !Number.isNaN(val)) return val;
  const s = String(val).replace(/,/g, '').replace(/%/g, '').trim();
  const n = parseFloat(s);
  return Number.isNaN(n) ? null : n;
}

/** 若为 0~1 之间的小数则视为比例，转为百分比数值（如 0.93 -> 93） */
function asPercent(val) {
  const n = parseNumber(val);
  if (n == null) return null;
  if (n > 0 && n <= 1) return n * 100;
  return n;
}

function getLatestExcelFile() {
  if (!fs.existsSync(DATA_DIR)) return null;
  const files = listDataFiles();
  return files.length ? files[0] : null;
}

/** 列出 Data 目录下所有 Excel 文件（排除临时文件），按 mtime 降序 */
function listDataFiles() {
  if (!fs.existsSync(DATA_DIR)) return [];
  return fs.readdirSync(DATA_DIR)
    .filter(f => /\.(xlsx|xls)$/i.test(f) && !f.startsWith('~$'))
    .map(f => ({
      name: f,
      path: path.join(DATA_DIR, f),
      mtime: fs.statSync(path.join(DATA_DIR, f)).mtime
    }))
    .sort((a, b) => b.mtime - a.mtime);
}

/** 按文件名获取 Data 中的 Excel 文件信息 */
function getExcelFileByName(filename) {
  if (!filename) return null;
  const safe = path.basename(filename);
  const filePath = path.join(DATA_DIR, safe);
  if (!fs.existsSync(filePath)) return null;
  return { name: safe, path: filePath, mtime: fs.statSync(filePath).mtime };
}

function parseSheet(workbook, sheetName) {
  const sheet = workbook.Sheets[sheetName];
  if (!sheet) return null;
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
  if (!rows.length) return null;
  // 支持单行表头或两行表头：若第 0 行不含「达成率」「品牌」，则用第 1、2 行合并为表头，数据从第 3 行起
  let headerRow = rows[0].map(c => String(c || '').trim());
  let dataStartRow = 1;
  if (findColumnIndex(headerRow, ['达成率', '目标达成率']) < 0 && findColumnIndex(headerRow, ['品牌', '品牌名称', '维度']) < 0 && rows.length >= 3) {
    const r1 = rows[1].map(c => String(c || '').trim());
    const r2 = rows[2].map(c => String(c || '').trim());
    const maxLen = Math.max(r1.length, r2.length);
    headerRow = [];
    for (let i = 0; i < maxLen; i++) headerRow.push((r1[i] || r2[i] || '').trim() || (r2[i] || r1[i] || '').trim());
    dataStartRow = 3;
  }
  const brandCol = findColumnIndex(headerRow, ['品牌', '品牌名称', '维度']);
  if (brandCol < 0) return null;

  const colAchieve = findColumnIndex(headerRow, ['达成率', '目标达成率']);
  const colYoy = findColumnIndex(headerRow, ['销售额同比', '同比', 'YoY', '销售同比']);
  const colMargin = findColumnIndex(headerRow, ['毛利率']);
  const colMarginYoy = findColumnIndex(headerRow, ['毛利率同比', '毛利同比', '毛利率 YoY']);
  const colMarginLast = findColumnIndex(headerRow, ['上年毛利率', '上年同期毛利率']);
  const colSales = findColumnIndex(headerRow, ['最终销额', '销额', '销售额'], ['同比']);
  const colAvgPrice = findColumnIndex(headerRow, ['最终均价', '均价', '平均单价']);
  const colChannel = findColumnIndex(headerRow, ['渠道', '渠道类型']);

  const data = [];
  for (let i = dataStartRow; i < rows.length; i++) {
    const row = rows[i];
    const brandRaw = row[brandCol];
    const brand = normalizeBrand(brandRaw);
    if (!brand) continue;

    const achieveRate = colAchieve >= 0 ? asPercent(row[colAchieve]) : null;
    const yoyRate = colYoy >= 0 ? asPercent(row[colYoy]) : null;
    const marginRate = colMargin >= 0 ? asPercent(row[colMargin]) : null;
    let marginYoy = colMarginYoy >= 0 ? parseNumber(row[colMarginYoy]) : null;
    if (marginYoy != null && marginYoy > -1 && marginYoy < 1 && marginYoy !== 0) marginYoy = marginYoy * 100; // 百分点可能为小数
    if (marginYoy == null && colMarginLast >= 0 && marginRate != null) {
      const lastMargin = parseNumber(row[colMarginLast]);
      if (lastMargin != null) marginYoy = marginRate - lastMargin; // 百分点
    }
    const sales = colSales >= 0 ? parseNumber(row[colSales]) : null;
    const avgPrice = colAvgPrice >= 0 ? parseNumber(row[colAvgPrice]) : null;
    const channel = colChannel >= 0 ? String(row[colChannel] || '').trim() : null;

    data.push({
      brand,
      brandRaw: String(brandRaw || ''),
      achieveRate,
      yoyRate,
      marginRate,
      marginYoy,
      sales,
      avgPrice,
      channel: channel || null
    });
  }
  return { data, hasChannel: colChannel >= 0 };
}

function aggregateByBrand(parsed) {
  const byBrand = {};
  for (const row of parsed.data) {
    const key = row.brand;
    if (!byBrand[key]) byBrand[key] = { rows: [], brand: key };
    byBrand[key].rows.push(row);
  }
  const result = {};
  for (const brand of BRAND_ORDER) {
    const info = byBrand[brand];
    if (!info) {
      result[brand] = { name: brand, nameLabel: getBrandLabel(brand, ''), achieveRate: null, yoyRate: null, marginRate: null, marginYoy: null, sales: null, avgPrice: null, channels: [] };
      continue;
    }
    const rows = info.rows;
    // 有渠道列时：优先取“合计”或渠道为空的作为主指标行，否则取第一行
    const totalRow = rows.find(r => !r.channel || r.channel === '合计' || r.channel === '总计') || rows[0];
    const hasChannel = parsed.hasChannel && rows.some(r => r.channel && r.channel !== '合计' && r.channel !== '总计');
    const channels = hasChannel ? rows.filter(r => r.channel && r.channel !== '合计' && r.channel !== '总计').map(r => ({ channel: r.channel, yoyRate: r.yoyRate })) : [];
    result[brand] = {
      name: brand,
      nameLabel: getBrandLabel(brand, totalRow.brandRaw),
      achieveRate: totalRow.achieveRate,
      yoyRate: totalRow.yoyRate,
      marginRate: totalRow.marginRate,
      marginYoy: totalRow.marginYoy,
      sales: totalRow.sales,
      avgPrice: totalRow.avgPrice,
      channels
    };
  }
  return result;
}

function getBrandLabel(brand, raw) {
  const labels = { 'OGR': 'OGR', 'Bata': 'Bata (拔佳)', 'SKAP': 'SKAP (圣伽步)', '美丽宝': '美丽宝 (Mirabell)', '集团整体': '集团整体' };
  return labels[brand] || brand;
}

function buildTableRows(byBrand) {
  return BRAND_ORDER.map(b => {
    const r = byBrand[b];
    return {
      name: r.name,
      nameLabel: r.nameLabel,
      achieveRate: r.achieveRate,
      yoyRate: r.yoyRate,
      marginRate: r.marginRate,
      marginYoy: r.marginYoy,
      sales: r.sales,
      avgPrice: r.avgPrice
    };
  });
}

function buildChannelByBrand(byBrand) {
  const out = {};
  for (const b of CORE_BRANDS) {
    const r = byBrand[b];
    out[b] = (r && r.channels && r.channels.length) ? r.channels : [];
  }
  return out;
}

function ruleBasedChannelInsight(brand, channels, groupYoy) {
  const name = getBrandLabel(brand, '');
  if (!channels || !channels.length) {
    return `${name}：暂无分渠道数据，请确认数据源是否包含渠道维度。`;
  }
  const sorted = [...channels].sort((a, b) => (b.yoyRate || 0) - (a.yoyRate || 0));
  const best = sorted[0];
  const worst = sorted[sorted.length - 1];
  let text = `${name}：`;
  const fmt2 = (v) => (v != null && typeof v === 'number') ? v.toFixed(2) : '';
  if (best && best.yoyRate != null) text += `增长最佳渠道为「${best.channel}」（同比 ${fmt2(best.yoyRate)}%）`;
  if (worst && worst !== best && worst.yoyRate != null) text += `；「${worst.channel}」同比 ${fmt2(worst.yoyRate)}%，需关注。`;
  if (groupYoy != null) text += ` 集团同比 ${fmt2(groupYoy)}%，可对比各渠道与大盘表现。`;
  return text;
}

function ruleBasedInsights(byBrand) {
  const group = byBrand['集团整体'];
  const groupAchieve = group && group.achieveRate != null ? group.achieveRate : null;
  const groupYoy = group && group.yoyRate != null ? group.yoyRate : null;
  const groupMargin = group && group.marginRate != null ? group.marginRate : null;

  let achieveText = '各品牌与集团达成率对比如上。';
  if (groupAchieve != null) {
    const below = CORE_BRANDS.filter(b => byBrand[b] && byBrand[b].achieveRate != null && byBrand[b].achieveRate < groupAchieve);
    if (below.length === 4) achieveText = `四个品牌均未达到集团 ${groupAchieve}% 的平均水平，需加强目标管理。`;
    else if (below.length > 0) achieveText = `${below.map(b => getBrandLabel(b, '')).join('、')} 低于集团达成率；可对照图表优化。`;
  }

  let yoyText = '各品牌销售额同比对比如上。';
  if (groupYoy != null) {
    const above = CORE_BRANDS.filter(b => byBrand[b] && byBrand[b].yoyRate != null && byBrand[b].yoyRate > groupYoy);
    if (above.length > 0) yoyText = `${above.map(b => getBrandLabel(b, '')).join('、')} 增速高于集团；其余品牌可深挖增长点。`;
  }

  return { achieveText, yoyText };
}

function fmt2(v) {
  return (v != null && typeof v === 'number') ? Number(v).toFixed(2) : '';
}

function ruleBasedSuggestions(byBrand) {
  const group = byBrand['集团整体'];
  const groupAchieve = group && group.achieveRate != null ? group.achieveRate : null;
  const groupMargin = group && group.marginRate != null ? group.marginRate : null;
  const suggestions = [];
  const cards = [
    { brand: '美丽宝', icon: 'bullseye', color: 'purple', title: '目标重塑', defaultText: '尽管增长强劲且毛利极高，但达成率若偏低说明预算设定存在脱节。建议重新评估市场潜力并科学调整目标基线。' },
    { brand: 'OGR', icon: 'rocket', color: 'belle', title: '营销扩张', defaultText: '高毛利优势显著但销售规模若受限，应充分利用高溢价带来的利润空间，加大前端营销投入以提升全渠道业绩规模。' },
    { brand: 'SKAP', icon: 'magnifying-glass-chart', color: 'orange', title: '深度挖潜', defaultText: '若处于多重指标全面落后状态，需要紧急且深入地分析其核心竞争力与渠道布局效率，寻找业务突破点。' },
    { brand: 'Bata', icon: 'shield-halved', color: 'blue', title: '结构优化', defaultText: '作为大盘稳健基石，可尝试通过引进具有高品牌溢价的尖刀产品或提升高毛利核心款占比，逐步优化盈利结构。' }
  ];
  for (const c of cards) {
    const r = byBrand[c.brand];
    let text = c.defaultText;
    if (r) {
      if (r.achieveRate != null && groupAchieve != null && r.achieveRate < 30) text = `达成率仅 ${fmt2(r.achieveRate)}%，目标设定可能偏离实际。建议重新评估市场潜力并科学调整目标基线。`;
      else if (r.marginRate != null && groupMargin != null && r.marginRate > groupMargin) text = `毛利率 ${fmt2(r.marginRate)}% 高于集团，具备溢价能力。应加大营销投入以提升销量与规模。`;
      else if (r.yoyRate != null && group && group.yoyRate != null && r.yoyRate < group.yoyRate) text = `增速 ${fmt2(r.yoyRate)}% 低于集团，需深入分析渠道与产品结构，寻找增长突破点。`;
    }
    suggestions.push({ brand: c.brand, icon: c.icon, color: c.color, title: `${c.brand}: ${c.title}`, text });
  }
  return suggestions;
}

function ruleBasedAdvantageDisadvantage(byBrand) {
  const group = byBrand['集团整体'];
  const groupAchieve = group && group.achieveRate != null ? group.achieveRate : null;
  const groupYoy = group && group.yoyRate != null ? group.yoyRate : null;
  const groupMargin = group && group.marginRate != null ? group.marginRate : null;
  const lines = {};
  for (const b of CORE_BRANDS) {
    const r = byBrand[b];
    let text = '';
    if (!r) text = '暂无该品牌数据。';
    else {
      const adv = [];
      const dis = [];
      if (r.marginRate != null && groupMargin != null && r.marginRate > groupMargin) adv.push(`高毛利（${fmt2(r.marginRate)}%）带来强溢价能力`);
      if (r.avgPrice != null && r.avgPrice > 400) adv.push(`均价 ${fmt2(r.avgPrice)} 元处于中高端定位`);
      if (r.yoyRate != null && groupYoy != null && r.yoyRate > groupYoy) adv.push(`销售额同比 ${fmt2(r.yoyRate)}% 高于集团，增长强劲`);
      if (r.achieveRate != null && groupAchieve != null && r.achieveRate >= groupAchieve) adv.push(`达成率 ${fmt2(r.achieveRate)}% 达标或优于集团`);
      if (r.achieveRate != null && groupAchieve != null && r.achieveRate < groupAchieve) dis.push(`达成率 ${fmt2(r.achieveRate)}% 低于集团`);
      if (r.yoyRate != null && groupYoy != null && r.yoyRate < groupYoy) dis.push(`增速 ${fmt2(r.yoyRate)}% 落后于大盘`);
      if (r.marginRate != null && groupMargin != null && r.marginRate < groupMargin) dis.push(`毛利率 ${fmt2(r.marginRate)}% 低于集团，盈利承压`);
      text = [adv.join('；'), dis.join('；')].filter(Boolean).join(' 但 ').trim() || '数据待完善。';
    }
    lines[b] = text;
  }
  return lines;
}

function marginInsightCards(byBrand) {
  const group = byBrand['集团整体'];
  const groupMargin = group && group.marginRate != null ? group.marginRate : null;
  const high = [];
  const low = [];
  for (const b of CORE_BRANDS) {
    const r = byBrand[b];
    if (!r || r.marginRate == null) continue;
    if (groupMargin != null && r.marginRate >= groupMargin) high.push({ brand: getBrandLabel(b, ''), value: r.marginRate });
    else low.push({ brand: getBrandLabel(b, ''), value: r.marginRate });
  }
  high.sort((a, b) => b.value - a.value);
  low.sort((a, b) => a.value - b.value);
  return {
    highMargin: high[0] || null,
    lowMargin: low,
    groupMargin
  };
}

// ---------- Report 目录与流水线 ----------
function ensureReportDir() {
  if (!fs.existsSync(REPORT_DIR)) fs.mkdirSync(REPORT_DIR, { recursive: true });
}

function buildReportPayload(byBrand, tableRows, dataDate, dataSourceFile) {
  const group = byBrand['集团整体'];
  const groupYoy = group && group.yoyRate != null ? group.yoyRate : null;
  const channelByBrand = buildChannelByBrand(byBrand);
  const channelInsights = {};
  for (const b of CORE_BRANDS) {
    channelInsights[b] = ruleBasedChannelInsight(b, (byBrand[b] && byBrand[b].channels) || [], groupYoy);
  }
  const { achieveText, yoyText } = ruleBasedInsights(byBrand);
  const suggestions = ruleBasedSuggestions(byBrand);
  const advantageDisadvantage = ruleBasedAdvantageDisadvantage(byBrand);
  const marginCards = marginInsightCards(byBrand);
  const marginYoy = {};
  for (const b of BRAND_ORDER) {
    const r = byBrand[b];
    marginYoy[b] = r && r.marginYoy != null ? r.marginYoy : null;
  }
  return {
    dataDate: dataDate || null,
    dataSourceFile: dataSourceFile || null,
    periodLabel: null,
    tableRows,
    achieveRate: tableRows.reduce((o, r) => { o[r.name] = r.achieveRate; return o; }, {}),
    yoyRate: tableRows.reduce((o, r) => { o[r.name] = r.yoyRate; return o; }, {}),
    marginRate: tableRows.reduce((o, r) => { o[r.name] = r.marginRate; return o; }, {}),
    marginYoy,
    channelByBrand,
    channelInsights,
    insights: { achieveText, yoyText },
    suggestions,
    advantageDisadvantage,
    marginCards
  };
}

/** 从文件名生成销售额同比的月份周期标签（用于展示） */
function periodLabelFromFileName(fileName) {
  if (!fileName || typeof fileName !== 'string') return null;
  const base = fileName.replace(/\.(xlsx|xls)$/i, '').trim();
  return base || null;
}

/** 从数据日期 YYYY-MM-DD 生成同比年月说明，如 "2026年2月 vs 2025年2月" */
function yoyPeriodLabelFromDataDate(dataDate) {
  if (!dataDate || typeof dataDate !== 'string') return null;
  const m = dataDate.match(/^(\d{4})-(\d{1,2})/);
  if (!m) return null;
  const y = parseInt(m[1], 10);
  const mon = parseInt(m[2], 10);
  return y + '年' + mon + '月 vs ' + (y - 1) + '年' + mon + '月';
}

/** 从指定 Excel 文件生成报告 payload（不写 Report）。file 为 { name, path, mtime }。返回 { error, message } 或 { payload, dataSourceFile, dataDate } */
function generateReportFromFile(file) {
  if (!file) return { error: 'NO_DATA', message: '暂无原始数据' };
  try {
    const workbook = XLSX.readFile(file.path, { type: 'file', cellDates: true });
    const sheetName = workbook.SheetNames.find(n => n.includes('鞋品牌')) || workbook.SheetNames[0];
    if (!sheetName) return { error: 'NO_SHEET', message: '未找到「鞋品牌」表，请检查数据文件' };
    const parsed = parseSheet(workbook, sheetName);
    if (!parsed || !parsed.data.length) {
      return { error: 'PARSE_ERROR', message: '无法解析「鞋品牌」表数据，请检查列名是否包含品牌、达成率、同比、毛利率等' };
    }
    const byBrand = aggregateByBrand(parsed);
    const tableRows = buildTableRows(byBrand);
    const dataDate = file.mtime.toISOString().slice(0, 10);
    const periodLabel = periodLabelFromFileName(file.name);
    const yoyPeriodLabel = yoyPeriodLabelFromDataDate(dataDate);
    const payload = buildReportPayload(byBrand, tableRows, dataDate, file.name);
    if (periodLabel) payload.periodLabel = periodLabel;
    if (yoyPeriodLabel) payload.yoyPeriodLabel = yoyPeriodLabel;
    return { payload, dataSourceFile: file.name, dataDate };
  } catch (err) {
    return { error: 'PARSE_ERROR', message: err.message || '数据文件解析失败，请检查文件是否完整' };
  }
}

/** 从 Data 目录最新 Excel 生成报告 payload（不写 Report）。返回 { error, message } 或 { payload, dataSourceFile, dataDate } */
function generateReportFromData() {
  const latest = getLatestExcelFile();
  if (!latest) return { error: 'NO_DATA', message: '暂无原始数据，请先将钉钉导出的 Excel 放入 Data 目录' };
  return generateReportFromFile(latest);
}

/** 查找已存在的、由指定数据源文件生成的报告，返回 { id, filePath } 或 null（一个 Excel 只对应一个报告） */
function findReportByDataSourceFile(dataSourceFile) {
  if (!dataSourceFile) return null;
  ensureReportDir();
  const files = fs.readdirSync(REPORT_DIR)
    .filter(f => f.startsWith(REPORT_FILE_PREFIX) && f.endsWith(REPORT_FILE_EXT));
  for (const f of files) {
    const fp = path.join(REPORT_DIR, f);
    try {
      const data = JSON.parse(fs.readFileSync(fp, 'utf8'));
      if (data.dataSourceFile === dataSourceFile) {
        const id = f.slice(REPORT_FILE_PREFIX.length, -REPORT_FILE_EXT.length);
        return { id, filePath: fp };
      }
    } catch (_) {}
  }
  return null;
}

/** 将报告 payload 写入 Report 目录。若存在同数据源报告则覆盖，否则新建。返回 reportId */
function saveReportToReportDir(payload) {
  ensureReportDir();
  const now = new Date();
  const pad = (n) => String(n).padStart(2, '0');
  const existing = findReportByDataSourceFile(payload.dataSourceFile);
  let reportId;
  let filePath;
  if (existing) {
    reportId = existing.id;
    filePath = existing.filePath;
  } else {
    reportId = `${now.getFullYear()}${pad(now.getMonth() + 1)}${pad(now.getDate())}_${pad(now.getHours())}${pad(now.getMinutes())}${pad(now.getSeconds())}`;
    filePath = path.join(REPORT_DIR, REPORT_FILE_PREFIX + reportId + REPORT_FILE_EXT);
  }
  const toSave = { reportId, createdAt: now.toISOString(), dataSourceFile: payload.dataSourceFile, dataDate: payload.dataDate, ...payload };
  fs.writeFileSync(filePath, JSON.stringify(toSave, null, 2), 'utf8');
  return reportId;
}

/** 从 Report 目录读取最新一份报告，返回解析后的对象（含 reportId、createdAt 等）或 null */
function getLatestReportFromReportDir() {
  ensureReportDir();
  const files = fs.readdirSync(REPORT_DIR)
    .filter(f => f.startsWith(REPORT_FILE_PREFIX) && f.endsWith(REPORT_FILE_EXT))
    .map(f => ({ name: f, path: path.join(REPORT_DIR, f), mtime: fs.statSync(path.join(REPORT_DIR, f)).mtime }))
    .sort((a, b) => b.mtime - a.mtime);
  if (!files.length) return null;
  const content = fs.readFileSync(files[0].path, 'utf8');
  return JSON.parse(content);
}

/** 历史记录列表：{ id, dataSourceFile, createdAt } */
function getReportHistory() {
  ensureReportDir();
  const files = fs.readdirSync(REPORT_DIR)
    .filter(f => f.startsWith(REPORT_FILE_PREFIX) && f.endsWith(REPORT_FILE_EXT))
    .map(f => {
      const fp = path.join(REPORT_DIR, f);
      const stat = fs.statSync(fp);
      const id = f.slice(REPORT_FILE_PREFIX.length, -REPORT_FILE_EXT.length);
      let dataSourceFile = null;
      let createdAt = stat.mtime.toISOString();
      try {
        const data = JSON.parse(fs.readFileSync(fp, 'utf8'));
        dataSourceFile = data.dataSourceFile || null;
        createdAt = data.createdAt || createdAt;
      } catch (_) {}
      return { id, dataSourceFile, createdAt };
    })
    .sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt));
  return files;
}

/** 原始数据列表：Data 目录下每个文件 + 对应报告信息（若有）。返回 { name, mtime, reportId?, reportCreatedAt? }[] */
function getDataFilesWithReportInfo() {
  const files = listDataFiles();
  const reportBySource = {};
  ensureReportDir();
  try {
    fs.readdirSync(REPORT_DIR)
      .filter(f => f.startsWith(REPORT_FILE_PREFIX) && f.endsWith(REPORT_FILE_EXT))
      .forEach(f => {
        const fp = path.join(REPORT_DIR, f);
        try {
          const data = JSON.parse(fs.readFileSync(fp, 'utf8'));
          const src = data.dataSourceFile;
          if (src) reportBySource[src] = { reportId: data.reportId, createdAt: data.createdAt };
        } catch (_) {}
      });
  } catch (_) {}
  return files.map(f => {
    const r = reportBySource[f.name];
    return {
      name: f.name,
      mtime: f.mtime.toISOString(),
      reportId: r ? r.reportId : null,
      reportCreatedAt: r ? r.createdAt : null
    };
  });
}

/** 按 reportId 读取某次报告，返回与 latest-report 同结构的 payload（用于历史可视化） */
function getReportById(reportId) {
  const safeId = reportId.replace(/[^0-9_]/g, '');
  const fileName = REPORT_FILE_PREFIX + safeId + REPORT_FILE_EXT;
  const filePath = path.join(REPORT_DIR, fileName);
  if (!fs.existsSync(filePath)) return null;
  const data = JSON.parse(fs.readFileSync(filePath, 'utf8'));
  const yoyPeriodLabel = data.yoyPeriodLabel || (data.dataDate ? yoyPeriodLabelFromDataDate(data.dataDate) : null);
  return {
    dataDate: data.dataDate,
    dataSourceFile: data.dataSourceFile,
    periodLabel: data.periodLabel || null,
    yoyPeriodLabel,
    tableRows: data.tableRows,
    achieveRate: data.achieveRate,
    yoyRate: data.yoyRate,
    marginRate: data.marginRate,
    marginYoy: data.marginYoy,
    channelByBrand: data.channelByBrand,
    channelInsights: data.channelInsights,
    insights: data.insights,
    suggestions: data.suggestions,
    advantageDisadvantage: data.advantageDisadvantage,
    marginCards: data.marginCards
  };
}

/** 删除报告：删除 Report 中间文件及 Data 中对应的原始数据文件 */
function deleteReportById(reportId) {
  const data = getReportById(reportId);
  if (!data) return { error: 'NOT_FOUND' };
  const safeId = reportId.replace(/[^0-9_]/g, '');
  const filePath = path.join(REPORT_DIR, REPORT_FILE_PREFIX + safeId + REPORT_FILE_EXT);
  if (fs.existsSync(filePath)) fs.unlinkSync(filePath);
  const dataFilePath = data.dataSourceFile ? path.join(DATA_DIR, data.dataSourceFile) : null;
  if (dataFilePath && fs.existsSync(dataFilePath)) fs.unlinkSync(dataFilePath);
  return { ok: true };
}

/** 删除原始数据文件：删除 Data 中指定文件；若存在以其为数据源的报告则一并删除 */
function deleteDataFile(filename) {
  if (!filename) return { error: 'BAD_REQUEST' };
  const safe = path.basename(filename).replace(/\.\./g, '');
  const dataFilePath = path.join(DATA_DIR, safe);
  if (!fs.existsSync(dataFilePath)) return { error: 'NOT_FOUND' };
  const existing = findReportByDataSourceFile(safe);
  if (existing && existing.filePath && fs.existsSync(existing.filePath)) fs.unlinkSync(existing.filePath);
  fs.unlinkSync(dataFilePath);
  return { ok: true };
}

// 静态资源
app.use(express.json());
app.use(express.static(__dirname));

// 生成报告：从 Data 读指定或最新 Excel → AI 洞察 → 写入 Report（同数据源则覆盖）
app.post('/api/generate-report', (req, res) => {
  try {
    const filename = req.body && req.body.filename ? req.body.filename : null;
    const file = filename ? getExcelFileByName(filename) : getLatestExcelFile();
    const result = file ? generateReportFromFile(file) : { error: 'NO_DATA', message: '暂无原始数据，请先将 Excel 放入 Data 目录' };
    if (result.error) {
      return res.json({ ok: false, error: result.error, message: result.message });
    }
    const reportId = saveReportToReportDir(result.payload);
    res.json({ ok: true, reportId, data: result.payload });
  } catch (err) {
    console.error(err);
    res.status(500).json({ ok: false, error: 'SERVER_ERROR', message: err.message || '生成报告失败' });
  }
});

// 最新报告：优先从 Report 读；若 Report 为空则从 Data 生成并写入 Report 后返回（保证 Data 可驱动首屏）
app.get('/api/latest-report', (req, res) => {
  try {
    let report = getLatestReportFromReportDir();
    if (!report) {
      const result = generateReportFromData();
      if (result.error) {
        return res.json({
          error: result.error,
          message: result.error === 'NO_DATA'
            ? '请先将钉钉导出的 Excel 放入 Data 目录，然后点击「生成报告」'
            : result.message,
          dataDate: null
        });
      }
      saveReportToReportDir(result.payload);
      report = result.payload;
    } else {
      const yoyPeriodLabel = report.yoyPeriodLabel || (report.dataDate ? yoyPeriodLabelFromDataDate(report.dataDate) : null);
      report = {
        dataDate: report.dataDate,
        dataSourceFile: report.dataSourceFile,
        periodLabel: report.periodLabel || null,
        yoyPeriodLabel,
        tableRows: report.tableRows,
        achieveRate: report.achieveRate,
        yoyRate: report.yoyRate,
        marginRate: report.marginRate,
        marginYoy: report.marginYoy,
        channelByBrand: report.channelByBrand,
        channelInsights: report.channelInsights,
        insights: report.insights,
        suggestions: report.suggestions,
        advantageDisadvantage: report.advantageDisadvantage,
        marginCards: report.marginCards
      };
    }
    res.json(report);
  } catch (err) {
    console.error(err);
    res.status(500).json({
      error: 'PARSE_ERROR',
      message: err.message || '数据解析失败',
      dataDate: null
    });
  }
});

// 原始数据列表（Data 目录文件 + 对应报告信息）
app.get('/api/data-files', (req, res) => {
  try {
    const items = getDataFilesWithReportInfo();
    res.json({ items });
  } catch (err) {
    console.error(err);
    res.status(500).json({ items: [] });
  }
});

// 历史记录列表（保留供兼容）
app.get('/api/history', (req, res) => {
  try {
    const items = getReportHistory();
    res.json({ items });
  } catch (err) {
    console.error(err);
    res.status(500).json({ items: [] });
  }
});

// 单次历史报告（用于历史可视化）
app.get('/api/report/:id', (req, res) => {
  try {
    const data = getReportById(req.params.id);
    if (!data) return res.status(404).json({ error: 'NOT_FOUND', message: '未找到该历史报告' });
    res.json(data);
  } catch (err) {
    console.error(err);
    res.status(500).json({ error: 'SERVER_ERROR', message: err.message });
  }
});

// 删除报告：删除 Report 中间文件及 Data 中对应原始数据
app.delete('/api/report/:id', (req, res) => {
  try {
    const result = deleteReportById(req.params.id);
    if (result.error) return res.status(404).json({ ok: false, error: result.error, message: '未找到该历史报告' });
    res.json({ ok: true, message: '报告及对应原始数据已删除' });
  } catch (err) {
    console.error(err);
    res.status(500).json({ ok: false, error: 'SERVER_ERROR', message: err.message });
  }
});

// 删除原始数据文件（及对应报告若有）
app.delete('/api/data-file/:name', (req, res) => {
  try {
    const name = decodeURIComponent(req.params.name || '');
    const result = deleteDataFile(name);
    if (result.error) return res.status(404).json({ ok: false, error: result.error, message: '未找到该文件' });
    res.json({ ok: true, message: '已删除' });
  } catch (err) {
    console.error(err);
    res.status(500).json({ ok: false, error: 'SERVER_ERROR', message: err.message });
  }
});

app.listen(PORT, () => {
  console.log(`本地服务已启动: http://localhost:${PORT}`);
  console.log(`请浏览器打开: http://localhost:${PORT}/index.html`);
});
