const express = require('express');
const path = require('path');
const fs = require('fs');
const XLSX = require('xlsx');

const app = express();
const PORT = process.env.PORT || 3000;
const DATA_DIR = path.join(__dirname, 'Data');

// 品牌标准名与别名映射（用于识别行）
const BRAND_MAP = {
  '集团整体': ['集团', '集团整体', '合计', '大盘', '整体'],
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

function getLatestExcelFile() {
  if (!fs.existsSync(DATA_DIR)) return null;
  const files = fs.readdirSync(DATA_DIR)
    .filter(f => /\.(xlsx|xls)$/i.test(f))
    .map(f => ({
      name: f,
      path: path.join(DATA_DIR, f),
      mtime: fs.statSync(path.join(DATA_DIR, f)).mtime
    }))
    .sort((a, b) => b.mtime - a.mtime);
  return files[0] || null;
}

function parseSheet(workbook, sheetName) {
  const sheet = workbook.Sheets[sheetName];
  if (!sheet) return null;
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
  if (!rows.length) return null;
  const headerRow = rows[0].map(c => String(c || '').trim());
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
  for (let i = 1; i < rows.length; i++) {
    const row = rows[i];
    const brandRaw = row[brandCol];
    const brand = normalizeBrand(brandRaw);
    if (!brand) continue;

    const achieveRate = colAchieve >= 0 ? parseNumber(row[colAchieve]) : null;
    const yoyRate = colYoy >= 0 ? parseNumber(row[colYoy]) : null;
    const marginRate = colMargin >= 0 ? parseNumber(row[colMargin]) : null;
    let marginYoy = colMarginYoy >= 0 ? parseNumber(row[colMarginYoy]) : null;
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
  if (best && best.yoyRate != null) text += `增长最佳渠道为「${best.channel}」（同比 ${best.yoyRate}%）`;
  if (worst && worst !== best && worst.yoyRate != null) text += `；「${worst.channel}」同比 ${worst.yoyRate}%，需关注。`;
  if (groupYoy != null) text += ` 集团同比 ${groupYoy}%，可对比各渠道与大盘表现。`;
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
      if (r.achieveRate != null && groupAchieve != null && r.achieveRate < 30) text = `达成率仅 ${r.achieveRate}%，目标设定可能偏离实际。建议重新评估市场潜力并科学调整目标基线。`;
      else if (r.marginRate != null && groupMargin != null && r.marginRate > groupMargin) text = `毛利率 ${r.marginRate}% 高于集团，具备溢价能力。应加大营销投入以提升销量与规模。`;
      else if (r.yoyRate != null && group && group.yoyRate != null && r.yoyRate < group.yoyRate) text = `增速 ${r.yoyRate}% 低于集团，需深入分析渠道与产品结构，寻找增长突破点。`;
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
      if (r.marginRate != null && groupMargin != null && r.marginRate > groupMargin) adv.push(`高毛利（${r.marginRate}%）带来强溢价能力`);
      if (r.avgPrice != null && r.avgPrice > 400) adv.push(`均价 ${r.avgPrice} 元处于中高端定位`);
      if (r.yoyRate != null && groupYoy != null && r.yoyRate > groupYoy) adv.push(`销售额同比 ${r.yoyRate}% 高于集团，增长强劲`);
      if (r.achieveRate != null && groupAchieve != null && r.achieveRate >= groupAchieve) adv.push(`达成率 ${r.achieveRate}% 达标或优于集团`);
      if (r.achieveRate != null && groupAchieve != null && r.achieveRate < groupAchieve) dis.push(`达成率 ${r.achieveRate}% 低于集团`);
      if (r.yoyRate != null && groupYoy != null && r.yoyRate < groupYoy) dis.push(`增速 ${r.yoyRate}% 落后于大盘`);
      if (r.marginRate != null && groupMargin != null && r.marginRate < groupMargin) dis.push(`毛利率 ${r.marginRate}% 低于集团，盈利承压`);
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

// 静态资源
app.use(express.json());
app.use(express.static(__dirname));

app.get('/api/latest-report', (req, res) => {
  try {
    const latest = getLatestExcelFile();
    if (!latest) {
      return res.json({ error: 'NO_DATA', message: '暂无数据', dataDate: null });
    }

    const workbook = XLSX.readFile(latest.path, { type: 'file', cellDates: true });
    const sheetName = workbook.SheetNames.find(n => n.includes('鞋品牌')) || workbook.SheetNames[0];
    if (!sheetName) {
      return res.json({ error: 'NO_SHEET', message: '未找到「鞋品牌」表，请检查数据文件', dataDate: null });
    }

    const parsed = parseSheet(workbook, sheetName);
    if (!parsed || !parsed.data.length) {
      return res.json({ error: 'PARSE_ERROR', message: '无法解析「鞋品牌」表数据，请检查列名是否包含品牌、达成率、同比、毛利率等', dataDate: null });
    }

    const byBrand = aggregateByBrand(parsed);
    const tableRows = buildTableRows(byBrand);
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

    const dataDate = latest.mtime.toISOString().slice(0, 10);

    res.json({
      dataDate,
      tableRows,
      achieveRate: tableRows.reduce((o, r) => { o[r.name] = r.achieveRate; return o; }, {}),
      yoyRate: tableRows.reduce((o, r) => { o[r.name] = r.yoyRate; return o; }, {}),
      marginRate: tableRows.reduce((o, r) => { o[r.name] = r.marginRate; return o; }, {}),
      marginYoy: tableRows.reduce((o, r) => { o[r.name] = r.marginYoy; return o; }, {}),
      channelByBrand,
      channelInsights,
      insights: { achieveText, yoyText },
      suggestions,
      advantageDisadvantage,
      marginCards
    });
  } catch (err) {
    console.error(err);
    res.status(500).json({
      error: 'PARSE_ERROR',
      message: err.message || '数据文件解析失败，请检查文件是否完整',
      dataDate: null
    });
  }
});

app.listen(PORT, () => {
  console.log(`本地服务已启动: http://localhost:${PORT}`);
  console.log(`请浏览器打开: http://localhost:${PORT}/index.html`);
});
