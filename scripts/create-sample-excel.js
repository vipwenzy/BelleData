const XLSX = require('xlsx');
const path = require('path');
const fs = require('fs');

const DATA_DIR = path.join(__dirname, '..', 'Data');
if (!fs.existsSync(DATA_DIR)) fs.mkdirSync(DATA_DIR, { recursive: true });

const data = [
  ['品牌', '达成率', '销售额同比', '毛利率', '毛利率同比', '最终销额', '最终均价'],
  ['集团整体', 93.92, 19.63, 55.39, 1.2, 23291.1, 333.86],
  ['OGR', 61.81, 10.06, 62.57, 2.1, 873.3, 698.33],
  ['Bata', 81.55, 18.97, 49.28, -0.5, 760.9, 326.23],
  ['SKAP', 53.24, 5.24, 47.78, -1.2, 171.4, 495.42],
  ['美丽宝', 29.66, 79.45, 67.02, 3.5, 30.5, 614.27]
];

const ws = XLSX.utils.aoa_to_sheet(data);
const wb = XLSX.utils.book_new();
XLSX.utils.book_append_sheet(wb, ws, '鞋品牌');
XLSX.writeFile(wb, path.join(DATA_DIR, '鞋品牌经营数据-示例.xlsx'));
console.log('已生成示例文件: Data/鞋品牌经营数据-示例.xlsx');
console.log('可将钉钉导出的 Excel 放入 Data 目录并点击报告页「刷新」使用真实数据。');
