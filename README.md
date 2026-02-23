# 集团鞋品牌经营数据分析报告

本地数据驱动的分析报告站点：从 `Data` 目录读取最新 Excel（含「鞋品牌」Sheet），自动生成达成率、销售额同比、毛利率及毛利率同比、分渠道与优劣势洞察。

## 快速开始

1. **安装依赖**
   ```bash
   npm install
   ```

2. **（可选）生成示例数据**  
   若 `Data` 目录下暂无 Excel，可先生成示例文件便于测试：
   ```bash
   npm run sample
   ```
   会生成 `Data/鞋品牌经营数据-示例.xlsx`。

3. **启动本地服务**
   ```bash
   npm start
   ```

4. **打开报告页**  
   浏览器访问：**http://localhost:3000/index.html**  
   点击「刷新数据」即可根据 `Data` 目录下**修改时间最新**的 Excel 生成报告。

## 数据说明

- 将钉钉导出的 Excel 放入 **`Data`** 目录。
- 文件中须包含名为 **「鞋品牌」** 的 Sheet。
- Sheet 表头需包含可识别的列（部分匹配即可）：
  - 品牌 / 品牌名称
  - 达成率 / 目标达成率
  - 销售额同比 / 同比 / YoY
  - 毛利率、毛利率同比（或上年毛利率）
  - 最终销额 / 销售额、最终均价 / 均价
  - 若有分渠道分析：渠道 / 渠道类型
- 品牌取值需能对应：集团/合计/大盘 → 集团整体；OGR、SKAP、Bata/拔佳、美丽宝/Mirabell/圣伽步。

## 脚本说明

| 命令 | 说明 |
|------|------|
| `npm start` | 启动 HTTP 服务（端口 3000） |
| `npm run dev` | 使用 nodemon 启动，修改代码后自动重启 |
| `npm run sample` | 在 `Data` 下生成示例 Excel |

## 项目结构

- `index.html` — 报告前端页（刷新按钮、表格、图表、毛利率同比、分渠道、优劣势与建议）
- `server.js` — 本地服务与 `/api/latest-report` 接口（扫描 Data、解析 Excel、返回 JSON）
- `Data/` — 存放待分析的 Excel 文件（仅分析修改时间最新的一份）
- `scripts/create-sample-excel.js` — 生成示例「鞋品牌」Excel

详细需求与接口约定见 **PRD-鞋品牌经营数据分析系统.md**。
