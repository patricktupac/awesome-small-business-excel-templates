# 2026 Restaurant Recipe BOM Food Cost & Margin Excel Template

> **中文对照 / Chinese Edition**: [2026 餐饮菜品BOM毛利核算 Excel 自动计算表模板](https://excel.aichart.work/compare/restaurant-food-cost-1)  
> **Industry Hub**: [English Directory](https://sheets.aichart.work/industry/restaurant-food-cost/) · [中文行业目录](https://excel.aichart.work/industry/restaurant-food-cost) · **Updated**: `2026-12-26`

## Quick Links & Free Excel Playbooks

- **Full Interactive Comparison & Prompt Matrix (EN)**: https://sheets.aichart.work/compare/restaurant-food-cost-1/
- **Direct Download — English Excel Workbook + SOP (`.zip`)**: https://sheets.aichart.work/files/restaurant-food-cost-1-en-pack.zip
- **中文完整对比 + 夸克网盘 / Excel 业务底表包（30 条指令）**: https://excel.aichart.work/compare/restaurant-food-cost-1

## 1. Workflow Bottleneck & Cost-Saving Verdict

Manual spreadsheets break the moment a supplier price or recipe portion changes, leaving food cost and margin numbers unreliable. Overpriced ERP suites add complexity staff won't adopt, so month-end stock counts still happen on paper and gross margin stays a guess.

**Recommended Stack**: Build three linked sheets: a BOM recipe sheet (dish, ingredient, qty, waste rate) for standard cost, a purchase price sheet using SUMIFS for latest unit cost, and a sales summary sheet using IFERROR for item and blended gross margin. Protect formulas with data validation and sheet protection so staff can only edit input cells.

**中文选型结论**：用3张联动表建账：①BOM配方表按菜品-原料-用量-损耗率算标准成本；②采购单价表用SUMIFS取最新单价；③销售汇总表用IFERROR算单品毛利率与综合毛利率。关键公式=IFERROR((售价-成本)/售价,0)与=SUMIFS(单价表!单价,单价表!原料,原料名)，配合数据验证与工作表保护防误删。

## 2. Verified Paid SaaS vs. Free & Open-Source Alternatives

| Tool | Tier | License / Plan | Monthly Cost | Best For | Key Trade-off |
| :--- | :--- | :--- | :--- | :--- | :--- |
| [金蝶精斗云](https://www.jdy.com) | `PaidSaaS` | Annual subscription, basic plan from ~RMB 998/year with inventory and accounting modules | From ~RMB 83/month (annual billing) | Multi-store chains with formal purchase-inventory workflows needing integrated accounting | Heavy for single-store QSR; recipe BOM and menu margin require extra setup and staff training |
| [客如云](https://www.keruyun.com) | `PaidSaaS` | Per-store annual subscription, POS + supply chain bundle ~RMB 3,000–6,000/year | ~RMB 250–500/month | QSR outlets wanting POS, ordering, and inventory linked in one system | High annual fee; standard recipe cost and blended margin reports need customization, often underused by small teams |
| [Microsoft Excel 网页免费版](https://www.microsoft.com/zh-cn/microsoft-365/free-office-online-for-the-web) | `FreeAlternative` | Free web version with a Microsoft account | RMB 0 | BOM costing with standard formulas, SUMIFS, data validation, and sheet protection | Limited advanced functions and macros online; offline use requires saving locally |
| [WPS 表格](https://www.wps.cn) | `FreeAlternative` | Free personal edition, compatible with Excel formulas and templates | RMB 0 | Domestic store staff preferring Chinese UI and quick BOM template adoption | Some advanced functions require membership; cloud sync depends on account |
| [飞书多维表格](https://www.feishu.cn/product/base) | `FreeAlternative` | Free plan supports multi-dimensional tables, formulas, and automation | RMB 0 | Multi-store collaboration, real-time purchase price updates, and mobile margin viewing | Formula syntax differs from Excel; complex BOM needs field remapping |
| [Google Sheets](https://workspace.google.com/products/sheets/) | `FreeAlternative` | Free plan with 15GB storage and real-time collaboration | RMB 0 | Cross-region teams needing auto-refreshed purchase prices and margin dashboards | Access stability in China depends on network; minor function differences from Excel |

## 3. Sample Production Prompt — BOM Standard Cost & Item Gross Margin

```text
In the BOM sheet, set columns: A dish, B ingredient, C portion qty (g), D waste rate, E purchase unit price, F standard cost. Use F2 =IFERROR(C2*(1+D2)*E2,0), where E2 =IFERROR(VLOOKUP(B2,PurchasePrice!A:C,3,FALSE),0) pulls the latest unit price. In the sales summary, G2 =IFERROR((Price-StandardCost)/Price,0) computes item gross margin, and H2 =SUMIFS(BOM!F:F,BOM!A:A,A2) rolls up dish standard cost. Add data validation 0–0.3 on column D and >0 on column E, and wrap with IFERROR to avoid divide-by-zero and missing-price errors.
```

*Get all **30 fill-in-the-blank prompts** and **3 editable Excel business worksheets** in the [free `.zip` pack](https://sheets.aichart.work/files/restaurant-food-cost-1-en-pack.zip) or on [https://excel.aichart.work/compare/restaurant-food-cost-1](https://excel.aichart.work/compare/restaurant-food-cost-1).*
