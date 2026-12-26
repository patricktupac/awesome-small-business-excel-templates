# 2026 SMB Payroll Excel Template: Overtime, Benefits & Net Pay Auto-Calc

> **中文对照 / Chinese Edition**: [2026 中小企业工资核算 Excel 自动计算表：底薪绩效加班五险一金实发](https://excel.aichart.work/compare/payroll-commission-hr-1)  
> **Industry Hub**: [English Directory](https://sheets.aichart.work/industry/payroll-commission-hr/) · [中文行业目录](https://excel.aichart.work/industry/payroll-commission-hr) · **Updated**: `2026-12-26`

## Quick Links & Free Excel Playbooks

- **Full Interactive Comparison & Prompt Matrix (EN)**: https://sheets.aichart.work/compare/payroll-commission-hr-1/
- **Direct Download — English Excel Workbook + SOP (`.zip`)**: https://sheets.aichart.work/files/payroll-commission-hr-1-en-pack.zip
- **中文完整对比 + 夸克网盘 / Excel 业务底表包（30 条指令）**: https://excel.aichart.work/compare/payroll-commission-hr-1

## 1. Workflow Bottleneck & Cost-Saving Verdict

Manual payroll spreadsheets break when overtime rates, leave deductions, social insurance bases and cumulative tax withholding collide, causing costly month-end rework. Meanwhile, full ERP suites priced at thousands per year are overkill for small teams, adding training and maintenance burden without solving the core calculation problem.

**Recommended Stack**: Build a 3-sheet linked workbook: (1) Employee master with base salary, social insurance base, housing fund rate and tax deductions; (2) Attendance & overtime detail logged daily and summarized with SUMIFS; (3) Monthly payroll main sheet pulling standards via VLOOKUP/INDEX-MATCH, wrapped in IFERROR, with ROUND for precision. Core logic: Gross = Base + Performance + Overtime Pay − Leave Deduction; Net = Gross − Employee Benefits − Tax − Other Deductions.

**中文选型结论**：建议用3张联动表建账：①员工档案与薪资标准表（底薪、社保基数、公积金比例、个税专项附加）；②考勤排班与加班扣款明细表（按日记录出勤、加班类型、请假类型，用SUMIFS汇总）；③月度工资核算主表（用VLOOKUP/INDEX-MATCH取标准，IFERROR防错，ROUND控精度，自动算应发、五险一金、个税与实发）。关键公式逻辑：应发=底薪+绩效+加班费-请假扣款；实发=应发-个人五险一金-个税-其他扣款。

## 2. Verified Paid SaaS vs. Free & Open-Source Alternatives

| Tool | Tier | License / Plan | Monthly Cost | Best For | Key Trade-off |
| :--- | :--- | :--- | :--- | :--- | :--- |
| [金蝶精斗云](https://www.jdy.com) | `PaidSaaS` | Cloud Accounting/Inventory Standard, annual subscription | Approx. RMB 200–600/month (RMB 2,400–7,200/year) | SMBs with dedicated accountants needing integrated finance and inventory | Payroll module is standard; weak on custom shift rosters and commissions; steep learning curve for small teams |
| [有赞](https://www.youzan.com) | `PaidSaaS` | Retail/Store Pro, annual subscription | Approx. RMB 300–800/month (RMB 3,600–9,600/year) | Retail and F&B merchants with online stores and member marketing needs | Strong on transactions and marketing; payroll and shift scheduling are not core, requiring Excel post-processing |
| [Microsoft Excel 网页免费版](https://www.microsoft.com/zh-cn/microsoft-365/free-office-online-for-the-web) | `FreeAlternative` | Free online version with Microsoft account | Free | Small teams familiar with Excel formulas needing collaboration and auto-save | Limited advanced functions and macros, weak offline, average performance on large files |
| [WPS 表格](https://www.wps.cn) | `FreeAlternative` | Free personal edition, cloud docs require login | Free | Chinese SMBs needing daily spreadsheets, rich templates and Excel formula compatibility | Free version has ads and some cloud limits; occasional compatibility gaps on complex array formulas |
| [飞书多维表格](https://www.feishu.cn/product/base) | `FreeAlternative` | Free plan supports up to 10 collaborators | Free | Teams needing form-based attendance collection, automation and multi-view management | Formula syntax differs from Excel; complex payroll needs rebuilding and post-export validation |
| [腾讯文档](https://docs.qq.com) | `FreeAlternative` | Free online sheets, login via WeChat/QQ | Free | Teams sharing and collecting attendance and payroll confirmations within WeChat ecosystem | Fewer functions than desktop Excel; limited performance on complex formulas and large data |

## 3. Sample Production Prompt — Overtime & Leave Deduction Auto-Summary (SUMIFS Multi-Criteria)

```text
In the Attendance Detail sheet, column A is Employee ID, B Date, C Overtime Type (Weekday/Restday/Statutory), D Overtime Hours, E Leave Type (Personal/Sick/Annual), F Leave Hours. On the Payroll Main sheet use =SUMIFS(Attendance!D:D,Attendance!A:A,A2,Attendance!C:C,"Weekday")*1.5*HourlyRate for weekday overtime, multiply by 2 for rest days and 3 for statutory holidays; for leave deduction use =SUMIFS(Attendance!F:F,Attendance!A:A,A2,Attendance!E:E,"Personal")*DailyRate/8. Wrap with =IFERROR(...,0) to prevent errors, and compute HourlyRate as =ROUND(BaseSalary/21.75/8,2) for a consistent basis, avoiding division-by-zero and text-number #VALUE! errors.
```

*Get all **30 fill-in-the-blank prompts** and **3 editable Excel business worksheets** in the [free `.zip` pack](https://sheets.aichart.work/files/payroll-commission-hr-1-en-pack.zip) or on [https://excel.aichart.work/compare/payroll-commission-hr-1](https://excel.aichart.work/compare/payroll-commission-hr-1).*
