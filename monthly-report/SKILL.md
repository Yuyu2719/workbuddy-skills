---
name: monthly-report
description: Target / TSC 跨境电商月报的制作与核查。当用户要求制作、填写、核对、检查 Target 或 Tractor Supply (TSC) 月度销售报表（月报），或对账销售额/银行收款/应收未收/FOB/ELC/营销费用/毛利，排查差额（如 5.09、19.45、59.50、100 元）时使用。触发词：月报、月度销售报表、Target月报、TSC月报、应收未收、银行收款对账、营销费用、总营销毛利、月报核查、差额诊断、对账检查。默认只读核查，未经用户明确确认不得修改任何月报源文件。
agent_created: true
---

# Target / TSC 月报制作与核查

## Purpose

制作与核查美国平台 Target 和 Tractor Supply Company (TSC) 的月度销售报表。月报工作簿按月累积，含「销售统计」明细表、「产品销售分析」表及每月一张的月报主表。核心是两条勾稽公式（应收未收滚动、银行收款等式）与 Target / TSC 两套不同口径的费用项。

## 用户工作风格（硬性约束）

- **默认只读**：用户说「检查/核对/看看对不对」时，只读核查、产出报告，**绝不修改任何月报源文件**。用户明确要求修改时才动手，且改前说明将改哪些单元格。
- **先看报告再决定**：发现问题时先给诊断报告（差额来源、根因、建议改法），等用户拍板，不要擅自改数。
- 汇报用中文、简洁、表格化、分点；每个结论要有可核验的数据源和数字。
- 用户是 May（Global Outdoors Group Inc / FASTOUTDOORS），业务口径已稳定，跨月沿用，除非当月有明确变化。

## 文件位置

- 月报根目录：`D:/运营/月报/Target&TSC{X}月月报/`，Target 文件在 `Target/` 子目录，TSC 在 `TSC/` 子目录。
- 历史诊断报告也放在 `D:/运营/月报/` 下。
- 数据源多在 `D:/运营/{X}月美国费用/` 一类费用目录，以及月报目录内的账单文件。
- 若用户未给路径，先询问；不使用用户明确给出之外的目录。

## When to use

- 制作 / 填写某月 Target 或 TSC 月报。
- 核查月报数字是否正确、验证两条公式是否成立。
- 排查月报差额（如 5.09 / 19.45 / 59.50 / 100 元等）。
- 解释月报字段口径（佣金、退款、促销折扣、售后服务费、EDI 费用等）的数据来源。

## 核心工作流

### Step 1 — 确认任务模式

区分「制作/填写」与「只读核查」。核查默认只读；任何写入都必须先说明并获得确认。

### Step 2 — 收集数据源

依据 `references/target-rules.md`、`references/tsc-rules.md` 列出的清单读取当期文件。常见源文件：

| 平台 | 数据源 |
|---|---|
| 通用 | ERP 销售订单（自发货）、店铺后台订单导出、营业收支流水 `business-income-expense-YYYYMM.xlsx`、产品销售分析 sheet |
| Target | `Payouts and Account MM_DD_YYYY *.xlsx`（Transfers sheet）、Shopify `orders_export`、Partner Sales & Tax 报告 |
| TSC | `CashNowInvoiceOffer.xlsx`、`invoice-{number}.pdf`（WebEDI / Cleo Communications）、`aftersales-report-*.xlsx`、`{月}物流费-操作费-售后订单明细表.xlsx` |

### Step 3 — 筛选与登记销售统计

- **筛选口径：发货时间以北京发货时间为准，落在目标月份**（不是下单时间、不是账单时间）。
- ERP 已发货订单与店铺后台订单金额先核对，重复订单要识别并高亮。
- Target 销售统计表列结构见 `references/target-rules.md`；TSC 见 `references/tsc-rules.md`。
- 付款日期 / 付款编号列尽量用 XLOOKUP 从原始账单自动取，避免硬编码（历史 100 元差额即因手工硬编码两行导致）。

### Step 4 — 填写 / 核查月报主表

按 `references/target-rules.md` 和 `references/tsc-rules.md` 的关键单元格映射逐项填写或核对。

### Step 5 — 跑两条验证公式（必做）

1. **应收未收滚动**：`本月应收未收 = 上月应收未收 + 本月销售额 − 本月收款订单金额`
   - 必须验证历史链路（连续多月都成立才算正确），不能只看当月。
2. **银行收款等式**：
   - Target：`银行收款 C10 = 收款订单金额 C11 − 促销折扣 C13 − 佣金 C14 − 账单售后费用 C28`（TARGET 主表 H10 验证格即此式）
   - TSC：`银行收款 C10 = 收款订单金额 C11 − 佣金/罚款`
   - 若差额不为 0，按 `references/common-errors.md` 诊断。

### Step 6 — 费用与毛利

- FOB / ELC 取自「产品销售分析」sheet 的 L 列 / M 列合计（注意 SKU 替代差异，如 B2B3627C → AP3627C）。
- `总营销费用 = SUM(C13:C31)` 各营销项目；`总营销毛利 = 销售额 − 总营销费用 − ELC`（**减 ELC，不是 FOB**）。
- Target 与 TSC 的营销费用项不同，见 references。

### Step 7 — 产出

- 核查任务产出结构化检查报告（逐项列：月报值 / 核对数据 / 差异 / 判断），标注 ✅/⚠️/❌，给出总体判断和需复核项；全程只读。
- 制作/修改任务产出更新后的工作簿，并附上修改单元格清单和验算结果。

## 诊断脚本

`scripts/verify_monthly_report.py` 提供通用的两条公式验算框架。用法：读取月报目标 sheet 的 C5/C7/C10/C11/C12 等关键单元格，输入上月应收未收与费用项，输出公式一/公式二的差额。运行前按当月列位置调整脚本中的单元格映射；WPS 生成的 xlsx 直接解析 XML 更可靠（openpyxl 对 WPS 公式缓存有时读不到值）。

## 技术备注

- 本机控制台 GBK 易乱码，涉及中文的脚本一律 UTF-8 写文件再读；`PYTHONIOENCODING=utf-8`。
- Python：`C:/Users/may/.workbuddy/binaries/python/versions/3.13.12/python.exe`；pandas / openpyxl 已可用。
- 中文路径不要写进 `python -c` 内联命令，改用 UTF-8 脚本文件。
- 复用的历史诊断脚本模板在 `D:/运营/月报/diagnostic_final.py`（若存在），改路径 / sheet 即可。

## 详细参考

- `references/target-rules.md` — Target 月报口径、单元格映射、账单推导规则、已知差错
- `references/tsc-rules.md` — TSC 月报口径、单元格映射、数据源
- `references/common-errors.md` — 常见差错类型与历史差额案例诊断
