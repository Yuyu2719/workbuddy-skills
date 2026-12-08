# Target 月报口径（稳定，跨月沿用）

## 文件结构

`D:/运营/月报/Target&TSC{X}月月报/Target/Target月报{X}月.xlsx`
- 多个月份 sheet（如 5月/6月/7月）+「产品销售分析」+「销售统计」。
- 月初复制上月文件，新增本月 sheet，保留历史 sheet 供滚动链路引用。

## 销售统计 sheet 列结构

`平台单号 | 订单号 | 发货时间 | 型号 | 数量 | 销售金额 | 销售税 | 消费者姓名 | 消费者电话 | 州 | 账单时间 | 账单编号 | (空) | 折扣`

- 销售金额 = 账单 Unit Price（折扣前单价）。
- 折扣 = 账单 (Unit Price − Line total less discounts)，按订单整体算一次，**不要在每行重复填整单折扣**（9月 59.50 差额的根因之一）。
- 账单编号 = Target payout id（`po_xxx`）；无账单编号即为未收款订单。
- 账单时间 / 账单编号用 XLOOKUP 从 Payouts 账单自动取，避免硬编码。
- 已取消/已退款但平台仍结算的订单容易被 Shopify 导单排除，导致漏单、C11 少算（9月 #2105 漏单 30.00）。补单时注意「发货时间」月份决定差额落在公式一还是公式二。

## 月报主表关键单元格

| 单元格 | 含义 |
|---|---|
| C5 | 本月销售额 = 销售统计中本月发货订单金额合计 |
| C7 | 订单量 |
| C10 | 本月银行收款 |
| C11 | 本月收款订单金额 |
| C12 | 截至本月应收未收 |
| C13 | 促销折扣 |
| C14 | 佣金-销售佣金 |
| C28 | 退款（账单售后费用） |
| C31 | 售后服务费 |
| H10 | 验证格 = C11 − C14 − C13 − C28，应等于 C10 |

营销费用项：促销折扣、广告费、销售佣金、罚扣/其他、退款(账单售后费)、售后服务费(自建仓)、三方仓储费、尾程运费-自发货等；`总营销费用 = SUM(C13:C31)`，`总营销毛利 = C5 − 总营销费用 − ELC`。

## 两条验证公式

1. `C12(本月) = C12(上月) + C5(本月) − C11(本月)`；必须验证连续多月链路成立。
2. `C10 = C11 − C13 − C14 − C28`。

从账单侧（Payouts and Account → Transfers sheet）推导的正确口径：
- Transfers 列：A Transfer ID … G Order Number … J Unit Price, K Quantity, L Line total less discounts, M Referral Fee, N Shipping and Services, Q Payment Amount, R Order ID。
- **佣金 C14 = SALE Referral Fee − SALE Shipping and Services**（运费补贴折进佣金行，勿再单列运费项）。
- **售后费用 C28 = |RETURN Payment| + |RETURN SERVICE FEE + RSF REVERSAL|** —— 分别取绝对值再相加，不是先加总再取绝对值。例：9月 925.60 + 274.18 = 1199.78。
- **C10 银行收款 = 营业收支中当月「Target Plus Part」多笔合计 = SALE Payment 净额**（RETURN 直接扣账户，不进入 GOG 收款）。
- `C11 − C13` 应等于账单 SALE（含 RETURN）的 Line total less discounts 合计；账单净 Payment Amount 合计 = C10。
- Shopify 的 Shipping 字段不能直接对账（Target 抽走分成，如 5.99 → 5.09）。
- 促销折扣口径：以账单中 Shipping 负值 / 折扣为准。7月曾因折扣重复扣减产生 18.48 差额。

## 已知差错案例

- **8月 5.09**：漏记订单 #2085 的一笔 Shipping and Services $5.09（Target 给卖家的运输服务费，加项）。
- **6月 19.45**：两笔 5月订单被 Target 打折，销售统计按原价登记 → C11 多算；需在销售统计改折后金额并连带调整跨月应收。
- **9月 59.50**：漏单 #2105（30.00）+ 订单 #2107 整单折扣在两行重复填（多 29.50）。
- **11月 150.22**：C11 为折前毛额未扣折扣 220.21（多算），另漏记订单 -9383386679（69.99）。补齐后：13480.37 − 220.21 − 1986.11 − 872.81 + 69.99 = 10471.23。
- **佣金近似差异**：Payouts SALE Referral 合计与月报值有小额差（8月 +12.95），可能与重复订单去重口径有关；标 ⚠️ 请用户复核，不要直接改。
- **退款口径**：RETURN payment 与 RETURN + RETURN SERVICE FEE 两个口径差较大，月报值常介于两者之间，需用户确认口径。
