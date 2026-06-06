# 和善园风格运营数据源 Schema

This reference describes the simulated workbook used by `heshanyuan-ops-analysis`. Data is synthetic and must not be represented as real Heshanyuan operating data.

## Workbook

Default expected file:

`data/和善园风格_快餐简餐连锁运营数据源_202512-202605.xlsx`

Default period:

`2025-12-01` to `2026-05-31`

## Sheets

| Sheet | Grain | Key Fields |
|---|---|---|
| 数据说明 | workbook-level metadata | 项目, 说明 |
| 门店信息 | one row per store | 门店编码, 门店名称, 城市, 商圈, 店型, 经营模式, 面积_平方米, 座位数, 开业日期, 店长, 月租金_元, 日营业目标_元, 客流系数 |
| 菜品信息 | one row per SKU | SKU编码, 品类, 菜品名称, 规格, 标准售价_元, 标准成本_元, 是否套餐, 是否主推, 保质期_小时, 业务标签 |
| 会员数据 | one row per member | 会员编码, 注册门店编码, 注册门店名称, 注册日期, 会员等级, 偏好品类, 累计消费_元, 最近消费日期, 是否储值会员 |
| 营销活动 | one row per campaign | 活动编码, 活动名称, 活动类型, 适用渠道, 适用门店编码, 开始日期, 结束日期, 规则说明, 预估订单提升率 |
| 销售订单 | one row per order | 订单编码, 订单日期, 订单时间, 门店编码, 门店名称, 城市, 店型, 渠道, 时段, 会员编码, 会员等级, 活动名称, 订单原价_元, 优惠金额_元, 实收金额_元, 成本金额_元, 毛利金额_元, 支付方式, 就餐方式 |
| 订单明细 | one row per order-SKU line | 明细编码, 订单编码, 订单日期, 门店编码, 门店名称, 渠道, 时段, SKU编码, 菜品名称, 品类, 数量, 单价_元, 原价金额_元, 折扣金额_元, 实收金额_元, 成本金额_元, 毛利金额_元 |
| 门店订货 | one row per store-date-material | 日期, 门店编码, 门店名称, 原料编码, 原料名称, 计划订货量, 实际到货量, 单位, 到货差异量, 预估采购金额_元, 供应状态 |
| 库存损耗 | one row per loss record | 损耗编码, 日期, 门店编码, 门店名称, SKU编码, 菜品名称, 品类, 损耗类型, 损耗数量, 损耗金额_元, 损耗原因, 责任环节 |
| 员工排班 | one row per store-date-role-shift | 排班编码, 日期, 门店编码, 门店名称, 岗位, 班次, 班次时间, 人数, 工时, 时薪_元, 人工成本_元 |
| 投诉反馈 | one row per complaint | 投诉编码, 日期, 门店编码, 门店名称, 渠道, 投诉类型, 关联订单编码, 处理状态, 赔付金额_元, 满意度评分, 处理时长_小时 |
| 指标汇总 | one row per store-date | 日期, 门店编码, 门店名称, 城市, 店型, 订单数, 销售件数, 营业额_元, 订单原价_元, 优惠金额_元, 优惠率, 成本金额_元, 毛利金额_元, 毛利率, 会员订单数, 会员订单占比, 损耗数量, 损耗金额_元, 损耗率, 总工时, 人工成本_元, 人工成本率, 人效_元每工时, 客单价_元 |

## Joins

- `销售订单.订单编码` joins `订单明细.订单编码`.
- `销售订单.门店编码`, `订单明细.门店编码`, `库存损耗.门店编码`, `员工排班.门店编码`, `投诉反馈.门店编码`, and `指标汇总.门店编码` join `门店信息.门店编码`.
- `订单明细.SKU编码` and `库存损耗.SKU编码` join `菜品信息.SKU编码`.
- `销售订单.会员编码` joins `会员数据.会员编码` when non-empty.
- `投诉反馈.关联订单编码` joins `销售订单.订单编码`.

## KPI Formulas

- 营业额 = `销售订单.实收金额_元` sum.
- 订单数 = distinct/count `销售订单.订单编码`.
- 销售件数 = `订单明细.数量` sum.
- 客单价 = 营业额 / 订单数.
- 成本金额 = `销售订单.成本金额_元` or `订单明细.成本金额_元` sum.
- 毛利金额 = 实收金额 - 成本金额.
- 毛利率 = 毛利金额 / 营业额.
- 优惠率 = 优惠金额 / 订单原价.
- 会员订单占比 = 会员订单数 / 订单数.
- 损耗率 = 损耗金额 / 营业额.
- 人效 = 营业额 / 总工时.
- 人工成本率 = 人工成本 / 营业额.

## Business Notes

- Breakfast is the dominant daypart; use `时段 = 早餐` for peak analysis.
- Delivery and group-buy channels usually carry higher discounts.
- Campaign-tagged orders can have higher order volume but lower margin.
- Loss analysis should inspect both `损耗原因` and `责任环节`.
- Staffing analysis should use `指标汇总` for daily store-level KPIs and `员工排班` for role/shift detail.
