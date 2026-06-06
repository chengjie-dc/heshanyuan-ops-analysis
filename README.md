# 和善园风格餐饮运营数据源与分析 Skill

这个仓库包含一份模拟的和善园风格中式包点/早餐/简餐连锁运营数据源，以及用于分析该数据源的 Codex skill 和 Python 脚本。

数据为模拟生成，不代表和善园真实经营数据。

## 内容

- `data/和善园风格_快餐简餐连锁运营数据源_202512-202605.xlsx`：样例 Excel 数据源。
- `data/和善园风格_快餐简餐连锁数据字典.md`：Sheet 和字段说明。
- `skills/heshanyuan-ops-analysis/`：Codex skill，可用于门店经营、菜品、库存损耗、投诉反馈等分析。
- `scripts/generate_heshanyuan_dataset.py`：重新生成样例数据。
- `scripts/validate_heshanyuan_dataset.py`：校验样例数据。
- `scripts/test_dataset_scale.py`：校验订单明细规模是否符合中型 Excel 数据集。
- `reports/`：样例分析报告。

## 快速开始

安装依赖：

```bash
python3 -m pip install -r requirements.txt
```

校验数据源：

```bash
python3 scripts/validate_heshanyuan_dataset.py
```

生成运营分析报告：

```bash
python3 skills/heshanyuan-ops-analysis/scripts/analyze_heshanyuan_ops.py \
  data/和善园风格_快餐简餐连锁运营数据源_202512-202605.xlsx \
  --output reports/和善园风格_运营分析报告.md
```

重新生成样例数据：

```bash
python3 scripts/generate_heshanyuan_dataset.py
```

## 使用 Codex Skill

将 `skills/heshanyuan-ops-analysis` 复制到你的 Codex skills 目录后，可在对话中使用：

```text
$heshanyuan-ops-analysis 分析库存损耗和投诉反馈，找出主要责任环节。
```

也可以指定数据源路径：

```text
$heshanyuan-ops-analysis 分析 data/和善园风格_快餐简餐连锁运营数据源_202512-202605.xlsx
```

## 数据口径

- 时间范围：2025-12-01 至 2026-05-31
- 门店规模：10 家模拟门店
- 业务形态：包子、烧麦、粥饮、豆浆、早餐套餐、简餐、速冻零售
- 渠道：堂食、外卖、自提、小程序、团购
- 核心分析：门店经营、菜品销售、会员复购、库存损耗、人效、营销活动、投诉反馈

## 注意

这份数据源用于数据分析演示、BI 练习、自动化流程测试和 skill 演示。不要将其中任何指标解释为真实企业经营表现。
