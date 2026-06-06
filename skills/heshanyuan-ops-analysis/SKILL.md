---
name: heshanyuan-ops-analysis
description: Use when analyzing the Heshanyuan-style Chinese breakfast and fast-casual chain Excel workbook, restaurant operations data, store KPIs, menu sales, inventory loss, staffing, campaigns, complaints, or generating a Markdown business analysis report from that dataset.
---

# Heshanyuan Ops Analysis

## Overview

Use this skill to analyze the simulated 和善园风格快餐简餐连锁运营数据源 Excel workbook. Treat the workbook as simulated training/demo data, not real Heshanyuan operating data.

## Workflow

1. Locate the workbook. If the user does not provide a path, first look for `data/和善园风格_快餐简餐连锁运营数据源_202512-202605.xlsx` in the current workspace, then `outputs/和善园风格_快餐简餐连锁运营数据源_202512-202605.xlsx`.
2. Read `references/dataset-schema.md` when you need sheet names, field definitions, joins, or KPI formulas.
3. For repeatable analysis, run `scripts/analyze_heshanyuan_ops.py <workbook> --output <report.md>`.
4. Verify the script completed successfully and read the generated Markdown report before summarizing findings.
5. When answering the user, lead with business findings, then mention files produced and any caveats.

## Analysis Modules

Prefer these modules unless the user asks for a narrower analysis:

- **经营总览:** date range, store count, orders, revenue, gross margin, average order value, loss rate, labor cost rate.
- **门店表现:** rank stores by revenue, orders, gross margin, average order value, loss rate, labor efficiency, and labor cost rate.
- **菜品表现:** rank SKUs and categories by quantity, revenue, gross profit, and gross margin.
- **早餐高峰:** compare breakfast performance by store, channel, and SKU.
- **渠道结构:** compare dine-in, delivery, pickup, mini-program, and group-buy orders.
- **会员运营:** compare non-member and member revenue, order share, level mix, and average order value.
- **库存损耗:** identify top loss reasons, responsible process links, high-loss stores, and loss-rate outliers.
- **人效排班:** compare labor hours, labor cost, labor cost rate, and revenue per labor hour.
- **营销活动:** compare campaign-tagged orders with non-campaign orders and list campaign revenue/gross-margin differences.
- **投诉反馈:** summarize complaint type, channel, compensation, satisfaction, and slow handling patterns.

## Output Style

- Use Chinese for business-facing reports unless the user asks otherwise.
- Keep conclusions tied to metrics from the workbook.
- Separate "数据发现" from "经营建议".
- Always state that the dataset is simulated and should not be treated as real Heshanyuan operating data.
- Do not invent external company facts or real-world Heshanyuan performance.

## Script Quick Start

```bash
python3 skills/heshanyuan-ops-analysis/scripts/analyze_heshanyuan_ops.py data/和善园风格_快餐简餐连锁运营数据源_202512-202605.xlsx --output reports/和善园风格_运营分析报告.md
```

If the bundled runtime is available in Codex Desktop, prefer its Python executable because it includes `pandas` and `openpyxl`.
