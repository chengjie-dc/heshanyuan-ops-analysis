# Heshanyuan Operational Dataset Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Generate a realistic medium-sized Excel workbook that simulates operational data for a Heshanyuan-style Chinese breakfast and fast-casual chain.

**Architecture:** A single Python generator creates deterministic, linked tables and writes them to an Excel workbook. A separate Markdown data dictionary documents sheet and field meanings for analysts.

**Tech Stack:** Python 3, pandas, openpyxl.

---

### Task 1: Create Dataset Generator

**Files:**
- Create: `work/generate_heshanyuan_dataset.py`

- [ ] **Step 1: Define deterministic reference data**

Create store, SKU, member, marketing, raw material, and calendar reference data in the script. Use a fixed random seed so repeated runs produce the same workbook.

- [ ] **Step 2: Generate linked transaction data**

Generate sales orders, order lines, store replenishment, inventory loss, staffing shifts, complaints, and daily KPI summaries. Keep generated tables internally consistent by deriving summaries from base tables.

- [ ] **Step 3: Write Excel and dictionary**

Write the workbook to `outputs/和善园风格_快餐简餐连锁运营数据源_202512-202605.xlsx` and the data dictionary to `outputs/和善园风格_快餐简餐连锁数据字典.md`.

### Task 2: Verify Workbook

**Files:**
- Read: `outputs/和善园风格_快餐简餐连锁运营数据源_202512-202605.xlsx`

- [ ] **Step 1: Load workbook**

Run:

```bash
/Users/chengjie/.cache/codex-runtimes/codex-primary-runtime/dependencies/python/bin/python3 work/generate_heshanyuan_dataset.py
```

Expected: exit 0 and a printed sheet row-count summary.

- [ ] **Step 2: Validate expected sheets and key row counts**

Run:

```bash
/Users/chengjie/.cache/codex-runtimes/codex-primary-runtime/dependencies/python/bin/python3 -c "from openpyxl import load_workbook; wb=load_workbook('outputs/和善园风格_快餐简餐连锁运营数据源_202512-202605.xlsx', read_only=True); print(wb.sheetnames)"
```

Expected: all planned sheets are present.
