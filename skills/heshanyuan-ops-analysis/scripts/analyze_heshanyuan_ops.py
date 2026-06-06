#!/usr/bin/env python3
from __future__ import annotations

import argparse
from pathlib import Path
from typing import Iterable

import pandas as pd


REQUIRED_SHEETS = [
    "门店信息",
    "菜品信息",
    "会员数据",
    "营销活动",
    "销售订单",
    "订单明细",
    "门店订货",
    "库存损耗",
    "员工排班",
    "投诉反馈",
    "指标汇总",
]


def money(value: float) -> str:
    return f"{value:,.2f}"


def pct(value: float) -> str:
    return f"{value * 100:.2f}%"


def number(value: float) -> str:
    return f"{value:,.0f}"


def load_workbook(path: Path) -> dict[str, pd.DataFrame]:
    if not path.exists():
        raise FileNotFoundError(f"Workbook not found: {path}")
    sheets = pd.read_excel(path, sheet_name=None)
    missing = [sheet for sheet in REQUIRED_SHEETS if sheet not in sheets]
    if missing:
        raise ValueError(f"Workbook is missing required sheets: {', '.join(missing)}")
    return sheets


def normalize_dates(sheets: dict[str, pd.DataFrame]) -> None:
    for sheet_name, date_column in [
        ("销售订单", "订单日期"),
        ("订单明细", "订单日期"),
        ("门店订货", "日期"),
        ("库存损耗", "日期"),
        ("员工排班", "日期"),
        ("投诉反馈", "日期"),
        ("指标汇总", "日期"),
    ]:
        sheets[sheet_name][date_column] = pd.to_datetime(sheets[sheet_name][date_column])


def md_table(df: pd.DataFrame, columns: Iterable[str] | None = None) -> str:
    if columns is not None:
        df = df[list(columns)]
    if df.empty:
        return "_无数据_"
    return df.to_markdown(index=False)


def add_derived_columns(sheets: dict[str, pd.DataFrame]) -> None:
    orders = sheets["销售订单"]
    lines = sheets["订单明细"]
    summary = sheets["指标汇总"]

    orders["是否会员订单"] = orders["会员编码"].fillna("").astype(str).str.strip() != ""
    orders["是否活动订单"] = orders["活动名称"].fillna("").astype(str).str.strip() != ""
    orders["毛利率"] = orders["毛利金额_元"] / orders["实收金额_元"].replace(0, pd.NA)
    lines["毛利率"] = lines["毛利金额_元"] / lines["实收金额_元"].replace(0, pd.NA)
    summary["日期"] = pd.to_datetime(summary["日期"])


def store_performance(summary: pd.DataFrame) -> pd.DataFrame:
    grouped = (
        summary.groupby(["门店编码", "门店名称", "城市", "店型"], as_index=False)
        .agg(
            营业额_元=("营业额_元", "sum"),
            订单数=("订单数", "sum"),
            毛利金额_元=("毛利金额_元", "sum"),
            损耗金额_元=("损耗金额_元", "sum"),
            总工时=("总工时", "sum"),
            人工成本_元=("人工成本_元", "sum"),
        )
        .sort_values("营业额_元", ascending=False)
    )
    grouped["客单价_元"] = grouped["营业额_元"] / grouped["订单数"].replace(0, pd.NA)
    grouped["毛利率"] = grouped["毛利金额_元"] / grouped["营业额_元"].replace(0, pd.NA)
    grouped["损耗率"] = grouped["损耗金额_元"] / grouped["营业额_元"].replace(0, pd.NA)
    grouped["人效_元每工时"] = grouped["营业额_元"] / grouped["总工时"].replace(0, pd.NA)
    grouped["人工成本率"] = grouped["人工成本_元"] / grouped["营业额_元"].replace(0, pd.NA)
    return grouped


def sku_performance(lines: pd.DataFrame) -> pd.DataFrame:
    grouped = (
        lines.groupby(["SKU编码", "菜品名称", "品类"], as_index=False)
        .agg(
            销售件数=("数量", "sum"),
            营业额_元=("实收金额_元", "sum"),
            毛利金额_元=("毛利金额_元", "sum"),
            订单行数=("明细编码", "count"),
        )
        .sort_values("营业额_元", ascending=False)
    )
    grouped["毛利率"] = grouped["毛利金额_元"] / grouped["营业额_元"].replace(0, pd.NA)
    return grouped


def category_performance(lines: pd.DataFrame) -> pd.DataFrame:
    grouped = (
        lines.groupby("品类", as_index=False)
        .agg(销售件数=("数量", "sum"), 营业额_元=("实收金额_元", "sum"), 毛利金额_元=("毛利金额_元", "sum"))
        .sort_values("营业额_元", ascending=False)
    )
    grouped["毛利率"] = grouped["毛利金额_元"] / grouped["营业额_元"].replace(0, pd.NA)
    return grouped


def daypart_channel(orders: pd.DataFrame) -> pd.DataFrame:
    grouped = (
        orders.groupby(["时段", "渠道"], as_index=False)
        .agg(订单数=("订单编码", "count"), 营业额_元=("实收金额_元", "sum"), 毛利金额_元=("毛利金额_元", "sum"), 优惠金额_元=("优惠金额_元", "sum"))
        .sort_values(["时段", "营业额_元"], ascending=[True, False])
    )
    grouped["客单价_元"] = grouped["营业额_元"] / grouped["订单数"].replace(0, pd.NA)
    grouped["毛利率"] = grouped["毛利金额_元"] / grouped["营业额_元"].replace(0, pd.NA)
    grouped["优惠率"] = grouped["优惠金额_元"] / (grouped["营业额_元"] + grouped["优惠金额_元"]).replace(0, pd.NA)
    return grouped


def member_performance(orders: pd.DataFrame) -> pd.DataFrame:
    grouped = (
        orders.groupby("会员等级", as_index=False)
        .agg(订单数=("订单编码", "count"), 营业额_元=("实收金额_元", "sum"), 毛利金额_元=("毛利金额_元", "sum"))
        .sort_values("营业额_元", ascending=False)
    )
    grouped["客单价_元"] = grouped["营业额_元"] / grouped["订单数"].replace(0, pd.NA)
    grouped["毛利率"] = grouped["毛利金额_元"] / grouped["营业额_元"].replace(0, pd.NA)
    return grouped


def campaign_performance(orders: pd.DataFrame) -> pd.DataFrame:
    grouped = (
        orders.assign(活动分组=orders["活动名称"].where(orders["是否活动订单"], "非活动订单"))
        .groupby("活动分组", as_index=False)
        .agg(订单数=("订单编码", "count"), 营业额_元=("实收金额_元", "sum"), 毛利金额_元=("毛利金额_元", "sum"), 优惠金额_元=("优惠金额_元", "sum"))
        .sort_values("营业额_元", ascending=False)
    )
    grouped["客单价_元"] = grouped["营业额_元"] / grouped["订单数"].replace(0, pd.NA)
    grouped["毛利率"] = grouped["毛利金额_元"] / grouped["营业额_元"].replace(0, pd.NA)
    grouped["优惠率"] = grouped["优惠金额_元"] / (grouped["营业额_元"] + grouped["优惠金额_元"]).replace(0, pd.NA)
    return grouped


def loss_by_reason(losses: pd.DataFrame) -> pd.DataFrame:
    grouped = (
        losses.groupby(["损耗原因", "责任环节"], as_index=False)
        .agg(损耗数量=("损耗数量", "sum"), 损耗金额_元=("损耗金额_元", "sum"), 记录数=("损耗编码", "count"))
        .sort_values("损耗金额_元", ascending=False)
    )
    return grouped


def complaint_summary(complaints: pd.DataFrame) -> pd.DataFrame:
    grouped = (
        complaints.groupby("投诉类型", as_index=False)
        .agg(投诉数=("投诉编码", "count"), 赔付金额_元=("赔付金额_元", "sum"), 平均满意度=("满意度评分", "mean"), 平均处理时长_小时=("处理时长_小时", "mean"))
        .sort_values("投诉数", ascending=False)
    )
    return grouped


def format_metric_columns(df: pd.DataFrame) -> pd.DataFrame:
    formatted = df.copy()
    for column in formatted.columns:
        if column.endswith("_元") or column in ["人效_元每工时", "客单价_元"]:
            formatted[column] = formatted[column].map(lambda value: money(float(value)) if pd.notna(value) else "")
        elif column.endswith("率") or column.endswith("占比"):
            formatted[column] = formatted[column].map(lambda value: pct(float(value)) if pd.notna(value) else "")
        elif column in ["订单数", "销售件数", "损耗数量", "总工时", "记录数", "投诉数", "订单行数"]:
            formatted[column] = formatted[column].map(lambda value: number(float(value)) if pd.notna(value) else "")
        elif column in ["平均满意度", "平均处理时长_小时"]:
            formatted[column] = formatted[column].map(lambda value: f"{float(value):.2f}" if pd.notna(value) else "")
    return formatted


def build_report(sheets: dict[str, pd.DataFrame], workbook_path: Path, top_n: int) -> str:
    orders = sheets["销售订单"]
    lines = sheets["订单明细"]
    losses = sheets["库存损耗"]
    complaints = sheets["投诉反馈"]
    summary = sheets["指标汇总"]

    store_perf = store_performance(summary)
    sku_perf = sku_performance(lines)
    cat_perf = category_performance(lines)
    daypart = daypart_channel(orders)
    member_perf = member_performance(orders)
    campaign_perf = campaign_performance(orders)
    loss_perf = loss_by_reason(losses)
    complaint_perf = complaint_summary(complaints)

    revenue = float(orders["实收金额_元"].sum())
    order_count = int(orders["订单编码"].count())
    gross_profit = float(orders["毛利金额_元"].sum())
    discount = float(orders["优惠金额_元"].sum())
    loss_total = float(losses["损耗金额_元"].sum())
    labor_cost = float(summary["人工成本_元"].sum())
    labor_hours = float(summary["总工时"].sum())
    member_orders = int(orders["是否会员订单"].sum())
    campaign_orders = int(orders["是否活动订单"].sum())
    complaint_count = int(complaints["投诉编码"].count())

    best_store = store_perf.iloc[0]
    worst_margin_store = store_perf.sort_values("毛利率").iloc[0]
    highest_loss_store = store_perf.sort_values("损耗率", ascending=False).iloc[0]
    top_sku = sku_perf.iloc[0]
    top_loss = loss_perf.iloc[0]
    top_complaint = complaint_perf.iloc[0]

    lines_out = [
        "# 和善园风格运营数据分析报告",
        "",
        f"- 数据文件：`{workbook_path}`",
        f"- 分析期间：{orders['订单日期'].min().date()} 至 {orders['订单日期'].max().date()}",
        "- 数据性质：模拟数据，不代表和善园真实经营数据。",
        "",
        "## 经营总览",
        "",
        f"- 覆盖门店：{summary['门店编码'].nunique()} 家",
        f"- 订单数：{number(order_count)} 笔",
        f"- 营业额：{money(revenue)} 元",
        f"- 客单价：{money(revenue / order_count)} 元",
        f"- 毛利率：{pct(gross_profit / revenue)}",
        f"- 优惠率：{pct(discount / (revenue + discount))}",
        f"- 会员订单占比：{pct(member_orders / order_count)}",
        f"- 活动订单占比：{pct(campaign_orders / order_count)}",
        f"- 损耗率：{pct(loss_total / revenue)}",
        f"- 人效：{money(revenue / labor_hours)} 元/工时",
        f"- 人工成本率：{pct(labor_cost / revenue)}",
        f"- 投诉量：{number(complaint_count)} 条",
        "",
        "## 数据发现",
        "",
        f"- 营业额最高门店是 {best_store['门店名称']}，贡献 {money(float(best_store['营业额_元']))} 元。",
        f"- 毛利率最低门店是 {worst_margin_store['门店名称']}，毛利率为 {pct(float(worst_margin_store['毛利率']))}。",
        f"- 损耗率最高门店是 {highest_loss_store['门店名称']}，损耗率为 {pct(float(highest_loss_store['损耗率']))}。",
        f"- 销售额最高 SKU 是 {top_sku['菜品名称']}，营业额为 {money(float(top_sku['营业额_元']))} 元。",
        f"- 最大损耗来源是 {top_loss['损耗原因']} / {top_loss['责任环节']}，损耗金额为 {money(float(top_loss['损耗金额_元']))} 元。",
        f"- 投诉最多类型是 {top_complaint['投诉类型']}，共 {number(float(top_complaint['投诉数']))} 条。",
        "",
        "## 门店表现 Top/Bottom",
        "",
        "### 营业额 Top 门店",
        "",
        md_table(format_metric_columns(store_perf.head(top_n)), ["门店名称", "城市", "店型", "营业额_元", "订单数", "客单价_元", "毛利率", "损耗率", "人效_元每工时", "人工成本率"]),
        "",
        "### 损耗率较高门店",
        "",
        md_table(format_metric_columns(store_perf.sort_values("损耗率", ascending=False).head(top_n)), ["门店名称", "城市", "店型", "营业额_元", "损耗金额_元", "损耗率", "毛利率"]),
        "",
        "## 菜品与品类表现",
        "",
        "### SKU 销售额 Top",
        "",
        md_table(format_metric_columns(sku_perf.head(top_n)), ["菜品名称", "品类", "销售件数", "营业额_元", "毛利金额_元", "毛利率"]),
        "",
        "### 品类贡献",
        "",
        md_table(format_metric_columns(cat_perf), ["品类", "销售件数", "营业额_元", "毛利金额_元", "毛利率"]),
        "",
        "## 时段与渠道",
        "",
        md_table(format_metric_columns(daypart), ["时段", "渠道", "订单数", "营业额_元", "客单价_元", "毛利率", "优惠率"]),
        "",
        "## 会员运营",
        "",
        md_table(format_metric_columns(member_perf), ["会员等级", "订单数", "营业额_元", "客单价_元", "毛利率"]),
        "",
        "## 营销活动",
        "",
        md_table(format_metric_columns(campaign_perf.head(top_n)), ["活动分组", "订单数", "营业额_元", "客单价_元", "毛利率", "优惠率"]),
        "",
        "## 库存损耗",
        "",
        md_table(format_metric_columns(loss_perf.head(top_n)), ["损耗原因", "责任环节", "损耗数量", "损耗金额_元", "记录数"]),
        "",
        "## 投诉反馈",
        "",
        md_table(format_metric_columns(complaint_perf), ["投诉类型", "投诉数", "赔付金额_元", "平均满意度", "平均处理时长_小时"]),
        "",
        "## 经营建议",
        "",
        f"- 对 {highest_loss_store['门店名称']} 做损耗复盘，优先检查 {top_loss['责任环节']} 环节。",
        f"- 对 {worst_margin_store['门店名称']} 拆分渠道和活动订单，确认是否由折扣、外卖渠道或低毛利 SKU 拉低毛利率。",
        f"- 围绕 {top_sku['菜品名称']} 做套餐搭配和早餐加购，同时关注其备货预测，避免畅销品售罄或蒸制过量。",
        f"- 对投诉高发的 {top_complaint['投诉类型']} 建立门店级追踪，结合渠道、处理时长和满意度定位服务短板。",
        "- 用人效和人工成本率共同看排班，不只看单店营业额，避免高营业额门店被过度排班吞掉毛利。",
        "",
    ]
    return "\n".join(lines_out)


def default_output_path(workbook: Path) -> Path:
    return workbook.with_name(f"{workbook.stem}_分析报告.md")


def main() -> int:
    parser = argparse.ArgumentParser(description="Analyze Heshanyuan-style restaurant operations Excel data.")
    parser.add_argument("workbook", type=Path, help="Path to the Excel workbook.")
    parser.add_argument("--output", type=Path, default=None, help="Path for the Markdown report.")
    parser.add_argument("--top-n", type=int, default=10, help="Number of ranked rows to include.")
    args = parser.parse_args()

    sheets = load_workbook(args.workbook)
    normalize_dates(sheets)
    add_derived_columns(sheets)
    report = build_report(sheets, args.workbook, args.top_n)

    output = args.output or default_output_path(args.workbook)
    output.parent.mkdir(parents=True, exist_ok=True)
    output.write_text(report, encoding="utf-8")
    print(f"Report written: {output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
