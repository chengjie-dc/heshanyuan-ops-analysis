from pathlib import Path

import pandas as pd
from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[1]
WORKBOOK_PATH = ROOT / "data" / "和善园风格_快餐简餐连锁运营数据源_202512-202605.xlsx"
DICTIONARY_PATH = ROOT / "data" / "和善园风格_快餐简餐连锁数据字典.md"

EXPECTED_SHEETS = [
    "数据说明",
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


def main() -> None:
    assert WORKBOOK_PATH.exists(), f"missing workbook: {WORKBOOK_PATH}"
    assert DICTIONARY_PATH.exists(), f"missing dictionary: {DICTIONARY_PATH}"

    workbook = load_workbook(WORKBOOK_PATH, read_only=True)
    assert workbook.sheetnames == EXPECTED_SHEETS, workbook.sheetnames

    row_counts = {
        sheet: workbook[sheet].max_row - 1
        for sheet in EXPECTED_SHEETS
    }

    assert row_counts["门店信息"] == 10
    assert row_counts["菜品信息"] == 25
    assert row_counts["会员数据"] == 2400
    assert row_counts["营销活动"] == 6
    assert 20_000 <= row_counts["销售订单"] <= 30_000
    assert 30_000 <= row_counts["订单明细"] <= 50_000
    assert row_counts["指标汇总"] == 1820

    orders = pd.read_excel(WORKBOOK_PATH, sheet_name="销售订单")
    lines = pd.read_excel(WORKBOOK_PATH, sheet_name="订单明细")
    summary = pd.read_excel(WORKBOOK_PATH, sheet_name="指标汇总")

    assert orders["订单日期"].min() == "2025-12-01"
    assert orders["订单日期"].max() == "2026-05-31"
    assert lines["订单编码"].isin(set(orders["订单编码"])).all()
    assert orders["订单编码"].is_unique
    assert lines["明细编码"].is_unique

    order_sales_total = round(float(orders["实收金额_元"].sum()), 2)
    summary_sales_total = round(float(summary["营业额_元"].sum()), 2)
    assert abs(order_sales_total - summary_sales_total) < 0.05, (
        order_sales_total,
        summary_sales_total,
    )

    order_count_total = int(orders["订单编码"].count())
    summary_order_count_total = int(summary["订单数"].sum())
    assert order_count_total == summary_order_count_total, (
        order_count_total,
        summary_order_count_total,
    )

    print("PASS: workbook validation succeeded")
    print(f"Workbook: {WORKBOOK_PATH}")
    print(f"Dictionary: {DICTIONARY_PATH}")
    for sheet in EXPECTED_SHEETS:
        print(f"{sheet}: {row_counts[sheet]} rows")
    print(f"营业额合计: {order_sales_total}")
    print(f"订单数合计: {order_count_total}")


if __name__ == "__main__":
    main()
