from __future__ import annotations

import math
import random
from collections import defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path

import pandas as pd
import numpy as np
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


SEED = 20260606
random.seed(SEED)
np.random.seed(SEED)

ROOT = Path(__file__).resolve().parents[1]
OUTPUT_DIR = ROOT / "data"
WORKBOOK_PATH = OUTPUT_DIR / "和善园风格_快餐简餐连锁运营数据源_202512-202605.xlsx"
DICTIONARY_PATH = OUTPUT_DIR / "和善园风格_快餐简餐连锁数据字典.md"

START_DATE = date(2025, 12, 1)
END_DATE = date(2026, 5, 31)


def daterange(start: date, end: date) -> list[date]:
    days = []
    current = start
    while current <= end:
        days.append(current)
        current += timedelta(days=1)
    return days


DATES = daterange(START_DATE, END_DATE)


def weighted_choice(items: list[tuple[str, float]]) -> str:
    total = sum(weight for _, weight in items)
    point = random.uniform(0, total)
    running = 0.0
    for item, weight in items:
        running += weight
        if running >= point:
            return item
    return items[-1][0]


def money(value: float) -> float:
    return round(value + 1e-9, 2)


def clamp(value: float, lower: float, upper: float) -> float:
    return max(lower, min(upper, value))


def make_stores() -> pd.DataFrame:
    stores = [
        ("HSY001", "南京新街口店", "南京", "新街口", "商圈店", "直营", 86, 24, "2020-06-18", "周明", 52000, 18500, 1.18),
        ("HSY002", "南京夫子庙店", "南京", "夫子庙", "旅游店", "直营", 72, 20, "2021-03-08", "吴倩", 43000, 15500, 1.05),
        ("HSY003", "南京软件谷店", "南京", "软件谷", "办公店", "直营", 64, 18, "2022-09-12", "陈昊", 36000, 13200, 0.96),
        ("HSY004", "上海张江店", "上海", "张江", "办公店", "直营", 78, 22, "2023-02-16", "李洁", 69000, 20500, 1.26),
        ("HSY005", "上海虹桥枢纽店", "上海", "虹桥", "交通店", "加盟", 58, 12, "2023-10-28", "沈涛", 76000, 21800, 1.32),
        ("HSY006", "苏州园区店", "苏州", "工业园区", "办公店", "直营", 68, 18, "2021-11-05", "赵琳", 39000, 14200, 1.00),
        ("HSY007", "苏州观前街店", "苏州", "观前街", "商圈店", "加盟", 62, 16, "2022-05-20", "高远", 41000, 14800, 0.98),
        ("HSY008", "无锡梁溪店", "无锡", "梁溪", "社区店", "直营", 70, 20, "2020-12-10", "秦雨", 31000, 11800, 0.88),
        ("HSY009", "杭州滨江店", "杭州", "滨江", "办公店", "直营", 74, 20, "2024-01-19", "马宁", 47000, 16600, 1.10),
        ("HSY010", "杭州武林店", "杭州", "武林", "商圈店", "加盟", 66, 18, "2023-07-03", "孙悦", 53000, 17200, 1.08),
    ]
    columns = [
        "门店编码",
        "门店名称",
        "城市",
        "商圈",
        "店型",
        "经营模式",
        "面积_平方米",
        "座位数",
        "开业日期",
        "店长",
        "月租金_元",
        "日营业目标_元",
        "客流系数",
    ]
    return pd.DataFrame(stores, columns=columns)


def make_menu() -> pd.DataFrame:
    rows = [
        ("SKU001", "包子", "鲜肉大包", "1只", 4.5, 1.45, "否", "是", 6, "早餐主食"),
        ("SKU002", "包子", "梅干菜肉包", "1只", 4.8, 1.55, "否", "是", 6, "早餐主食"),
        ("SKU003", "包子", "香菇青菜包", "1只", 3.8, 1.15, "否", "否", 6, "早餐主食"),
        ("SKU004", "包子", "三丁包", "1只", 5.2, 1.75, "否", "是", 6, "早餐主食"),
        ("SKU005", "包子", "豆沙包", "1只", 3.5, 1.05, "否", "否", 6, "早餐主食"),
        ("SKU006", "包子", "小笼汤包", "6只", 12.8, 4.30, "否", "是", 4, "热加工"),
        ("SKU007", "烧麦", "糯米烧麦", "2只", 6.8, 2.10, "否", "是", 5, "早餐主食"),
        ("SKU008", "馒头", "刀切馒头", "2只", 3.0, 0.85, "否", "否", 8, "早餐主食"),
        ("SKU009", "粥饮", "皮蛋瘦肉粥", "1碗", 8.8, 2.90, "否", "是", 4, "现制粥饮"),
        ("SKU010", "粥饮", "南瓜小米粥", "1碗", 6.8, 1.95, "否", "否", 4, "现制粥饮"),
        ("SKU011", "豆浆", "原味豆浆", "1杯", 4.0, 1.05, "否", "是", 3, "现制饮品"),
        ("SKU012", "豆浆", "黑豆豆浆", "1杯", 5.0, 1.35, "否", "否", 3, "现制饮品"),
        ("SKU013", "糕点", "葱油花卷", "1只", 3.8, 1.10, "否", "否", 6, "早餐主食"),
        ("SKU014", "糕点", "红糖发糕", "1块", 4.2, 1.25, "否", "否", 8, "早餐主食"),
        ("SKU015", "套餐", "经典早餐套餐A", "鲜肉包+豆浆+鸡蛋", 10.9, 3.80, "是", "是", 4, "套餐"),
        ("SKU016", "套餐", "轻食早餐套餐B", "青菜包+小米粥", 9.9, 3.10, "是", "是", 4, "套餐"),
        ("SKU017", "套餐", "办公午间套餐", "三丁包+瘦肉粥+小菜", 18.8, 6.40, "是", "是", 4, "套餐"),
        ("SKU018", "简餐", "鸡汁拌面", "1份", 16.8, 5.80, "否", "是", 4, "午餐"),
        ("SKU019", "简餐", "雪菜肉丝面", "1份", 15.8, 5.20, "否", "否", 4, "午餐"),
        ("SKU020", "简餐", "卤肉饭", "1份", 19.8, 7.10, "否", "否", 4, "午餐"),
        ("SKU021", "小食", "茶叶蛋", "1只", 2.5, 0.80, "否", "是", 12, "加购"),
        ("SKU022", "小食", "海带小菜", "1份", 4.5, 1.35, "否", "否", 8, "加购"),
        ("SKU023", "速冻零售", "速冻鲜肉包", "12只/袋", 28.8, 13.80, "否", "是", 240, "零售"),
        ("SKU024", "速冻零售", "速冻水饺", "500g/袋", 32.8, 15.60, "否", "否", 240, "零售"),
        ("SKU025", "速冻零售", "速冻烧麦", "10只/袋", 26.8, 12.50, "否", "否", 240, "零售"),
    ]
    columns = [
        "SKU编码",
        "品类",
        "菜品名称",
        "规格",
        "标准售价_元",
        "标准成本_元",
        "是否套餐",
        "是否主推",
        "保质期_小时",
        "业务标签",
    ]
    return pd.DataFrame(rows, columns=columns)


def make_members(stores: pd.DataFrame) -> pd.DataFrame:
    levels = [("普通会员", 0.62), ("银卡会员", 0.24), ("金卡会员", 0.11), ("企业团餐会员", 0.03)]
    preferences = ["包子", "套餐", "粥饮", "简餐", "豆浆", "速冻零售"]
    rows = []
    for index in range(1, 2401):
        store = stores.sample(n=1, weights=stores["客流系数"]).iloc[0]
        registered = START_DATE - timedelta(days=random.randint(1, 540))
        level = weighted_choice(levels)
        spend_multiplier = {"普通会员": 1.0, "银卡会员": 2.0, "金卡会员": 3.6, "企业团餐会员": 5.0}[level]
        cumulative_spend = money(random.uniform(40, 460) * spend_multiplier)
        last_visit = START_DATE + timedelta(days=random.randint(0, len(DATES) - 1))
        rows.append(
            {
                "会员编码": f"MB{index:05d}",
                "注册门店编码": store["门店编码"],
                "注册门店名称": store["门店名称"],
                "注册日期": registered.isoformat(),
                "会员等级": level,
                "偏好品类": random.choice(preferences),
                "累计消费_元": cumulative_spend,
                "最近消费日期": last_visit.isoformat(),
                "是否储值会员": "是" if random.random() < 0.28 else "否",
            }
        )
    return pd.DataFrame(rows)


def make_campaigns(stores: pd.DataFrame) -> pd.DataFrame:
    all_store_codes = ",".join(stores["门店编码"].tolist())
    campaigns = [
        ("ACT001", "暖冬早餐套餐立减", "套餐立减", "堂食,自提,小程序", all_store_codes, "2025-12-05", "2025-12-21", "早餐套餐立减1.5元", 0.05),
        ("ACT002", "新年会员日", "会员折扣", "堂食,小程序", all_store_codes, "2026-01-01", "2026-01-07", "会员订单95折", 0.06),
        ("ACT003", "办公区午间简餐满减", "满减", "外卖,小程序", "HSY003,HSY004,HSY006,HSY009", "2026-02-18", "2026-03-10", "满25减4", 0.08),
        ("ACT004", "春季新品试吃", "新品推广", "堂食,自提", "HSY001,HSY002,HSY007,HSY010", "2026-03-18", "2026-03-31", "主推 SKU 加权曝光", 0.04),
        ("ACT005", "五一早餐加购节", "第二件优惠", "堂食,自提,小程序", all_store_codes, "2026-04-25", "2026-05-05", "豆浆小食第二件半价", 0.09),
        ("ACT006", "速冻零售家庭装促销", "零售促销", "小程序,团购", all_store_codes, "2026-05-10", "2026-05-26", "速冻品满60减8", 0.07),
    ]
    columns = [
        "活动编码",
        "活动名称",
        "活动类型",
        "适用渠道",
        "适用门店编码",
        "开始日期",
        "结束日期",
        "规则说明",
        "预估订单提升率",
    ]
    return pd.DataFrame(campaigns, columns=columns)


def active_campaign_factor(campaigns: pd.DataFrame, order_date: date, store_code: str, channel: str) -> tuple[float, str]:
    factor = 1.0
    active_names = []
    for campaign in campaigns.to_dict("records"):
        start = datetime.strptime(campaign["开始日期"], "%Y-%m-%d").date()
        end = datetime.strptime(campaign["结束日期"], "%Y-%m-%d").date()
        store_codes = campaign["适用门店编码"].split(",")
        channels = campaign["适用渠道"].split(",")
        if start <= order_date <= end and store_code in store_codes and channel in channels:
            factor += float(campaign["预估订单提升率"])
            active_names.append(campaign["活动名称"])
    return factor, ",".join(active_names)


def order_count_for_day(store: dict, current_date: date) -> int:
    weekday = current_date.weekday()
    month_factor = {
        12: 1.05,
        1: 1.02,
        2: 0.88,
        3: 1.00,
        4: 1.06,
        5: 1.10,
    }[current_date.month]
    weekend_factor = 1.12 if weekday >= 5 else 1.0
    if store["店型"] in ["办公店", "交通店"] and weekday < 5:
        weekday_factor = 1.10
    elif store["店型"] in ["社区店"] and weekday >= 5:
        weekday_factor = 1.10
    else:
        weekday_factor = 1.0
    # This is an analysis sample, not full POS volume. Scale daily targets down
    # to keep the workbook responsive while preserving store-to-store patterns.
    base_orders = store["日营业目标_元"] / 1500
    noise = random.gauss(1.0, 0.11)
    return max(8, int(base_orders * store["客流系数"] * month_factor * weekend_factor * weekday_factor * noise))


def pick_time_slot(store_type: str) -> str:
    if store_type == "交通店":
        weights = [("早餐", 0.62), ("午餐", 0.22), ("下午", 0.08), ("晚间", 0.08)]
    elif store_type == "办公店":
        weights = [("早餐", 0.56), ("午餐", 0.30), ("下午", 0.07), ("晚间", 0.07)]
    elif store_type == "社区店":
        weights = [("早餐", 0.50), ("午餐", 0.25), ("下午", 0.12), ("晚间", 0.13)]
    else:
        weights = [("早餐", 0.52), ("午餐", 0.26), ("下午", 0.10), ("晚间", 0.12)]
    return weighted_choice(weights)


def pick_hour(time_slot: str) -> int:
    ranges = {
        "早餐": list(range(6, 10)),
        "午餐": list(range(10, 14)),
        "下午": list(range(14, 17)),
        "晚间": list(range(17, 21)),
    }
    return random.choice(ranges[time_slot])


def pick_channel(time_slot: str, store_type: str) -> str:
    if store_type == "交通店":
        weights = [("堂食", 0.46), ("自提", 0.22), ("小程序", 0.16), ("外卖", 0.12), ("团购", 0.04)]
    elif time_slot == "早餐":
        weights = [("堂食", 0.42), ("自提", 0.22), ("小程序", 0.18), ("外卖", 0.15), ("团购", 0.03)]
    elif time_slot == "午餐":
        weights = [("堂食", 0.30), ("自提", 0.14), ("小程序", 0.18), ("外卖", 0.32), ("团购", 0.06)]
    else:
        weights = [("堂食", 0.28), ("自提", 0.16), ("小程序", 0.22), ("外卖", 0.28), ("团购", 0.06)]
    return weighted_choice(weights)


def payment_for_channel(channel: str) -> str:
    if channel == "外卖":
        return weighted_choice([("美团支付", 0.52), ("饿了么支付", 0.36), ("微信支付", 0.12)])
    if channel == "团购":
        return weighted_choice([("团购核销", 0.70), ("微信支付", 0.20), ("支付宝", 0.10)])
    return weighted_choice([("微信支付", 0.48), ("支付宝", 0.30), ("会员储值", 0.16), ("现金", 0.03), ("银行卡", 0.03)])


def applicable_skus(menu: pd.DataFrame, time_slot: str, channel: str) -> pd.DataFrame:
    if time_slot == "早餐":
        categories = ["包子", "烧麦", "馒头", "粥饮", "豆浆", "糕点", "套餐", "小食", "速冻零售"]
    elif time_slot == "午餐":
        categories = ["包子", "粥饮", "豆浆", "套餐", "简餐", "小食", "速冻零售"]
    else:
        categories = ["包子", "粥饮", "豆浆", "糕点", "简餐", "小食", "速冻零售"]
    if channel == "团购":
        categories = ["套餐", "速冻零售", "简餐", "包子"]
    return menu[menu["品类"].isin(categories)].copy()


def sku_weight(row: pd.Series, time_slot: str, channel: str, active_campaigns: str) -> float:
    weight = 1.0
    if row["是否主推"] == "是":
        weight *= 1.45
    if row["是否套餐"] == "是":
        weight *= 1.5 if time_slot in ["早餐", "午餐"] else 0.75
    if row["品类"] in ["包子", "豆浆", "粥饮"] and time_slot == "早餐":
        weight *= 1.7
    if row["品类"] == "简餐" and time_slot == "午餐":
        weight *= 2.0
    if row["品类"] == "速冻零售":
        weight *= 0.28
        if channel in ["小程序", "团购"]:
            weight *= 2.4
    if "速冻零售" in active_campaigns and row["品类"] == "速冻零售":
        weight *= 2.0
    if "早餐" in active_campaigns and row["品类"] in ["套餐", "豆浆", "小食"]:
        weight *= 1.35
    return weight


def build_order_lines(menu: pd.DataFrame, time_slot: str, channel: str, active_campaigns: str) -> list[dict]:
    pool = applicable_skus(menu, time_slot, channel)
    weights = [sku_weight(row, time_slot, channel, active_campaigns) for _, row in pool.iterrows()]
    item_count = random.choices([1, 2, 3, 4], weights=[0.42, 0.36, 0.17, 0.05], k=1)[0]
    chosen_indices = random.choices(list(pool.index), weights=weights, k=item_count)
    quantities = defaultdict(int)
    for idx in chosen_indices:
        row = pool.loc[idx]
        base_qty = 1
        if row["品类"] in ["包子", "馒头", "小食"] and random.random() < 0.20:
            base_qty += 1
        if row["品类"] == "速冻零售" and random.random() < 0.10:
            base_qty += 1
        quantities[idx] += base_qty

    lines = []
    for idx, qty in quantities.items():
        row = pool.loc[idx]
        lines.append(
            {
                "SKU编码": row["SKU编码"],
                "菜品名称": row["菜品名称"],
                "品类": row["品类"],
                "数量": qty,
                "单价_元": float(row["标准售价_元"]),
                "单位成本_元": float(row["标准成本_元"]),
            }
        )
    return lines


def discount_rate(channel: str, member_level: str | None, active_campaigns: str) -> float:
    base = {
        "堂食": random.uniform(0.00, 0.03),
        "自提": random.uniform(0.01, 0.05),
        "小程序": random.uniform(0.02, 0.08),
        "外卖": random.uniform(0.05, 0.14),
        "团购": random.uniform(0.10, 0.20),
    }[channel]
    if member_level in ["银卡会员", "金卡会员", "企业团餐会员"]:
        base += {"银卡会员": 0.02, "金卡会员": 0.04, "企业团餐会员": 0.05}[member_level]
    if active_campaigns:
        base += random.uniform(0.02, 0.06)
    return clamp(base, 0.0, 0.28)


def make_sales(stores: pd.DataFrame, menu: pd.DataFrame, members: pd.DataFrame, campaigns: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    orders = []
    order_lines = []
    member_records = members.to_dict("records")
    members_by_store = defaultdict(list)
    for member in member_records:
        members_by_store[member["注册门店编码"]].append(member)

    order_index = 1
    line_index = 1
    city_price_factor = {"南京": 1.00, "上海": 1.08, "苏州": 1.02, "无锡": 0.96, "杭州": 1.05}
    for current_date in DATES:
        for store in stores.to_dict("records"):
            daily_orders = order_count_for_day(store, current_date)
            for _ in range(daily_orders):
                time_slot = pick_time_slot(store["店型"])
                channel = pick_channel(time_slot, store["店型"])
                campaign_factor, campaign_names = active_campaign_factor(campaigns, current_date, store["门店编码"], channel)
                if campaign_factor > 1.0 and random.random() < (campaign_factor - 1.0):
                    extra_line_bias = True
                else:
                    extra_line_bias = False

                hour = pick_hour(time_slot)
                minute = random.randint(0, 59)
                second = random.randint(0, 59)
                order_time = datetime(current_date.year, current_date.month, current_date.day, hour, minute, second)

                use_member = random.random() < {"堂食": 0.38, "自提": 0.46, "小程序": 0.68, "外卖": 0.32, "团购": 0.25}[channel]
                member = random.choice(members_by_store[store["门店编码"]] or member_records) if use_member else None
                member_level = member["会员等级"] if member else None
                member_code = member["会员编码"] if member else ""

                lines = build_order_lines(menu, time_slot, channel, campaign_names)
                if extra_line_bias and random.random() < 0.35:
                    lines.extend(build_order_lines(menu, time_slot, channel, campaign_names)[:1])

                city_factor = city_price_factor[store["城市"]]
                original_amount = money(sum(line["数量"] * line["单价_元"] * city_factor for line in lines))
                rate = discount_rate(channel, member_level, campaign_names)
                discount_amount = money(original_amount * rate)
                paid_amount = money(max(0.5, original_amount - discount_amount))
                cost_amount = money(sum(line["数量"] * line["单位成本_元"] * city_factor for line in lines))
                gross_profit = money(paid_amount - cost_amount)

                order_id = f"SO{current_date.strftime('%Y%m%d')}{order_index:07d}"
                orders.append(
                    {
                        "订单编码": order_id,
                        "订单日期": current_date.isoformat(),
                        "订单时间": order_time.strftime("%H:%M:%S"),
                        "门店编码": store["门店编码"],
                        "门店名称": store["门店名称"],
                        "城市": store["城市"],
                        "店型": store["店型"],
                        "渠道": channel,
                        "时段": time_slot,
                        "会员编码": member_code,
                        "会员等级": member_level or "非会员",
                        "活动名称": campaign_names,
                        "订单原价_元": original_amount,
                        "优惠金额_元": discount_amount,
                        "实收金额_元": paid_amount,
                        "成本金额_元": cost_amount,
                        "毛利金额_元": gross_profit,
                        "支付方式": payment_for_channel(channel),
                        "就餐方式": "外带" if channel in ["自提", "小程序", "外卖", "团购"] else weighted_choice([("堂食", 0.62), ("外带", 0.38)]),
                    }
                )

                line_original_total = sum(line["数量"] * line["单价_元"] * city_factor for line in lines)
                allocated_discount = 0.0
                for line_number, line in enumerate(lines, start=1):
                    line_original = money(line["数量"] * line["单价_元"] * city_factor)
                    if line_number == len(lines):
                        line_discount = money(discount_amount - allocated_discount)
                    else:
                        line_discount = money(discount_amount * (line_original / line_original_total))
                        allocated_discount += line_discount
                    line_paid = money(line_original - line_discount)
                    line_cost = money(line["数量"] * line["单位成本_元"] * city_factor)
                    order_lines.append(
                        {
                            "明细编码": f"OL{line_index:09d}",
                            "订单编码": order_id,
                            "订单日期": current_date.isoformat(),
                            "门店编码": store["门店编码"],
                            "门店名称": store["门店名称"],
                            "渠道": channel,
                            "时段": time_slot,
                            "SKU编码": line["SKU编码"],
                            "菜品名称": line["菜品名称"],
                            "品类": line["品类"],
                            "数量": int(line["数量"]),
                            "单价_元": money(line["单价_元"] * city_factor),
                            "原价金额_元": line_original,
                            "折扣金额_元": line_discount,
                            "实收金额_元": line_paid,
                            "成本金额_元": line_cost,
                            "毛利金额_元": money(line_paid - line_cost),
                        }
                    )
                    line_index += 1
                order_index += 1
    return pd.DataFrame(orders), pd.DataFrame(order_lines)


def make_replenishment(stores: pd.DataFrame, order_lines: pd.DataFrame) -> pd.DataFrame:
    raw_materials = [
        ("RM001", "面粉", "kg", 0.028, "包子,馒头,糕点,烧麦,套餐"),
        ("RM002", "猪肉馅", "kg", 0.022, "包子,小笼汤包,套餐,简餐"),
        ("RM003", "蔬菜馅", "kg", 0.018, "包子,套餐"),
        ("RM004", "糯米", "kg", 0.020, "烧麦"),
        ("RM005", "黄豆", "kg", 0.012, "豆浆"),
        ("RM006", "大米杂粮", "kg", 0.018, "粥饮"),
        ("RM007", "鸡蛋", "枚", 0.85, "小食,套餐"),
        ("RM008", "简餐调理包", "份", 0.95, "简餐"),
        ("RM009", "速冻零售品", "袋", 1.05, "速冻零售"),
    ]
    material_price = {
        "面粉": 4.6,
        "猪肉馅": 24.8,
        "蔬菜馅": 8.2,
        "糯米": 6.8,
        "黄豆": 7.6,
        "大米杂粮": 5.9,
        "鸡蛋": 0.95,
        "简餐调理包": 5.2,
        "速冻零售品": 14.5,
    }
    rows = []
    grouped = order_lines.groupby(["订单日期", "门店编码", "品类"])["数量"].sum().reset_index()
    category_lookup = defaultdict(int)
    for record in grouped.to_dict("records"):
        category_lookup[(record["订单日期"], record["门店编码"], record["品类"])] = int(record["数量"])

    for current_date in DATES:
        order_date = current_date.isoformat()
        for store in stores.to_dict("records"):
            for material_id, material, unit, coefficient, categories in raw_materials:
                demand_units = 0
                for category in categories.split(","):
                    demand_units += category_lookup[(order_date, store["门店编码"], category)]
                if demand_units == 0 and material not in ["面粉", "黄豆", "大米杂粮"]:
                    continue
                plan_qty = demand_units * coefficient * random.uniform(1.03, 1.22)
                if material in ["鸡蛋", "简餐调理包", "速冻零售品"]:
                    plan_qty = max(8, plan_qty)
                else:
                    plan_qty = max(5, plan_qty)
                arrival_rate = random.choices([1.0, 0.98, 0.95, 0.90, 1.04], weights=[0.72, 0.12, 0.07, 0.03, 0.06], k=1)[0]
                actual_qty = plan_qty * arrival_rate
                status = "正常"
                if arrival_rate < 0.96:
                    status = "少到"
                elif arrival_rate > 1.02:
                    status = "多到"
                rows.append(
                    {
                        "日期": order_date,
                        "门店编码": store["门店编码"],
                        "门店名称": store["门店名称"],
                        "原料编码": material_id,
                        "原料名称": material,
                        "计划订货量": round(plan_qty, 2),
                        "实际到货量": round(actual_qty, 2),
                        "单位": unit,
                        "到货差异量": round(actual_qty - plan_qty, 2),
                        "预估采购金额_元": money(actual_qty * material_price[material]),
                        "供应状态": status,
                    }
                )
    return pd.DataFrame(rows)


def make_inventory_loss(stores: pd.DataFrame, menu: pd.DataFrame, order_lines: pd.DataFrame) -> pd.DataFrame:
    menu_lookup = menu.set_index("SKU编码").to_dict("index")
    daily_sku_sales = order_lines.groupby(["订单日期", "门店编码", "SKU编码"])["数量"].sum().reset_index()
    rows = []
    loss_reasons = {
        "包子": [("蒸制过量", 0.45), ("临期报损", 0.30), ("破损变形", 0.18), ("顾客退货", 0.07)],
        "粥饮": [("临期报损", 0.40), ("制作损耗", 0.35), ("外卖取消", 0.15), ("温控异常", 0.10)],
        "豆浆": [("临期报损", 0.50), ("制作损耗", 0.30), ("外卖取消", 0.12), ("温控异常", 0.08)],
        "套餐": [("蒸制过量", 0.35), ("外卖取消", 0.25), ("临期报损", 0.25), ("破损变形", 0.15)],
        "速冻零售": [("包装破损", 0.40), ("配送温控异常", 0.32), ("顾客退货", 0.18), ("盘亏", 0.10)],
        "default": [("临期报损", 0.36), ("制作损耗", 0.26), ("破损变形", 0.22), ("盘亏", 0.16)],
    }
    for record in daily_sku_sales.to_dict("records"):
        sku = menu_lookup[record["SKU编码"]]
        shelf_life = sku["保质期_小时"]
        category = sku["品类"]
        sold_qty = int(record["数量"])
        base_rate = 0.012 + (8 - min(8, shelf_life)) * 0.004
        if category == "速冻零售":
            base_rate = 0.006
        if random.random() > min(0.55, sold_qty * base_rate):
            continue
        loss_qty = max(1, math.ceil(random.uniform(0.004, 0.028) * sold_qty))
        reason = weighted_choice(loss_reasons.get(category, loss_reasons["default"]))
        responsibility = {
            "蒸制过量": "门店备货",
            "临期报损": "门店库存",
            "破损变形": "门店操作",
            "顾客退货": "售后处理",
            "外卖取消": "渠道履约",
            "温控异常": "门店存储",
            "制作损耗": "门店制作",
            "包装破损": "物流配送",
            "配送温控异常": "冷链配送",
            "盘亏": "门店盘点",
        }[reason]
        rows.append(
            {
                "损耗编码": f"LS{len(rows) + 1:08d}",
                "日期": record["订单日期"],
                "门店编码": record["门店编码"],
                "门店名称": stores.set_index("门店编码").loc[record["门店编码"], "门店名称"],
                "SKU编码": record["SKU编码"],
                "菜品名称": sku["菜品名称"],
                "品类": category,
                "损耗类型": "成品损耗" if category != "速冻零售" else "零售品损耗",
                "损耗数量": int(loss_qty),
                "损耗金额_元": money(loss_qty * float(sku["标准成本_元"]) * random.uniform(0.90, 1.12)),
                "损耗原因": reason,
                "责任环节": responsibility,
            }
        )
    return pd.DataFrame(rows)


def make_staffing(stores: pd.DataFrame) -> pd.DataFrame:
    rows = []
    shift_defs = [
        ("早班", "05:30-11:30", 6.0),
        ("午班", "10:30-15:30", 5.0),
        ("收尾班", "15:30-21:00", 5.5),
    ]
    roles = [
        ("店长", 1, 36),
        ("收银", 1, 25),
        ("蒸制", 1, 27),
        ("备货", 1, 26),
        ("外卖打包", 1, 24),
    ]
    for current_date in DATES:
        weekday = current_date.weekday()
        for store in stores.to_dict("records"):
            scale = store["客流系数"]
            for shift, time_range, hours in shift_defs:
                shift_factor = {"早班": 1.35, "午班": 1.05, "收尾班": 0.72}[shift]
                weekend_add = 0.2 if weekday >= 5 else 0.0
                for role, base_people, wage in roles:
                    if role == "店长" and shift != "早班":
                        continue
                    if role == "外卖打包" and shift == "收尾班" and random.random() < 0.45:
                        continue
                    people = base_people
                    if role in ["收银", "蒸制", "备货"] and scale * shift_factor + weekend_add > 1.25:
                        people += 1
                    if role == "外卖打包" and store["店型"] in ["办公店", "商圈店"] and shift in ["早班", "午班"]:
                        people += random.choice([0, 1])
                    rows.append(
                        {
                            "排班编码": f"SF{len(rows) + 1:08d}",
                            "日期": current_date.isoformat(),
                            "门店编码": store["门店编码"],
                            "门店名称": store["门店名称"],
                            "岗位": role,
                            "班次": shift,
                            "班次时间": time_range,
                            "人数": int(people),
                            "工时": round(hours * people, 1),
                            "时薪_元": wage,
                            "人工成本_元": money(hours * people * wage),
                        }
                    )
    return pd.DataFrame(rows)


def make_complaints(stores: pd.DataFrame, orders: pd.DataFrame) -> pd.DataFrame:
    rows = []
    complaint_types = [
        ("餐品温度偏低", 0.24),
        ("门店缺货", 0.20),
        ("配送慢", 0.18),
        ("服务态度", 0.13),
        ("口味波动", 0.13),
        ("包装破损", 0.08),
        ("食品安全疑虑", 0.04),
    ]
    orders_by_date_store = defaultdict(list)
    for record in orders.to_dict("records"):
        orders_by_date_store[(record["订单日期"], record["门店编码"])].append(record)

    for current_date in DATES:
        for store in stores.to_dict("records"):
            candidates = orders_by_date_store[(current_date.isoformat(), store["门店编码"])]
            if not candidates:
                continue
            complaint_count = random.choices([0, 1, 2, 3], weights=[0.82, 0.14, 0.035, 0.005], k=1)[0]
            for _ in range(complaint_count):
                order = random.choice(candidates)
                complaint_type = weighted_choice(complaint_types)
                channel = order["渠道"]
                status = weighted_choice([("已解决", 0.78), ("处理中", 0.13), ("已关闭", 0.07), ("升级处理", 0.02)])
                compensation = 0.0
                if complaint_type in ["餐品温度偏低", "配送慢", "包装破损"]:
                    compensation = random.choice([0, 3, 5, 8])
                elif complaint_type == "食品安全疑虑":
                    compensation = random.choice([10, 20, 30])
                satisfaction = random.choices([1, 2, 3, 4, 5], weights=[0.03, 0.07, 0.18, 0.40, 0.32], k=1)[0]
                rows.append(
                    {
                        "投诉编码": f"CP{len(rows) + 1:07d}",
                        "日期": current_date.isoformat(),
                        "门店编码": store["门店编码"],
                        "门店名称": store["门店名称"],
                        "渠道": channel,
                        "投诉类型": complaint_type,
                        "关联订单编码": order["订单编码"],
                        "处理状态": status,
                        "赔付金额_元": money(compensation),
                        "满意度评分": satisfaction,
                        "处理时长_小时": round(random.uniform(0.5, 36.0), 1),
                    }
                )
    return pd.DataFrame(rows)


def make_summary(orders: pd.DataFrame, order_lines: pd.DataFrame, losses: pd.DataFrame, staffing: pd.DataFrame) -> pd.DataFrame:
    sales = (
        orders.groupby(["订单日期", "门店编码", "门店名称", "城市", "店型"])
        .agg(
            订单数=("订单编码", "count"),
            营业额_元=("实收金额_元", "sum"),
            订单原价_元=("订单原价_元", "sum"),
            优惠金额_元=("优惠金额_元", "sum"),
            成本金额_元=("成本金额_元", "sum"),
            毛利金额_元=("毛利金额_元", "sum"),
            会员订单数=("会员编码", lambda values: sum(1 for value in values if str(value).strip())),
        )
        .reset_index()
    )
    line_qty = order_lines.groupby(["订单日期", "门店编码"])["数量"].sum().reset_index(name="销售件数")
    loss_sum = losses.groupby(["日期", "门店编码"]).agg(损耗金额_元=("损耗金额_元", "sum"), 损耗数量=("损耗数量", "sum")).reset_index()
    labor = staffing.groupby(["日期", "门店编码"]).agg(人工成本_元=("人工成本_元", "sum"), 总工时=("工时", "sum")).reset_index()

    result = sales.merge(line_qty, on=["订单日期", "门店编码"], how="left")
    result = result.merge(loss_sum, left_on=["订单日期", "门店编码"], right_on=["日期", "门店编码"], how="left").drop(columns=["日期"])
    result = result.merge(labor, left_on=["订单日期", "门店编码"], right_on=["日期", "门店编码"], how="left").drop(columns=["日期"])
    result[["损耗金额_元", "损耗数量"]] = result[["损耗金额_元", "损耗数量"]].fillna(0)
    result[["人工成本_元", "总工时"]] = result[["人工成本_元", "总工时"]].fillna(0)
    result["客单价_元"] = result.apply(lambda row: money(row["营业额_元"] / row["订单数"]) if row["订单数"] else 0, axis=1)
    result["毛利率"] = result.apply(lambda row: round(row["毛利金额_元"] / row["营业额_元"], 4) if row["营业额_元"] else 0, axis=1)
    result["优惠率"] = result.apply(lambda row: round(row["优惠金额_元"] / row["订单原价_元"], 4) if row["订单原价_元"] else 0, axis=1)
    result["会员订单占比"] = result.apply(lambda row: round(row["会员订单数"] / row["订单数"], 4) if row["订单数"] else 0, axis=1)
    result["损耗率"] = result.apply(lambda row: round(row["损耗金额_元"] / row["营业额_元"], 4) if row["营业额_元"] else 0, axis=1)
    result["人效_元每工时"] = result.apply(lambda row: money(row["营业额_元"] / row["总工时"]) if row["总工时"] else 0, axis=1)
    result["人工成本率"] = result.apply(lambda row: round(row["人工成本_元"] / row["营业额_元"], 4) if row["营业额_元"] else 0, axis=1)
    result.rename(columns={"订单日期": "日期"}, inplace=True)
    ordered_columns = [
        "日期",
        "门店编码",
        "门店名称",
        "城市",
        "店型",
        "订单数",
        "销售件数",
        "营业额_元",
        "订单原价_元",
        "优惠金额_元",
        "优惠率",
        "成本金额_元",
        "毛利金额_元",
        "毛利率",
        "会员订单数",
        "会员订单占比",
        "损耗数量",
        "损耗金额_元",
        "损耗率",
        "总工时",
        "人工成本_元",
        "人工成本率",
        "人效_元每工时",
        "客单价_元",
    ]
    return result[ordered_columns]


def make_data_intro() -> pd.DataFrame:
    rows = [
        ("数据性质", "模拟数据，不代表和善园真实经营数据"),
        ("业务对象", "和善园风格中式包点、早餐、简餐连锁企业"),
        ("时间范围", f"{START_DATE.isoformat()} 至 {END_DATE.isoformat()}"),
        ("门店规模", "10家模拟门店，覆盖南京、上海、苏州、无锡、杭州"),
        ("主要渠道", "堂食、外卖、自提、小程序、团购"),
        ("主要分析主题", "门店经营、菜品销售、会员复购、库存损耗、人效、营销、投诉反馈"),
        ("模拟特征", "早餐高峰、周末波动、活动拉动、外卖折扣、套餐主推、成品损耗、冷链配送异常"),
        ("生成时间", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        ("随机种子", str(SEED)),
    ]
    return pd.DataFrame(rows, columns=["项目", "说明"])


def write_dictionary(sheet_columns: dict[str, list[str]], row_counts: dict[str, int]) -> None:
    lines = [
        "# 和善园风格快餐简餐连锁数据字典",
        "",
        "本文件说明 Excel 模拟数据源的 Sheet、字段和主要用途。数据均为模拟生成，不代表和善园真实经营数据。",
        "",
        "## Sheet 总览",
        "",
        "| Sheet | 行数 | 字段 |",
        "|---|---:|---|",
    ]
    for sheet, columns in sheet_columns.items():
        lines.append(f"| {sheet} | {row_counts[sheet]} | {', '.join(columns)} |")
    lines.extend(
        [
            "",
            "## 建议分析方向",
            "",
            "- 门店经营：按城市、店型、经营模式比较营业额、订单数、客单价、毛利率。",
            "- 菜品销售：按 SKU、品类、时段和渠道分析销量、销售额、毛利贡献。",
            "- 早餐高峰：筛选时段为早餐，对比堂食、自提、小程序和外卖订单表现。",
            "- 会员运营：分析会员订单占比、会员等级、偏好品类与复购表现。",
            "- 库存损耗：按损耗原因、责任环节、门店和品类定位损耗高发点。",
            "- 人效分析：结合员工排班和指标汇总，观察人效、人工成本率和高峰排班。",
            "- 营销评估：结合营销活动、订单优惠率和活动期营业额变化评估促销效果。",
            "- 服务质量：按投诉类型、渠道、处理状态和满意度查看服务短板。",
            "",
            "## 关键口径",
            "",
            "- 营业额 = 销售订单中的实收金额汇总。",
            "- 毛利金额 = 实收金额 - 成本金额。",
            "- 毛利率 = 毛利金额 / 营业额。",
            "- 损耗率 = 损耗金额 / 营业额。",
            "- 人效 = 营业额 / 总工时。",
            "- 人工成本率 = 人工成本 / 营业额。",
        ]
    )
    DICTIONARY_PATH.write_text("\n".join(lines), encoding="utf-8")


def autosize_workbook(path: Path) -> None:
    workbook = load_workbook(path)
    header_fill = PatternFill("solid", fgColor="1F4E78")
    header_font = Font(color="FFFFFF", bold=True)
    for worksheet in workbook.worksheets:
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions
        for cell in worksheet[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for column_cells in worksheet.columns:
            column_letter = get_column_letter(column_cells[0].column)
            max_length = 8
            for cell in column_cells[:300]:
                if cell.value is None:
                    continue
                max_length = max(max_length, len(str(cell.value)))
            worksheet.column_dimensions[column_letter].width = min(max_length + 2, 28)
    workbook.save(path)


def main() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    stores = make_stores()
    menu = make_menu()
    members = make_members(stores)
    campaigns = make_campaigns(stores)
    orders, order_lines = make_sales(stores, menu, members, campaigns)
    replenishment = make_replenishment(stores, order_lines)
    losses = make_inventory_loss(stores, menu, order_lines)
    staffing = make_staffing(stores)
    complaints = make_complaints(stores, orders)
    summary = make_summary(orders, order_lines, losses, staffing)
    intro = make_data_intro()

    sheets = {
        "数据说明": intro,
        "门店信息": stores,
        "菜品信息": menu,
        "会员数据": members,
        "营销活动": campaigns,
        "销售订单": orders,
        "订单明细": order_lines,
        "门店订货": replenishment,
        "库存损耗": losses,
        "员工排班": staffing,
        "投诉反馈": complaints,
        "指标汇总": summary,
    }

    with pd.ExcelWriter(WORKBOOK_PATH, engine="openpyxl") as writer:
        for sheet_name, dataframe in sheets.items():
            dataframe.to_excel(writer, sheet_name=sheet_name, index=False)

    autosize_workbook(WORKBOOK_PATH)
    write_dictionary(
        {sheet: dataframe.columns.tolist() for sheet, dataframe in sheets.items()},
        {sheet: len(dataframe) for sheet, dataframe in sheets.items()},
    )

    print(f"Workbook: {WORKBOOK_PATH}")
    print(f"Dictionary: {DICTIONARY_PATH}")
    for sheet_name, dataframe in sheets.items():
        print(f"{sheet_name}: {len(dataframe)} rows, {len(dataframe.columns)} columns")


if __name__ == "__main__":
    main()
