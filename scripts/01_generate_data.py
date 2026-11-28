#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
01_generate_data.py —— 生成跨境电商对账与库存系统仿真数据（SEED 固定，可复现）

数据流向：
    40 products + 5000 orders + 4410 payments + 3003 ad_spend
        -> data/ecommerce.db（SQLite，4 张表）
        -> data/orders.csv / payments.csv / products.csv / ad_spend.csv（utf-8-sig）

生成顺序严格按 口径文档 §8 R3（顺序错了数量断言必破）：
    ① products → ② orders（先占位状态）→ ③ 精确分配 4400 paid / 250 cancelled / 350 refunded
    → ④ 慢滞销 6 个 SKU 的退货率「等量置换」（三类总数不变）
    → ⑤ 从 paid 中指认 25 漏回款 / 20 重复入账 / 30 短款（互不重叠）
    → ⑥ 按 §1.3 生成 4410 条流水（paid_date 按 R2 账期截断；
         15 条无主流水金额与正常回款同分布、order_id 散落非连号——T5 真实性打磨）
    → ⑦ 由最终 paid 订单算近 14 天销量 → 赋 current_stock（R8：8/6/6/20 分层）
    → ⑧ 生成 ad_spend 3003 行（慢滞销 SKU 覆盖 ad_cost = 3.5 × 归因 GMV）

结束前 assert 全部硬性数量（口径文档 §6 + §8 R1~R11），失败直接抛异常。
"""

import sys

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

import math
import random
import sqlite3
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = ROOT / "data"

SEED = 20261123
PERIOD_START = date(2026, 9, 1)
PERIOD_END = date(2026, 11, 30)
WINDOW_START = date(2026, 11, 17)   # 近 14 天窗口起始（含首尾，到 PERIOD_END 共 14 天）
CHANNELS = ["Amazon", "Ozon", "独立站"]

N_ORDERS = 5000
N_PAID = 4400
N_CANCELLED = 250
N_REFUNDED = 350
N_MISSING = 25        # ① 漏回款
N_DUPLICATE = 20      # ② 重复入账
N_SHORT = 30          # ③ 短款差额
N_ORPHAN = 15         # ④ 无主流水
N_AD_ROWS = 3003      # 91 天 × 3 渠道 × 11 SKU

# 无主流水专用子随机种子：无主流水段用独立 RNG 抽样，
# 保证该段口径打磨不会改变其他数据段（paid/cancelled/refunded、流水、库存、广告）的随机流。
ORPHAN_SEED = SEED + 2026

# 品类定义：(品类名, SKU 两字母编码, 商品名列表, 采购成本区间, 加价率区间)
# 加价率 0.6~1.05 => 毛利率 (售价-成本)/售价 ≈ 37.5%~51.2%，接近真实跨境零售毛利水平
CATEGORY_DEFS = [
    ("3C数码", "EL", [
        "无线蓝牙降噪耳机", "氮化镓快充充电器", "便携蓝牙音箱", "智能运动手环",
        "Type-C 六合一扩展坞", "87键机械键盘", "高清网络摄像头",
    ], (180, 900), (0.85, 1.30)),
    ("家居百货", "HM", [
        "北欧陶瓷马克杯", "真空保温杯500ml", "折叠收纳箱", "硅胶厨房铲三件套",
        "记忆棉护颈枕", "香薰加湿器", "免打孔置物架",
    ], (25, 180), (0.80, 1.25)),
    ("美妆个护", "BE", [
        "氨基酸温和洁面乳", "玻尿酸补水精华", "持妆粉底液", "便携电动牙刷",
        "护手霜礼盒装", "防晒喷雾SPF50", "头皮护理洗发水",
    ], (35, 220), (0.85, 1.30)),
    ("服饰配件", "CL", [
        "纯棉圆领T恤", "高弹力运动袜", "轻量双肩背包", "防晒冰袖",
        "真皮卡包", "羊毛围巾", "简约棒球帽",
    ], (40, 260), (0.80, 1.20)),
    ("户外运动", "OD", [
        "折叠登山杖", "户外露营灯", "速干运动毛巾",
        "便携瑜伽垫", "骑行手套", "运动水壶1L",
    ], (90, 500), (0.80, 1.25)),
    ("母婴玩具", "BB", [
        "婴儿爬行垫", "儿童拼装积木", "宝宝辅食碗套装",
        "安抚毛绒玩偶", "儿童电动牙刷", "学步推车",
    ], (25, 160), (0.80, 1.20)),
]


# ---------------------------------------------------------------------------
# ① 商品主数据
# ---------------------------------------------------------------------------
def build_products(rng: random.Random) -> pd.DataFrame:
    rows = []
    for category, code, names, cost_range, margin_range in CATEGORY_DEFS:
        for i, name in enumerate(names, 1):
            purchase_cost = round(rng.uniform(*cost_range), 2)
            sale_price = round(purchase_cost * (1 + rng.uniform(*margin_range)), 2)
            lead_time_days = rng.randint(7, 20)
            # safety_stock_days 必须 > lead_time_days（文档口径）；预警层会在第 ⑦ 步改写
            safety_stock_days = lead_time_days + rng.randint(16, 30)
            rows.append({
                "sku": f"SKU-{code}-{i:03d}",
                "sku_name": name,
                "category": category,
                "purchase_cost": purchase_cost,
                "sale_price": sale_price,
                "current_stock": 0,          # 占位，订单生成后按 R8 赋值
                "safety_stock_days": safety_stock_days,
                "lead_time_days": lead_time_days,
            })
    df = pd.DataFrame(rows)
    assert len(df) == 40, f"products 应为 40 行，实际 {len(df)}"
    assert (df["sale_price"] > df["purchase_cost"]).all()
    assert (df["safety_stock_days"] > df["lead_time_days"]).all()
    return df


# ---------------------------------------------------------------------------
# ② 订单（先全部占位 paid，状态在第 ③④ 步分配）
# ---------------------------------------------------------------------------
def build_orders(rng: random.Random, products: pd.DataFrame) -> pd.DataFrame:
    skus = products["sku"].tolist()
    price = dict(zip(products["sku"], products["sale_price"]))

    n_days = (PERIOD_END - PERIOD_START).days + 1      # 91 天
    days = [PERIOD_START + timedelta(days=i) for i in range(n_days)]
    day_weights = []
    for i, d in enumerate(days):
        w = 0.8 + 0.7 * i / (n_days - 1)                # 期初偏淡、期末偏旺
        if d.weekday() >= 5:
            w *= 1.25                                    # 周末小高峰
        day_weights.append(w)

    # SKU 热度线性递减：保证「近 14 天销量排名」稳定，R8 分层才有确定性
    popularity = [2.0 - 0.033 * i for i in range(len(skus))]

    dates = sorted(rng.choices(days, weights=day_weights, k=N_ORDERS))
    chosen_skus = rng.choices(skus, weights=popularity, k=N_ORDERS)
    quantities = rng.choices([1, 2, 3, 4, 5], weights=[0.60, 0.20, 0.11, 0.06, 0.03], k=N_ORDERS)
    channels = rng.choices(CHANNELS, weights=[0.45, 0.33, 0.22], k=N_ORDERS)
    discounts = [rng.uniform(0.02, 0.25) for _ in range(N_ORDERS)]
    customers = [f"CUST-{rng.randint(1, 800):05d}" for _ in range(N_ORDERS)]

    rows = []
    for i in range(N_ORDERS):
        sku = chosen_skus[i]
        qty = quantities[i]
        paid_amount = round(qty * price[sku] * (1 - discounts[i]), 2)
        rows.append({
            "order_id": f"ORD-2026-{i + 1:06d}",
            "order_date": dates[i].isoformat(),
            "channel": channels[i],
            "customer_id": customers[i],
            "sku": sku,
            "quantity": qty,
            "paid_amount": paid_amount,
            "order_status": "paid",        # 占位
        })
    df = pd.DataFrame(rows)
    assert len(df) == N_ORDERS
    assert df.groupby("sku").size().min() >= 20, "每个 SKU 订单数应 ≥ 20，否则强制造价置换无空间"
    return df


# ---------------------------------------------------------------------------
# ③ 状态精确分配 + ④ 慢滞销 SKU 等量置换
# ---------------------------------------------------------------------------
def recent_units_by_sku(orders: pd.DataFrame, status: list) -> dict:
    """近 14 天窗口内 paid 订单的 quantity 合计（口径：order_status='paid'）。"""
    in_window = orders["order_date"].between(WINDOW_START.isoformat(), PERIOD_END.isoformat())
    is_paid = pd.Series([s == "paid" for s in status], index=orders.index)
    units = orders.loc[in_window & is_paid].groupby("sku")["quantity"].sum()
    return {sku: int(units.get(sku, 0)) for sku in orders["sku"].unique()}


def assign_statuses(rng: random.Random, orders: pd.DataFrame) -> tuple:
    """③ 精确分配 250 cancelled / 350 refunded / 4400 paid，然后做慢滞销等量置换。"""
    base_status = ["paid"] * N_ORDERS
    shuffled = list(range(N_ORDERS))
    rng.shuffle(shuffled)
    for i in shuffled[:N_CANCELLED]:
        base_status[i] = "cancelled"
    for i in shuffled[N_CANCELLED:N_CANCELLED + N_REFUNDED]:
        base_status[i] = "refunded"

    order_sku = orders["sku"].tolist()
    order_cnt = orders["sku"].value_counts().to_dict()
    in_window = orders["order_date"].between(
        WINDOW_START.isoformat(), PERIOD_END.isoformat()).tolist()
    idx_by_sku = {sku: g.index.tolist() for sku, g in orders.groupby("sku")}
    all_skus = sorted(idx_by_sku)

    for _attempt in range(6):
        status = list(base_status)

        # 第一轮/重试：按当前 paid 近 14 天销量排名，取最后 6 名作为慢滞销候选
        units = recent_units_by_sku(orders, status)
        ranked = sorted(all_skus, key=lambda s: (-units[s], s))
        slow_set = ranked[-6:]

        # R4：强制退货 ceil(订单数 × 0.30)；若合计 > 300 降为 0.22（仍 ≥ 0.20）
        ratio = 0.30
        targets = {s: math.ceil(order_cnt[s] * ratio) for s in slow_set}
        if sum(targets.values()) > 300:
            ratio = 0.22
            targets = {s: math.ceil(order_cnt[s] * ratio) for s in slow_set}
        assert sum(targets.values()) <= 300

        refunded_now = {s: sum(1 for i in idx_by_sku[s] if status[i] == "refunded")
                        for s in slow_set}
        convert_to_refunded = []
        for s in slow_set:
            need = targets[s] - refunded_now[s]
            if need <= 0:
                continue
            paid_idxs = [i for i in idx_by_sku[s] if status[i] == "paid"]
            # 优先动窗口外的订单，避免退货置换扰动「近 14 天销量排名」
            outside = [i for i in paid_idxs if not in_window[i]]
            inside = [i for i in paid_idxs if in_window[i]]
            picked = rng.sample(outside, min(need, len(outside)))
            if len(picked) < need:
                picked += rng.sample(inside, need - len(picked))
            convert_to_refunded.extend(picked)

        # 等量置换：其他 SKU 的 refunded 改回 paid，三类总数保持不变
        other_refunded = [i for i in range(N_ORDERS)
                          if status[i] == "refunded" and order_sku[i] not in slow_set]
        assert len(other_refunded) >= len(convert_to_refunded), "置换库存不足"
        restore_to_paid = rng.sample(other_refunded, len(convert_to_refunded))
        for i in convert_to_refunded:
            status[i] = "refunded"
        for i in restore_to_paid:
            status[i] = "paid"

        # 校验置换后排名仍是这 6 个 SKU（也就是 R8 的 rank 35~40）
        units_after = recent_units_by_sku(orders, status)
        ranked_after = sorted(all_skus, key=lambda s: (-units_after[s], s))
        if set(ranked_after[-6:]) == set(slow_set):
            return status, slow_set

    raise AssertionError("慢滞销 SKU 等量置换未收敛，请检查数据分布")


# ---------------------------------------------------------------------------
# ⑤⑥ 指认异常订单并生成 4410 条流水
# ---------------------------------------------------------------------------
COMMISSION_RANGE = {"Amazon": (0.08, 0.12), "Ozon": (0.09, 0.14), "独立站": (0.02, 0.05)}


def pick_anomaly_orders(rng: random.Random, status: list) -> dict:
    paid_idx = [i for i, s in enumerate(status) if s == "paid"]
    assert len(paid_idx) == N_PAID
    picked = rng.sample(paid_idx, N_MISSING + N_DUPLICATE + N_SHORT)
    return {
        "missing": set(picked[:N_MISSING]),
        "duplicate": set(picked[N_MISSING:N_MISSING + N_DUPLICATE]),
        "short": set(picked[N_MISSING + N_DUPLICATE:]),
    }


def build_payments(rng: random.Random, orders: pd.DataFrame, status: list,
                   anomaly_idx: dict, products: pd.DataFrame) -> pd.DataFrame:
    rows = []
    for i, s in enumerate(status):
        if s != "paid":
            continue                                  # cancelled / refunded 不生成流水
        row = orders.iloc[i]
        order_date = date.fromisoformat(row["order_date"])
        # R2 账期截断：paid_date = min(order_date + lag, 2026-11-30)，lag ∈ [1,7]
        lag = rng.randint(1, 7)
        paid_date = min(order_date + timedelta(days=lag), PERIOD_END).isoformat()

        if i in anomaly_idx["missing"]:               # ① 漏回款：0 行流水
            continue

        comm = round(row["paid_amount"] * rng.uniform(*COMMISSION_RANGE[row["channel"]]), 2)
        if i in anomaly_idx["duplicate"]:             # ② 重复入账：两行金额与佣金完全相同
            recv = round(row["paid_amount"] - comm, 2)
            for _ in range(2):
                rows.append({
                    "order_id": row["order_id"], "paid_date": paid_date,
                    "received_amount": recv, "commission": comm,
                    "pay_status": "settled",
                })
        elif i in anomaly_idx["short"]:               # ③ 短款差额
            gap = max(1.00, round(row["paid_amount"] * rng.uniform(0.08, 0.18), 2))
            recv = round(row["paid_amount"] - comm - gap, 2)
            assert recv >= 0, "短款流水的到账金额不应为负"
            rows.append({
                "order_id": row["order_id"], "paid_date": paid_date,
                "received_amount": recv, "commission": comm,
                "pay_status": "settled",
            })
        else:                                         # 正常回款：received + commission == paid
            recv = round(row["paid_amount"] - comm, 2)
            assert round(row["paid_amount"] - recv - comm, 2) == 0
            rows.append({
                "order_id": row["order_id"], "paid_date": paid_date,
                "received_amount": recv, "commission": comm,
                "pay_status": "pending" if rng.random() < 0.06 else "settled",
            })

    # ④ 无主流水：15 条游离流水（orders 中不存在），模拟「更早期批次的历史订单」。
    #   T5 真实性打磨（只改这一段，不动任何计数/金额口径）：
    #   a) 金额与正常回款同分布：随机 SKU 售价 × 数量 × 折扣 → 佣金率 → received = paid − commission，
    #      因此 min/mean/max 与正常回款同量级（不再人为偏高 2.4 倍，真实场景中无主流水的金额
    #      本来就无法与正常回款区分，只能靠 order_id 匹配识别）；
    #   b) order_id 在 8000~30000 间随机取散落整数（互不重复、非连号、非 9 开头号段），
    #      格式仍 ORD-2026-{6位}，看起来像更早期批次的历史订单；
    #   c) 使用独立子 RNG（ORPHAN_SEED），保证本段修改不扰动其他数据段的随机流（可复现）。
    orphan_rng = random.Random(ORPHAN_SEED)
    skus = products["sku"].tolist()
    price_map = dict(zip(products["sku"], products["sale_price"]))
    # SKU 抽样权重 = 正常订单的销量分布（与正常订单完全同分布，而不是均匀抽 40 个 SKU）
    sku_order_counts = orders["sku"].value_counts().reindex(skus, fill_value=0)
    sku_weights = [int(sku_order_counts[s]) for s in skus]
    n_days = (PERIOD_END - PERIOD_START).days + 1

    orphan_nums = []
    while len(orphan_nums) < N_ORPHAN:
        candidate = orphan_rng.randint(8000, 30000)
        if candidate in orphan_nums:
            continue
        if any(abs(candidate - other) <= 1 for other in orphan_nums):
            continue                                  # 禁止连号
        orphan_nums.append(candidate)
    orphan_nums.sort()

    for num in orphan_nums:
        sku = orphan_rng.choices(skus, weights=sku_weights)[0]
        qty = orphan_rng.choices([1, 2, 3, 4, 5], weights=[0.60, 0.20, 0.11, 0.06, 0.03])[0]
        paid = round(qty * price_map[sku] * (1 - orphan_rng.uniform(0.02, 0.25)), 2)
        channel = orphan_rng.choices(CHANNELS, weights=[0.45, 0.33, 0.22])[0]
        comm = round(paid * orphan_rng.uniform(*COMMISSION_RANGE[channel]), 2)
        rows.append({
            "order_id": f"ORD-2026-{num:06d}",
            "paid_date": (PERIOD_START + timedelta(days=orphan_rng.randrange(n_days))).isoformat(),
            "received_amount": round(paid - comm, 2),
            "commission": comm,
            "pay_status": "settled",
        })

    df = pd.DataFrame(rows)
    df.insert(0, "payment_id", [f"PAY-2026-{i + 1:06d}" for i in range(len(df))])
    return df


# ---------------------------------------------------------------------------
# ⑦ 库存分层赋值（R8：按近 14 天销量降序，1-8 / 9-14 / 35-40 / 其余）
# ---------------------------------------------------------------------------
def assign_inventory(products: pd.DataFrame, orders: pd.DataFrame, status: list,
                     slow_set: list) -> tuple:
    units = recent_units_by_sku(orders, status)
    all_skus = sorted(units)
    ranked = sorted(all_skus, key=lambda s: (-units[s], s))
    stockout = ranked[:8]
    warning = ranked[8:14]
    slow = ranked[34:40]
    normal = ranked[14:34]
    assert set(slow) == set(slow_set), "库存分层(rank35-40)与慢滞销置换集合不一致"
    assert len(stockout) + len(warning) + len(slow) + len(normal) == 40

    df = products.set_index("sku").copy()
    avg = {s: round(units[s] / 14.0, 4) for s in all_skus}
    for s in stockout:
        df.loc[s, "current_stock"] = max(3, math.floor(avg[s] * df.loc[s, "lead_time_days"] * 0.4))
    for s in warning:
        df.loc[s, "safety_stock_days"] = int(df.loc[s, "lead_time_days"]) + 15
        df.loc[s, "current_stock"] = math.floor(avg[s] * (df.loc[s, "lead_time_days"] + 7))
    for s in slow:
        df.loc[s, "current_stock"] = max(50, math.floor(avg[s] * 90)) if avg[s] > 0 else 50
    for s in normal:
        if avg[s] == 0:
            df.loc[s, "current_stock"] = 500
        else:
            df.loc[s, "current_stock"] = math.floor(
                avg[s] * (df.loc[s, "safety_stock_days"] + 15))
    df["current_stock"] = df["current_stock"].astype(int)
    return df.reset_index(), ranked, units


# ---------------------------------------------------------------------------
# ⑧ 广告投放数据
# ---------------------------------------------------------------------------
def build_ad_spend(rng: random.Random, products: pd.DataFrame, slow_set: list,
                   orders: pd.DataFrame) -> pd.DataFrame:
    skus = products["sku"].tolist()
    price = dict(zip(products["sku"], products["sale_price"]))
    # 转化能力与商品热度同向：热销款点击转化高，尾部的慢滞销款几乎不转化。
    # 这样「慢滞销 SKU 的 ad_cost = 3.5 × attributed_gmv」不会把全店广告费推到失真，
    # 同时候选 SKU 的 ACOS 仍严格等于 3.5（> 毛利率），满足 R3 ⑧。
    order_rank = (orders.groupby("sku").size().reindex(skus).rank(ascending=False, method="first"))
    conv_factor = {s: round(1.8 - 1.75 * (order_rank[s] - 1) / (len(skus) - 1), 4) for s in skus}

    n_days = (PERIOD_END - PERIOD_START).days + 1
    rows = []
    for day_offset in range(n_days):
        ad_date = (PERIOD_START + timedelta(days=day_offset)).isoformat()
        for channel in CHANNELS:
            for sku in rng.sample(skus, 11):          # 每天每渠道随机抽 11 个 SKU
                impressions = rng.randint(800, 6000)
                clicks = max(1, int(impressions * rng.uniform(0.012, 0.035)))
                converted = int(clicks * rng.uniform(0.015, 0.040) * conv_factor[sku])
                if sku in slow_set:
                    # R3 ⑧：慢滞销 SKU 覆盖 ad_cost = 3.5 × 归因 GMV，保证 ACOS = 3.5 > 毛利率
                    converted = max(1, converted)     # 保证归因 GMV > 0，ACOS 稳定为 3.5
                    ad_cost = round(3.5 * converted * price[sku], 2)
                else:
                    ad_cost = round(converted * price[sku] * rng.uniform(0.08, 0.20), 2)
                rows.append({
                    "ad_date": ad_date, "channel": channel, "sku": sku,
                    "impressions": impressions, "clicks": clicks,
                    "converted_orders": converted, "ad_cost": ad_cost,
                })
    df = pd.DataFrame(rows)
    assert len(df) == N_AD_ROWS, f"ad_spend 应为 {N_AD_ROWS} 行，实际 {len(df)}"
    return df


# ---------------------------------------------------------------------------
# 自检（按最终数据重新推导一遍，防止“只信生成时的变量”）
# ---------------------------------------------------------------------------
def verify_anomalies(orders: pd.DataFrame, payments: pd.DataFrame) -> tuple:
    pay_agg = payments.groupby("order_id").agg(
        pay_cnt=("payment_id", "count"),
        recv_sum=("received_amount", "sum"),
        comm_sum=("commission", "sum")).reset_index()
    paid = orders.loc[orders["order_status"] == "paid"].merge(pay_agg, how="left", on="order_id")
    paid[["pay_cnt", "recv_sum", "comm_sum"]] = paid[["pay_cnt", "recv_sum", "comm_sum"]].fillna(0)
    paid["diff"] = (paid["paid_amount"] - paid["recv_sum"] - paid["comm_sum"]).round(2)

    missing = set(paid.loc[paid["pay_cnt"] == 0, "order_id"])
    duplicate = set(paid.loc[paid["pay_cnt"] >= 2, "order_id"])
    short = set(paid.loc[(paid["pay_cnt"] == 1) & (paid["diff"] > 0.01), "order_id"])
    orphan = set(payments.loc[~payments["order_id"].isin(set(orders["order_id"])), "payment_id"])

    assert len(missing) == N_MISSING, f"漏回款应为 {N_MISSING}，实际 {len(missing)}"
    assert len(duplicate) == N_DUPLICATE, f"重复入账应为 {N_DUPLICATE}，实际 {len(duplicate)}"
    assert len(short) == N_SHORT, f"短款应为 {N_SHORT}，实际 {len(short)}"
    assert len(orphan) == N_ORPHAN, f"无主流水应为 {N_ORPHAN}，实际 {len(orphan)}"

    normal = paid.loc[~paid["order_id"].isin(missing | duplicate | short)]
    assert len(normal) == N_PAID - N_MISSING - N_DUPLICATE - N_SHORT
    bad = normal.loc[normal["diff"].abs() > 0.001]
    assert bad.empty, f"正常订单差额应为 0，异常 {len(bad)} 单"

    dup_rows = payments[payments["order_id"].isin(duplicate)].groupby("order_id")
    assert dup_rows.size().eq(2).all(), "重复入账订单必须恰好 2 行流水"
    assert (dup_rows["received_amount"].nunique() == 1).all()
    assert (dup_rows["commission"].nunique() == 1).all()
    return missing, duplicate, short, orphan, normal


def verify_inventory(products: pd.DataFrame, orders: pd.DataFrame, status: list,
                     ad_spend: pd.DataFrame, slow_set: list) -> dict:
    units = recent_units_by_sku(orders, status)
    avg = {s: round(units[s] / 14.0, 4) for s in units}
    prod = products.set_index("sku")
    doi, stock_status = {}, {}
    for s in units:
        doi[s] = 999.0 if avg[s] == 0 else round(prod.loc[s, "current_stock"] / avg[s], 2)
        if doi[s] < prod.loc[s, "lead_time_days"]:
            stock_status[s] = "断货风险"
        elif doi[s] < prod.loc[s, "safety_stock_days"]:
            stock_status[s] = "库存预警"
        else:
            stock_status[s] = "正常"

    # 注意：DOI 三档状态只有 断货风险 / 库存预警 / 正常 三种取值。
    # 慢滞销 6 个 SKU 属于「库存过量」，DOI≈90 ≥ safety_stock_days，因此它们的
    # 库存状态按公式必然显示为“正常”；慢滞销是独立的三条件判定（退货率/ACOS/滞销）。
    n_stockout = sum(v == "断货风险" for v in stock_status.values())
    n_warning = sum(v == "库存预警" for v in stock_status.values())
    n_normal = sum(v == "正常" for v in stock_status.values())
    assert n_stockout == 8, f"断货风险应 8 个，实际 {n_stockout}"
    assert n_warning == 6, f"库存预警应 6 个，实际 {n_warning}"
    assert n_normal == 26, f"库存状态为正常的应 26 个（20 正常层 + 6 慢滞销层），实际 {n_normal}"

    # Top8 断货 SKU 的 avg_daily_sales 必须全部 > 0（R8 assert）
    ranked = sorted(units, key=lambda s: (-units[s], s))
    for s in ranked[:8]:
        assert avg[s] > 0, f"断货 SKU {s} 的近 14 天日均销量应为正数"

    # ⑥ 高退货/高广告亏损滞销：refund_rate >= 0.20 且 acos > margin_rate 且 doi >= 60
    order_cnt = orders.groupby("sku").size()
    refunded_cnt = orders.loc[orders["order_status"] == "refunded"].groupby("sku").size()
    ad_by_sku = ad_spend.groupby("sku")
    slow_loss = []
    for s in units:
        refund_rate = 0.0 if order_cnt[s] == 0 else round(refunded_cnt.get(s, 0) / order_cnt[s], 4)
        margin_rate = round((prod.loc[s, "sale_price"] - prod.loc[s, "purchase_cost"])
                            / prod.loc[s, "sale_price"], 4)
        attributed = round((ad_by_sku.get_group(s)["converted_orders"] * prod.loc[s, "sale_price"]).sum(), 2)
        ad_cost = round(ad_by_sku.get_group(s)["ad_cost"].sum(), 2)
        acos = 999.0 if attributed == 0 else round(ad_cost / attributed, 4)
        if refund_rate >= 0.20 and acos > margin_rate and doi[s] >= 60:
            slow_loss.append(s)
    assert len(slow_loss) == 6, f"慢滞销应 6 个，实际 {len(slow_loss)}: {slow_loss}"
    assert set(slow_loss) == set(slow_set), "慢滞销判定集合必须等于 rank35-40 的 6 个 SKU"
    for s in slow_loss:
        refund_rate = round(refunded_cnt.get(s, 0) / order_cnt[s], 4)
        assert refund_rate >= 0.20, f"{s} 退货率 {refund_rate} 未达 0.20"

    return {
        "stockout": [s for s in ranked[:8]],
        "warning": [s for s in ranked[8:14]],
        "slow_loss": slow_loss,
        "normal": [s for s in ranked[14:34]],
        "doi": doi,
        "avg": avg,
        "status": stock_status,
    }


# ---------------------------------------------------------------------------
# 落库 / 落盘
# ---------------------------------------------------------------------------
def save_outputs(products: pd.DataFrame, orders: pd.DataFrame,
                 payments: pd.DataFrame, ad_spend: pd.DataFrame) -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    db_path = DATA_DIR / "ecommerce.db"
    if db_path.exists():
        db_path.unlink()
    with sqlite3.connect(db_path) as con:
        products.to_sql("products", con, index=False, if_exists="replace")
        orders.to_sql("orders", con, index=False, if_exists="replace")
        payments.to_sql("payments", con, index=False, if_exists="replace")
        ad_spend.to_sql("ad_spend", con, index=False, if_exists="replace")

    for df, name in [(products, "products"), (orders, "orders"),
                     (payments, "payments"), (ad_spend, "ad_spend")]:
        df.to_csv(DATA_DIR / f"{name}.csv", index=False, encoding="utf-8-sig")


def main() -> None:
    rng = random.Random(SEED)
    print("=" * 78)
    print(f"01 生成仿真数据 · SEED={SEED} · 期间 {PERIOD_START} ~ {PERIOD_END}")
    print("=" * 78)

    # ① 商品
    products = build_products(rng)
    print(f"[1/8] products            ... OK  {len(products)} 个 SKU / 6 个品类")

    # ② 订单（占位状态）
    orders = build_orders(rng, products)
    print(f"[2/8] orders（占位状态）  ... OK  {len(orders)} 单")

    # ③ + ④ 状态精确分配 + 慢滞销等量置换
    status, slow_set = assign_statuses(rng, orders)
    orders["order_status"] = status
    counts = pd.Series(status).value_counts()
    assert counts["paid"] == N_PAID and counts["cancelled"] == N_CANCELLED \
        and counts["refunded"] == N_REFUNDED, f"状态分布错误: {counts.to_dict()}"
    print(f"[3/8] 状态分配（R1）      ... OK  paid {N_PAID} / cancelled {N_CANCELLED} / refunded {N_REFUNDED}")
    print(f"[4/8] 慢滞销等量置换（R3）... OK  {len(slow_set)} 个 SKU，refunded 比例 ≥ 0.30")

    # ⑤ 指认异常订单
    anomaly_idx = pick_anomaly_orders(rng, status)
    print(f"[5/8] 指认异常订单        ... OK  漏回款 {N_MISSING} / 重复入账 {N_DUPLICATE} / 短款 {N_SHORT}")

    # ⑥ 流水（含 15 条无主）
    payments = build_payments(rng, orders, status, anomaly_idx, products)
    assert len(payments) == 4410, f"payments 应为 4410 行，实际 {len(payments)}"
    print(f"[6/8] payments（R2 截断） ... OK  {len(payments)} 行（含 15 条无主流水）")

    # ⑥ 自检（T5）：无主流水金额与正常回款同分布 + order_id 散落非连号
    order_id_set = set(orders["order_id"])
    orphan_rows = payments.loc[~payments["order_id"].isin(order_id_set)]
    matched_rows = payments.loc[payments["order_id"].isin(order_id_set)]
    orphan_mean = round(float(orphan_rows["received_amount"].mean()), 2)
    matched_mean = round(float(matched_rows["received_amount"].mean()), 2)
    assert len(orphan_rows) == N_ORPHAN
    assert 600 <= orphan_mean <= 900, \
        f"无主流水 received 均值 {orphan_mean} 应落在 600~900（与正常回款同量级）"
    assert orphan_mean < matched_mean * 2, \
        f"无主流水均值 {orphan_mean} 不应高于正常回款均值 {matched_mean} 的 2 倍"
    orphan_nums_sorted = sorted(int(oid.split("-")[-1]) for oid in orphan_rows["order_id"])
    assert len(set(orphan_nums_sorted)) == N_ORPHAN, "无主流水 order_id 必须互不重复"
    assert all(b - a > 1 for a, b in zip(orphan_nums_sorted, orphan_nums_sorted[1:])), \
        "无主流水 order_id 禁止连号"
    assert all(not str(num).startswith("9") for num in orphan_nums_sorted), \
        "无主流水 order_id 禁止 9 开头号段"
    assert (orphan_rows["pay_status"] == "settled").all(), "无主流水 pay_status 应为 settled"
    print(f"      └ 无主流水自检：均值 ¥{orphan_mean:,.2f}（正常回款均值 ¥{matched_mean:,.2f}），"
          f"号段 [{orphan_nums_sorted[0]}..{orphan_nums_sorted[-1]}] 散落非连号")

    # ⑦ 库存分层赋值（由最终 paid 订单反算 14 天销量）
    products, ranked, _units = assign_inventory(products, orders, status, slow_set)
    print(f"[7/8] 库存分层（R8）      ... OK  断货 8 / 预警 6 / 慢滞销 6 / 正常 20")

    # ⑧ 广告投放
    ad_spend = build_ad_spend(rng, products, slow_set, orders)
    coverage = ad_spend.groupby("sku").size()
    assert coverage.min() >= 40, f"存在 SKU 广告覆盖 < 40 次: 最少 {coverage.min()}"
    assert (ad_spend["clicks"] <= ad_spend["impressions"]).all()
    assert (ad_spend["converted_orders"] <= ad_spend["clicks"]).all()
    print(f"[8/8] ad_spend            ... OK  {len(ad_spend)} 行（91 天 × 3 渠道 × 11 SKU）")

    # ---- 硬性断言（按最终数据重新推导） ----
    missing, duplicate, short, orphan, normal = verify_anomalies(orders, payments)
    assert set(payments.loc[payments["order_id"].isin(missing), "payment_id"]) == set()
    inv = verify_inventory(products, orders, status, ad_spend, slow_set)

    # 行数断言
    assert len(orders) == 5000
    assert len(payments) == 4410
    assert len(products) == 40
    assert len(ad_spend) == 3003
    # 到账日期断言：全部落在 2026-09-01 ~ 2026-11-30（R2 账期截断）
    assert payments["paid_date"].between("2026-09-01", "2026-11-30").all()
    # 分渠道 GMV 之和 == 总 GMV
    gmv_by_channel = orders.loc[orders["order_status"] == "paid"].groupby("channel")["paid_amount"].sum()
    assert abs(gmv_by_channel.sum() - orders.loc[orders["order_status"] == "paid", "paid_amount"].sum()) < 0.01

    save_outputs(products, orders, payments, ad_spend)

    print("-" * 78)
    print(f"异常明细：漏回款 {len(missing)} / 重复入账 {len(duplicate)} / "
          f"短款差额 {len(short)} / 无主流水 {len(orphan)} = {len(missing) + len(duplicate) + len(short) + len(orphan)} 条")
    print(f"库存分层：断货风险 8 / 库存预警 6 / 慢滞销 6 / 正常 20")
    print(f"无主流水（T5 真实性打磨）：{len(orphan_rows)} 条，均值 ¥{orphan_mean:,.2f} / "
          f"合计 ¥{float(orphan_rows['received_amount'].sum()):,.2f} / "
          f"order_id 号段 {orphan_nums_sorted[0]:06d}~{orphan_nums_sorted[-1]:06d}（散落非连号，非 9 开头）")
    print(f"数据文件：data/ecommerce.db + 4 个 CSV（utf-8-sig）")
    print(f"RESULT: 5000 orders / 4410 payments / 3003 ad rows")


if __name__ == "__main__":
    main()
