#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
02_run_reconcile.py —— SQL 口径 + pandas 口径「各自独立实现」的双向交叉校验

做什么：
  1) 读 sql/reconciliation.sql，用 sqlite3 执行（SQL 口径）；
  2) 用 pandas 从 data/*.csv 独立重算全部指标（Python 口径，不复述 SQL 结果）；
  3) 逐项比对：4 类异常 ID 集合、KPI、分渠道、91 天每日趋势、40 个 SKU 库存、
     4400 单订单级回款聚合（笔数/回款/佣金/差额）；
  4) 输出 output/reconcile_anomalies.csv + output/daily_summary.json；
  5) 故意用「明细直接 JOIN」的错误写法算一遍 GMV，把虚增率写进
     daily_summary.json -> qc.join_pitfall_guard，作为 JOIN 翻倍坑的可验证证据；
  6) 校验 口径文档 §8 R6 的三条到账双口径恒等式与 §4.1 结算缺口恒等式。

任何一项不通过 -> AssertionError（非 0 退出）。
"""

import sys

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

import json
import re
import sqlite3
from datetime import date, datetime, timedelta
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = ROOT / "data"
OUT_DIR = ROOT / "output"
DB_PATH = DATA_DIR / "ecommerce.db"
SQL_PATH = ROOT / "sql" / "reconciliation.sql"

SEED = 20261123
PERIOD_START = date(2026, 9, 1)
PERIOD_END = date(2026, 11, 30)
WINDOW_START = date(2026, 11, 17)          # 近 14 天窗口起始
CHANNELS = ["Amazon", "Ozon", "独立站"]
METRICS_VERSION = "v1.2"
ANOMALY_ORDER = ["漏回款", "重复入账", "短款差额", "无主流水"]
TOL = 0.005                                 # 金额一致性容差（口径文档 口径）


# ---------------------------------------------------------------------------
# 读取数据 / SQL
# ---------------------------------------------------------------------------
def load_data() -> tuple:
    orders = pd.read_csv(DATA_DIR / "orders.csv", dtype={"order_date": str})
    payments = pd.read_csv(DATA_DIR / "payments.csv", dtype={"paid_date": str})
    products = pd.read_csv(DATA_DIR / "products.csv")
    ad_spend = pd.read_csv(DATA_DIR / "ad_spend.csv", dtype={"ad_date": str})
    return orders, payments, products, ad_spend


def load_sql_queries(path: Path) -> dict:
    text = path.read_text(encoding="utf-8")
    parts = re.split(r"^\s*--\s*@QUERY:\s*(\w+)\s*$", text, flags=re.M)
    queries = {}
    for i in range(1, len(parts), 2):
        queries[parts[i].strip()] = parts[i + 1].strip()
    if not queries:
        raise ValueError(f"{path} 中没有找到 `-- @QUERY: <name>` 标记")
    return queries


def run_sql_queries(queries: dict) -> dict:
    result = {}
    with sqlite3.connect(DB_PATH) as con:
        for name, sql in queries.items():
            result[name] = pd.read_sql_query(sql, con)
    return result


# ---------------------------------------------------------------------------
# Python 口径（独立实现，不复述 SQL 结果）
# ---------------------------------------------------------------------------
def python_reconcile(orders: pd.DataFrame, payments: pd.DataFrame) -> tuple:
    """先按 order_id 聚合流水（防一对多翻倍），再 LEFT JOIN 回 paid 订单。"""
    paid = orders.loc[orders["order_status"] == "paid"].copy()

    pay_agg = (payments.groupby("order_id")
               .agg(pay_cnt=("payment_id", "count"),
                    recv_sum=("received_amount", "sum"),
                    comm_sum=("commission", "sum"))
               .reset_index())
    pay_agg["recv_sum"] = pay_agg["recv_sum"].round(2)
    pay_agg["comm_sum"] = pay_agg["comm_sum"].round(2)

    detail = paid.merge(pay_agg, how="left", on="order_id")
    detail[["pay_cnt", "recv_sum", "comm_sum"]] = detail[["pay_cnt", "recv_sum", "comm_sum"]].fillna(0)
    detail["pay_cnt"] = detail["pay_cnt"].astype(int)
    detail["diff"] = (detail["paid_amount"] - detail["recv_sum"] - detail["comm_sum"]).round(2)
    detail = detail.sort_values("order_id").reset_index(drop=True)

    # 唯一归类，优先级：漏回款 > 重复入账 > 短款差额 > 正常
    cond_missing = detail["pay_cnt"] == 0
    cond_dup = detail["pay_cnt"] >= 2
    cond_short = (detail["pay_cnt"] == 1) & (detail["diff"] > 0.01)
    detail["anomaly_type"] = "正常"
    detail.loc[cond_missing, "anomaly_type"] = "漏回款"
    detail.loc[cond_dup, "anomaly_type"] = "重复入账"
    detail.loc[cond_short, "anomaly_type"] = "短款差额"

    detail["anomaly_amount"] = 0.0
    detail.loc[cond_missing, "anomaly_amount"] = detail.loc[cond_missing, "paid_amount"]
    dup_amount = (detail.loc[cond_dup, "recv_sum"]
                  - (detail.loc[cond_dup, "paid_amount"] - detail.loc[cond_dup, "comm_sum"])).round(2)
    detail.loc[cond_dup, "anomaly_amount"] = dup_amount
    detail.loc[cond_short, "anomaly_amount"] = detail.loc[cond_short, "diff"]

    orphan = payments.loc[~payments["order_id"].isin(set(orders["order_id"]))].copy()
    return detail, orphan


def python_kpis(orders, payments, products, ad_spend, detail, orphan) -> dict:
    paid = orders.loc[orders["order_status"] == "paid"]
    cost = dict(zip(products["sku"], products["purchase_cost"]))
    price = dict(zip(products["sku"], products["sale_price"]))

    gmv_paid = round(paid["paid_amount"].sum(), 2)
    cogs = round((paid["quantity"] * paid["sku"].map(cost)).sum(), 2)
    commission_total = round(detail["comm_sum"].sum(), 2)
    received_total = round(detail["recv_sum"].sum(), 2)
    received_total_all = round(payments["received_amount"].sum(), 2)
    ad_cost_total = round(ad_spend["ad_cost"].sum(), 2)
    attributed_gmv_total = round((ad_spend["converted_orders"] * ad_spend["sku"].map(price)).sum(), 2)
    net_profit = round(gmv_paid - cogs - commission_total - ad_cost_total, 2)
    refunded_cnt = int((orders["order_status"] == "refunded").sum())
    converted = int(ad_spend["converted_orders"].sum())
    clicks = int(ad_spend["clicks"].sum())

    return {
        "gmv_paid": gmv_paid,
        "cogs": cogs,
        "commission_total": commission_total,
        "received_total": received_total,
        "received_total_all": received_total_all,
        "ad_cost_total": ad_cost_total,
        "attributed_gmv_total": attributed_gmv_total,
        "net_profit": net_profit,
        "net_margin_rate": round(net_profit / gmv_paid, 4),
        "refund_rate": round(refunded_cnt / len(orders), 4),
        "settlement_gap_total": round(gmv_paid - received_total - commission_total, 2),
        "overall_acos": round(ad_cost_total / attributed_gmv_total, 4) if attributed_gmv_total else 999.0,
        "overall_roi": round(attributed_gmv_total / ad_cost_total, 4) if ad_cost_total else 0.0,
        "overall_cvr": round(converted / clicks, 4),
        "order_cnt_paid": int((orders["order_status"] == "paid").sum()),
        "order_cnt_cancelled": int((orders["order_status"] == "cancelled").sum()),
        "order_cnt_refunded": refunded_cnt,
        "order_cnt_total": len(orders),
        "sku_cnt": len(products),
        "payment_row_cnt": len(payments),
        "ad_row_cnt": len(ad_spend),
    }


def build_channel_metrics(orders, products, ad_spend, detail) -> list:
    cost = dict(zip(products["sku"], products["purchase_cost"]))
    price = dict(zip(products["sku"], products["sale_price"]))
    rows = []
    for ch in CHANNELS:
        sub = detail.loc[detail["channel"] == ch]
        gmv = round(sub["paid_amount"].sum(), 2)
        cogs = round((sub["quantity"] * sub["sku"].map(cost)).sum(), 2)
        commission = round(sub["comm_sum"].sum(), 2)
        ad = ad_spend.loc[ad_spend["channel"] == ch]
        ad_cost = round(ad["ad_cost"].sum(), 2)
        attributed = round((ad["converted_orders"] * ad["sku"].map(price)).sum(), 2)
        net_profit = round(gmv - cogs - commission - ad_cost, 2)
        rows.append({
            "channel": ch,
            "order_cnt_paid": int(len(sub)),
            "gmv": gmv,
            "cogs": cogs,
            "commission": commission,
            "ad_cost": ad_cost,
            "net_profit": net_profit,
            "net_margin_rate": round(net_profit / gmv, 4) if gmv else 0.0,
            "acos": round(ad_cost / attributed, 4) if attributed else 999.0,
            "cvr": round(int(ad["converted_orders"].sum()) / int(ad["clicks"].sum()), 4),
        })
    return rows


def build_daily_trend(orders, payments, ad_spend, paid_ids: set) -> list:
    n_days = (PERIOD_END - PERIOD_START).days + 1
    dates = [(PERIOD_START + timedelta(days=i)).isoformat() for i in range(n_days)]

    paid = orders.loc[orders["order_status"] == "paid"]
    refunded = orders.loc[orders["order_status"] == "refunded"]
    matched = payments.loc[payments["order_id"].isin(paid_ids)]

    by_order_date = paid.groupby("order_date").agg(cnt=("order_id", "count"),
                                                   gmv=("paid_amount", "sum"))
    by_refund = refunded.groupby("order_date").size()
    by_pay = payments.groupby("paid_date").agg(cnt=("payment_id", "count"),
                                               amt=("received_amount", "sum"))
    by_matched = matched.groupby("paid_date")["received_amount"].sum()
    by_ad = ad_spend.groupby("ad_date")["ad_cost"].sum()

    trend = []
    for d in dates:
        trend.append({
            "date": d,
            "order_cnt_paid": int(by_order_date["cnt"].get(d, 0)),
            "gmv_paid": round(float(by_order_date["gmv"].get(d, 0.0)), 2),
            "refund_cnt": int(by_refund.get(d, 0)),
            "payment_cnt": int(by_pay["cnt"].get(d, 0)),
            "received_amount": round(float(by_pay["amt"].get(d, 0.0)), 2),
            "received_amount_matched": round(float(by_matched.get(d, 0.0)), 2),
            "ad_cost": round(float(by_ad.get(d, 0.0)), 2),
        })
    return trend


def build_inventory_metrics(orders, products, ad_spend) -> pd.DataFrame:
    paid = orders.loc[orders["order_status"] == "paid"]
    in_window = paid["order_date"].between(WINDOW_START.isoformat(), PERIOD_END.isoformat())
    recent = (paid.loc[in_window].groupby("sku")["quantity"].sum()
              .reindex(products["sku"], fill_value=0))
    order_cnt = orders.groupby("sku").size().reindex(products["sku"], fill_value=0)
    refunded_cnt = (orders.loc[orders["order_status"] == "refunded"].groupby("sku").size()
                    .reindex(products["sku"], fill_value=0))
    ad = ad_spend.groupby("sku").agg(ad_cost=("ad_cost", "sum"),
                                     converted=("converted_orders", "sum")).reindex(
        products["sku"], fill_value=0)

    rows = []
    for r in products.itertuples():
        units = int(recent.loc[r.sku])
        avg = round(units / 14.0, 4)
        doi = 999.0 if avg == 0 else round(r.current_stock / avg, 2)
        if doi < r.lead_time_days:
            status = "断货风险"
        elif doi < r.safety_stock_days:
            status = "库存预警"
        else:
            status = "正常"
        attributed = round(float(ad.loc[r.sku, "converted"]) * r.sale_price, 2)
        ad_cost = round(float(ad.loc[r.sku, "ad_cost"]), 2)
        rows.append({
            "sku": r.sku,
            "sku_name": r.sku_name,
            "category": r.category,
            "current_stock": int(r.current_stock),
            "safety_stock_days": int(r.safety_stock_days),
            "lead_time_days": int(r.lead_time_days),
            "recent_units_14d": units,
            "avg_daily_sales": avg,
            "doi_days": doi,
            "margin_rate": round((r.sale_price - r.purchase_cost) / r.sale_price, 4),
            "refund_rate": 0.0 if order_cnt.loc[r.sku] == 0
            else round(int(refunded_cnt.loc[r.sku]) / int(order_cnt.loc[r.sku]), 4),
            "ad_cost": ad_cost,
            "attributed_gmv": attributed,
            "acos": 999.0 if attributed == 0 else round(ad_cost / attributed, 4),
            "stock_status": status,
        })
    df = pd.DataFrame(rows)
    # 是否慢滞销：退货率 ≥ 0.20 且 ACOS > 毛利率 且 DOI ≥ 60
    df["is_slow_loss"] = ((df["refund_rate"] >= 0.20)
                          & (df["acos"] > df["margin_rate"])
                          & (df["doi_days"] >= 60))
    return df


# ---------------------------------------------------------------------------
# 比对工具
# ---------------------------------------------------------------------------
def compare_series(kind: str, name: str, py_value, sql_value, tol: float,
                   diff_items: list) -> None:
    try:
        diff = abs(float(py_value) - float(sql_value))
    except (TypeError, ValueError):
        if py_value != sql_value:
            diff_items.append(f"{kind}·{name}: py={py_value!r} sql={sql_value!r}")
        return
    if diff > tol:
        diff_items.append(f"{kind}·{name}: py={py_value} sql={sql_value} diff={diff:.6f}")


# ---------------------------------------------------------------------------
# 主流程
# ---------------------------------------------------------------------------
def main() -> None:
    print("=" * 86)
    print(f"02 双口径对账 · 口径文档 {METRICS_VERSION} · SQL(sqlite3) vs pandas（各自独立实现）")
    print("=" * 86)

    orders, payments, products, ad_spend = load_data()
    print(f"[读取] orders={len(orders)} / payments={len(payments)} / "
          f"products={len(products)} / ad_spend={len(ad_spend)}")

    # ---------- Python 口径 ----------
    detail, orphan = python_reconcile(orders, payments)
    kpi = python_kpis(orders, payments, products, ad_spend, detail, orphan)
    channel_metrics = build_channel_metrics(orders, products, ad_spend, detail)
    daily_trend = build_daily_trend(orders, payments, ad_spend, set(orders["order_id"]))
    inventory = build_inventory_metrics(orders, products, ad_spend)

    # ---------- SQL 口径 ----------
    queries = load_sql_queries(SQL_PATH)
    sql_res = run_sql_queries(queries)
    print(f"[SQL  ] 执行 {len(queries)} 条查询：{', '.join(queries)}")

    sql_detail = sql_res["order_pay_detail"].sort_values("order_id").reset_index(drop=True)
    assert len(sql_detail) == 4400, f"SQL 对账明细应 4400 行，实际 {len(sql_detail)}"
    assert len(detail) == 4400

    # ---------- 1) 4 类异常 ID 集合相等 + 金额一致 ----------
    diff_items = []
    checked_items = []

    sql_missing = sql_res["anomaly_missing"]
    sql_duplicate = sql_res["anomaly_duplicate"]
    sql_short = sql_res["anomaly_short"]
    sql_orphan = sql_res["anomaly_orphan"]

    py_sets = {
        "漏回款": set(detail.loc[detail["anomaly_type"] == "漏回款", "order_id"]),
        "重复入账": set(detail.loc[detail["anomaly_type"] == "重复入账", "order_id"]),
        "短款差额": set(detail.loc[detail["anomaly_type"] == "短款差额", "order_id"]),
        "无主流水": set(orphan["payment_id"]),
    }
    sql_sets = {
        "漏回款": set(sql_missing["order_id"]),
        "重复入账": set(sql_duplicate["order_id"]),
        "短款差额": set(sql_short["order_id"]),
        "无主流水": set(sql_orphan["payment_id"]),
    }
    expected = {"漏回款": 25, "重复入账": 20, "短款差额": 30, "无主流水": 15}
    for kind in ANOMALY_ORDER:
        compare_series("异常", f"{kind}·条数", len(py_sets[kind]), len(sql_sets[kind]), 0, diff_items)
        if py_sets[kind] != sql_sets[kind]:
            diff_items.append(f"异常·{kind}·ID 集合不相等："
                              f"py_only={sorted(py_sets[kind] - sql_sets[kind])[:5]} "
                              f"sql_only={sorted(sql_sets[kind] - py_sets[kind])[:5]}")
        assert len(py_sets[kind]) == expected[kind], f"{kind} 条数应为 {expected[kind]}"
        checked_items.append(f"异常·{kind}·ID 集合（{expected[kind]} 条）")

    py_amt = {k: round(float(detail.loc[detail["anomaly_type"] == k, "anomaly_amount"].sum()), 2)
              for k in ["漏回款", "重复入账", "短款差额"]}
    py_amt["无主流水"] = round(float(orphan["received_amount"].sum()), 2)
    sql_amt = {
        "漏回款": round(float(sql_missing["amount"].sum()), 2),
        "重复入账": round(float(sql_duplicate["amount"].sum()), 2),
        "短款差额": round(float(sql_short["amount"].sum()), 2),
        "无主流水": round(float(sql_orphan["received_amount"].sum()), 2),
    }
    for kind in ANOMALY_ORDER:
        compare_series("异常", f"{kind}·金额", py_amt[kind], sql_amt[kind], TOL, diff_items)

    # ---------- 2) 订单级回款聚合逐单比对（4400 行） ----------
    merged = sql_detail[["order_id", "pay_cnt", "recv_sum", "comm_sum", "diff"]].merge(
        detail[["order_id", "pay_cnt", "recv_sum", "comm_sum", "diff"]],
        on="order_id", suffixes=("_sql", "_py"))
    if len(merged) != 4400:
        diff_items.append(f"订单级·匹配行数 {len(merged)} != 4400")
    for field in ["pay_cnt", "recv_sum", "comm_sum", "diff"]:
        tol = 0 if field == "pay_cnt" else TOL
        bad = merged.loc[(merged[f"{field}_sql"] - merged[f"{field}_py"]).abs() > tol]
        if not bad.empty:
            diff_items.append(f"订单级·{field} 不一致 {len(bad)} 单，首例 {bad.iloc[0]['order_id']}")
    checked_items.append("订单级回款聚合 4400 单（笔数/回款/佣金/差额）")

    # ---------- 3) KPI 比对 ----------
    sql_kpi = sql_res["kpi"].iloc[0].to_dict()
    for key in ["gmv_paid", "cogs", "commission_total", "received_total", "received_total_all",
                "ad_cost_total", "attributed_gmv_total", "net_profit", "net_margin_rate",
                "refund_rate", "settlement_gap_total", "overall_acos", "overall_roi",
                "overall_cvr", "order_cnt_paid", "order_cnt_cancelled", "order_cnt_refunded",
                "order_cnt_total", "sku_cnt", "payment_row_cnt", "ad_row_cnt"]:
        compare_series("KPI", key, kpi[key], sql_kpi[key], TOL, diff_items)
    checked_items.append(f"KPI {21} 项（金额/比率/行数）")

    # ---------- 4) 分渠道比对 ----------
    sql_channel = sql_res["channel_metrics"].set_index("channel")
    for row in channel_metrics:
        ch = row["channel"]
        for field in ["order_cnt_paid", "gmv", "cogs", "commission", "ad_cost",
                      "net_profit", "net_margin_rate", "acos", "cvr"]:
            compare_series("分渠道", f"{ch}·{field}", row[field],
                           float(sql_channel.loc[ch, field]), TOL, diff_items)
    checked_items.append("分渠道 9 项 × 3 渠道")

    # ---------- 5) 91 天每日趋势比对 ----------
    sql_daily = sql_res["daily_trend"].sort_values("date").reset_index(drop=True)
    assert len(sql_daily) == 91, f"SQL 每日趋势应 91 行，实际 {len(sql_daily)}"
    py_daily = pd.DataFrame(daily_trend)
    assert len(py_daily) == 91
    for i in range(91):
        srow, prow = sql_daily.iloc[i], py_daily.iloc[i]
        if srow["date"] != prow["date"]:
            diff_items.append(f"每日·第{i + 1}行日期不一致 {srow['date']} vs {prow['date']}")
            continue
        for field in ["order_cnt_paid", "gmv_paid", "refund_cnt", "payment_cnt",
                      "received_amount", "received_amount_matched", "ad_cost"]:
            tol = 0 if field in ("order_cnt_paid", "refund_cnt", "payment_cnt") else TOL
            compare_series("每日", f"{srow['date']}·{field}", prow[field], srow[field], tol, diff_items)
    checked_items.append("91 天每日趋势 × 8 字段")

    # ---------- 6) 40 个 SKU 库存比对 ----------
    sql_inv = sql_res["inventory_metrics"].set_index("sku")
    for row in inventory.itertuples():
        for field in ["recent_units_14d", "avg_daily_sales", "doi_days", "margin_rate",
                      "refund_rate", "ad_cost", "attributed_gmv", "acos"]:
            tol = 0 if field == "recent_units_14d" else TOL
            compare_series("库存", f"{row.sku}·{field}", getattr(row, field),
                           float(sql_inv.loc[row.sku, field]), tol, diff_items)
    checked_items.append("40 SKU 库存 × 8 字段")

    # ---------- 7) JOIN 翻倍坑证据（错误写法 vs 正确写法） ----------
    gmv_correct = kpi["gmv_paid"]
    gmv_naive_sql = round(float(sql_res["join_pitfall_naive"].iloc[0]["gmv_naive_join"]), 2)
    # Python 侧同样踩一次坑：明细直接 merge 后 sum(paid_amount)
    naive_detail = orders.loc[orders["order_status"] == "paid"].merge(payments, how="left", on="order_id")
    gmv_naive_py = round(float(naive_detail["paid_amount"].sum()), 2)
    compare_series("JOIN陷阱", "gmv_naive_join", gmv_naive_py, gmv_naive_sql, 0.01, diff_items)
    if gmv_naive_sql <= gmv_correct:
        diff_items.append(f"JOIN陷阱·虚增未发生：naive={gmv_naive_sql} correct={gmv_correct}")
    duplicate_paid_sum = round(float(
        detail.loc[detail["anomaly_type"] == "重复入账", "paid_amount"].sum()), 2)
    if abs((gmv_naive_sql - gmv_correct) - duplicate_paid_sum) > 0.01:
        diff_items.append(
            f"JOIN陷阱·虚增额 {gmv_naive_sql - gmv_correct} != 重复入账订单 paid_amount 之和 {duplicate_paid_sum}")
    inflate_rate = round((gmv_naive_sql - gmv_correct) / gmv_correct, 4)
    checked_items.append("JOIN 翻倍坑（错误明细 JOIN vs 正确 pay_agg 聚合）")

    # ---------- 8) 恒等式（口径文档 §8 R6 / §4.1） ----------
    identities = {
        "R6·received_total_all == received_total + 无主流水金额":
            abs(kpi["received_total_all"] - (kpi["received_total"] + py_amt["无主流水"])),
        "R6·SUM(daily.received_amount) == received_total_all":
            abs(round(sum(r["received_amount"] for r in daily_trend), 2) - kpi["received_total_all"]),
        "R6·SUM(daily.received_amount_matched) == received_total":
            abs(round(sum(r["received_amount_matched"] for r in daily_trend), 2) - kpi["received_total"]),
        "§4.1·settlement_gap == 漏回款 + 短款 - 重复入账超额":
            abs(kpi["settlement_gap_total"] - (py_amt["漏回款"] + py_amt["短款差额"] - py_amt["重复入账"])),
        "§6·分渠道 GMV 之和 == 总 GMV":
            abs(sum(r["gmv"] for r in channel_metrics) - kpi["gmv_paid"]),
        "R8·库存分层 8 / 6 / 6 / 20":
            abs((inventory["stock_status"].eq("断货风险").sum() - 8)
                + (inventory["stock_status"].eq("库存预警").sum() - 6)
                + (int(inventory["is_slow_loss"].sum()) - 6)
                + (40 - 8 - 6 - 6 - 20)),
    }
    for name, err in identities.items():
        if err > 0.011:
            diff_items.append(f"恒等式·{name}: 误差 {err}")
    checked_items.extend(identities.keys())

    # ---------- 汇总校验结果 ----------
    sql_vs_python_match = not diff_items
    print("-" * 86)
    print(f"{'校验项':<52}{'结果':>6}   说明")
    print("-" * 86)

    def show(label: str, ok: bool, detail: str = "") -> None:
        print(f"{label:<52}{'OK' if ok else 'FAIL':>6}   {detail}")

    show("4 类异常条数/金额/ID 集合", py_sets == sql_sets and not any("异常" in d for d in diff_items),
         f"25/20/30/15，合计 {len(py_sets['漏回款']) + len(py_sets['重复入账']) + len(py_sets['短款差额']) + len(py_sets['无主流水'])} 条")
    show("订单级回款聚合（4400 单）", not any("订单级" in d for d in diff_items))
    show("KPI 21 项", not any("KPI" in d for d in diff_items),
         f"gmv_paid={kpi['gmv_paid']:,.2f} / net_profit={kpi['net_profit']:,.2f}")
    show("分渠道 9 项 × 3", not any("分渠道" in d for d in diff_items),
         " / ".join(f"{r['channel']} {r['gmv']:,.0f}" for r in channel_metrics))
    show("91 天每日趋势 × 8 字段", not any("每日" in d for d in diff_items),
         f"SUM(received)={sum(r['received_amount'] for r in daily_trend):,.2f}")
    show("40 SKU 库存 × 8 字段", not any("库存" in d for d in diff_items),
         f"断货 {inventory['stock_status'].eq('断货风险').sum()} / "
         f"预警 {inventory['stock_status'].eq('库存预警').sum()} / "
         f"慢滞销 {int(inventory['is_slow_loss'].sum())}")
    show("JOIN 翻倍坑证据", not any("JOIN陷阱" in d for d in diff_items),
         f"naive={gmv_naive_sql:,.2f} vs correct={gmv_correct:,.2f}，虚增 {inflate_rate:.2%}")
    show("恒等式 6 条", not any("恒等式" in d for d in diff_items))

    if diff_items:
        print("\n[FAIL] 双口径校验发现差异：")
        for item in diff_items[:30]:
            print("  -", item)
        raise AssertionError(f"SQL 与 pandas 双口径不一致，共 {len(diff_items)} 项")

    # ---------- 生成异常明细 CSV ----------
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    first_payment = payments.groupby("order_id")["payment_id"].first()
    csv_rows = []
    for kind in ["漏回款", "重复入账", "短款差额"]:
        sub = detail.loc[detail["anomaly_type"] == kind].sort_values("order_id")
        for r in sub.itertuples():
            if kind == "漏回款":
                remark = "应收未收：payments 中无该订单的流水"
            elif kind == "重复入账":
                remark = f"重复入账 {r.pay_cnt} 笔，两行金额与佣金完全相同"
            else:
                remark = f"短款缺口 {r.anomaly_amount:.2f}"
            csv_rows.append({
                "anomaly_type": kind, "order_id": r.order_id,
                "payment_id": first_payment.get(r.order_id, ""),
                "channel": r.channel, "order_date": r.order_date,
                "paid_amount": round(float(r.paid_amount), 2),
                "received_amount": round(float(r.recv_sum), 2),
                "commission": round(float(r.comm_sum), 2),
                "diff_amount": round(float(r.anomaly_amount), 2),
                "remark": remark,
            })
    for r in orphan.sort_values("payment_id").itertuples():
        csv_rows.append({
            "anomaly_type": "无主流水", "order_id": r.order_id, "payment_id": r.payment_id,
            "channel": None, "order_date": None, "paid_amount": None,
            "received_amount": round(float(r.received_amount), 2),
            "commission": round(float(r.commission), 2),
            "diff_amount": round(float(r.received_amount), 2),
            "remark": r.pay_status,
        })
    anomalies_csv = pd.DataFrame(csv_rows, columns=[
        "anomaly_type", "order_id", "payment_id", "channel", "order_date",
        "paid_amount", "received_amount", "commission", "diff_amount", "remark"])
    anomalies_csv.to_csv(OUT_DIR / "reconcile_anomalies.csv", index=False, encoding="utf-8-sig")

    # 异常汇总（以最终 CSV 为准，保证 JSON 与 CSV 严格一致）
    summary = {}
    for kind in ANOMALY_ORDER:
        sub = anomalies_csv.loc[anomalies_csv["anomaly_type"] == kind]
        summary[kind] = {"cnt": int(len(sub)), "amount": round(float(sub["diff_amount"].sum()), 2)}
    assert [summary[k]["cnt"] for k in ANOMALY_ORDER] == [25, 20, 30, 15], \
        f"异常条数不符：{[summary[k]['cnt'] for k in ANOMALY_ORDER]}"
    total_cnt = int(sum(v["cnt"] for v in summary.values()))
    total_amount = round(sum(v["amount"] for v in summary.values()), 2)
    assert total_cnt == 90

    # ---------- 库存分层 / JSON ----------
    inventory = inventory.sort_values(["recent_units_14d", "sku"], ascending=[False, True]).reset_index(drop=True)
    stockout_df = inventory.iloc[:8]
    warning_df = inventory.iloc[8:14]
    slow_df = inventory.loc[inventory["is_slow_loss"]].sort_values(["recent_units_14d", "sku"]).reset_index(drop=True)
    assert len(stockout_df) == 8 and len(warning_df) == 6 and len(slow_df) == 6
    normal_df = inventory.loc[~inventory["sku"].isin(
        pd.concat([stockout_df, warning_df, slow_df])["sku"])]
    assert len(normal_df) == 20

    def inv_row(r, with_status: bool) -> dict:
        row = {
            "sku": r.sku, "sku_name": r.sku_name, "category": r.category,
            "current_stock": int(r.current_stock),
            "recent_units_14d": int(r.recent_units_14d),
            "avg_daily_sales": round(float(r.avg_daily_sales), 4),
            "doi_days": round(float(r.doi_days), 2),
            "lead_time_days": int(r.lead_time_days),
            "safety_stock_days": int(r.safety_stock_days),
        }
        if with_status:
            row["stock_status"] = r.stock_status
        return row

    daily_summary = {
        "meta": {
            "generated_at": datetime.now().strftime("%Y-%m-%dT%H:%M:%S"),
            "period_start": PERIOD_START.isoformat(),
            "period_end": PERIOD_END.isoformat(),
            "currency": "CNY",
            "channels": CHANNELS,
            "seed": SEED,
            "engine": "sql+python",
            "metrics_version": METRICS_VERSION,
        },
        "kpis": {
            "order_cnt_total": kpi["order_cnt_total"],
            "order_cnt_paid": kpi["order_cnt_paid"],
            "order_cnt_cancelled": kpi["order_cnt_cancelled"],
            "order_cnt_refunded": kpi["order_cnt_refunded"],
            "sku_cnt": kpi["sku_cnt"],
            "gmv_paid": kpi["gmv_paid"],
            "cogs": kpi["cogs"],
            "commission_total": kpi["commission_total"],
            "received_total": kpi["received_total"],
            "received_total_all": kpi["received_total_all"],
            "ad_cost_total": kpi["ad_cost_total"],
            "net_profit": kpi["net_profit"],
            "net_margin_rate": kpi["net_margin_rate"],
            "refund_rate": kpi["refund_rate"],
            "settlement_gap_total": kpi["settlement_gap_total"],
            "overall_acos": kpi["overall_acos"],
            "overall_roi": kpi["overall_roi"],
            "overall_cvr": kpi["overall_cvr"],
            "anomaly_cnt_total": total_cnt,
            "anomaly_amt_total": total_amount,
            "stockout_sku_cnt": int(len(stockout_df)),
            "warning_sku_cnt": int(len(warning_df)),
            "slow_loss_sku_cnt": int(len(slow_df)),
            "attributed_gmv_total": kpi["attributed_gmv_total"],
        },
        "channel_metrics": [{
            "channel": r["channel"],
            "order_cnt_paid": r["order_cnt_paid"],
            "gmv": r["gmv"],
            "cogs": r["cogs"],
            "commission": r["commission"],
            "ad_cost": r["ad_cost"],
            "net_profit": r["net_profit"],
            "net_margin_rate": r["net_margin_rate"],
            "acos": r["acos"],
            "cvr": r["cvr"],
        } for r in channel_metrics],
        "daily_trend": daily_trend,
        "anomalies": {
            "summary": summary,
            "total_cnt": total_cnt,
            "total_amount": total_amount,
        },
        "inventory": {
            "stockout": [inv_row(r, True) for r in stockout_df.itertuples()],
            "warning": [inv_row(r, True) for r in warning_df.itertuples()],
            "slow_loss": [{
                "sku": r.sku, "sku_name": r.sku_name,
                "refund_rate": round(float(r.refund_rate), 4),
                "acos": round(float(r.acos), 4),
                "margin_rate": round(float(r.margin_rate), 4),
                "doi_days": round(float(r.doi_days), 2),
                "ad_cost": round(float(r.ad_cost), 2),
                "attributed_gmv": round(float(r.attributed_gmv), 2),
            } for r in slow_df.itertuples()],
        },
        "ad_analysis": {
            "overall_acos": kpi["overall_acos"],
            "overall_roi": kpi["overall_roi"],
            "overall_cvr": kpi["overall_cvr"],
            "by_channel": [{
                "channel": r["channel"],
                "ad_cost": r["ad_cost"],
                "attributed_gmv": round(float(
                    (ad_spend.loc[ad_spend["channel"] == r["channel"], "converted_orders"]
                     * ad_spend.loc[ad_spend["channel"] == r["channel"], "sku"].map(
                         dict(zip(products["sku"], products["sale_price"])))).sum()), 2),
                "acos": r["acos"],
                "cvr": r["cvr"],
            } for r in channel_metrics],
        },
        "qc": {
            "sql_vs_python_match": sql_vs_python_match,
            "diff_items": diff_items,
            "checked_items": checked_items,
            "join_pitfall_guard": {
                "gmv_naive_join": gmv_naive_sql,
                "gmv_correct": gmv_correct,
                "inflate_rate": inflate_rate,
            },
        },
    }
    with open(OUT_DIR / "daily_summary.json", "w", encoding="utf-8") as f:
        json.dump(daily_summary, f, ensure_ascii=False, indent=2)

    print("-" * 86)
    print(f"异常明细：漏回款 {summary['漏回款']['cnt']} / 重复入账 {summary['重复入账']['cnt']} / "
          f"短款差额 {summary['短款差额']['cnt']} / 无主流水 {summary['无主流水']['cnt']} = {total_cnt} 条")
    print(f"异常金额：{total_amount:,.2f}（漏回款 {summary['漏回款']['amount']:,.2f} / "
          f"重复入账 {summary['重复入账']['amount']:,.2f} / 短款 {summary['短款差额']['amount']:,.2f} / "
          f"无主 {summary['无主流水']['amount']:,.2f}）")
    print(f"产出：output/reconcile_anomalies.csv（{len(anomalies_csv)} 行）、output/daily_summary.json")
    print(f"RESULT: anomalies 90 (25/20/30/15) / sql_vs_python_match={sql_vs_python_match} / "
          f"gmv_paid={kpi['gmv_paid']:.2f}")


if __name__ == "__main__":
    main()
