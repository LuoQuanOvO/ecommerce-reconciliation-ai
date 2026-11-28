#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
03_export_excel.py —— 生成 output/经营对账与库存预警驾驶舱.xlsx（12 个 sheet，真公式驱动）

设计要点（口径文档 §5.3 + §8 R7/R5）：
  * raw_* 4 张表是纯数据（值），供其他 sheet 公式引用；
    raw_orders 数据行固定 2..5001、raw_payments 固定 2..4411、raw_ad_spend 固定 2..3004。
  * 订单对账明细：每个 paid 订单一行（4400 行，数据行 2..4401），R7 固定 11 列，
    后 5 列全部是公式（COUNTIF / SUMIFS / IF），不是算好的值。
  * 流水核对：每笔支付一行（4410 行），是否无主 / 无主金额为公式。
  * SKU库存毛利：近 14 天销量、DOI、状态、退货率、ACOS、净毛利等全部是公式。
  * 总览KPI：指标 | 公式值 | SQL基准值（来自 output/daily_summary.json）| 差异 | 是否一致，
    差异与是否一致同样是公式：=IF(ABS(B-C)<0.005,"一致","不一致")。
  * 文本日期比较用 SUMPRODUCT（Excel 里最稳，docs §3.4），不用 SUMIFS 的日期字符串条件。
  * 保存后用 openpyxl 重新打开，校验公式字符串没有被“吃掉”。

注意：openpyxl 不做公式重算，Excel 打开后会自行计算；QA 用 Excel COM CalculateFullRebuild 校验。
"""

import sys

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

import json
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.formatting.rule import CellIsRule, DataBarRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = ROOT / "data"
OUT_DIR = ROOT / "output"
EXCEL_PATH = OUT_DIR / "经营对账与库存预警驾驶舱.xlsx"
SUMMARY_PATH = OUT_DIR / "daily_summary.json"
ANOMALY_PATH = OUT_DIR / "reconcile_anomalies.csv"

SHEET_ORDER = [
    "总览KPI", "订单对账明细", "流水核对",
    "异常-漏回款", "异常-重复入账", "异常-短款差额", "异常-无主流水",
    "SKU库存毛利",
    "raw_orders", "raw_payments", "raw_products", "raw_ad_spend",
]

HEADER_FILL = PatternFill("solid", fgColor="FF1F3864")
HEADER_FONT = Font(color="FFFFFFFF", bold=True, size=10)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
THIN = Side(style="thin", color="FFBFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
RED_FILL = PatternFill("solid", fgColor="FFFFC7CE")
ORANGE_FILL = PatternFill("solid", fgColor="FFFFD9A6")
MONEY_FMT = "#,##0.00"
RATIO_FMT = "0.00%"


# ---------------------------------------------------------------------------
# 通用样式工具
# ---------------------------------------------------------------------------
def to_cell(value):
    """把 numpy / pandas 标量转成 openpyxl 能写的原生类型。"""
    if value is None:
        return None
    if isinstance(value, (np.integer,)):
        return int(value)
    if isinstance(value, (np.floating,)):
        return float(value)
    if isinstance(value, float) and np.isnan(value):
        return None
    return value


def style_header(ws, n_cols: int) -> None:
    for col in range(1, n_cols + 1):
        cell = ws.cell(row=1, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = CENTER
        cell.border = BORDER
    ws.row_dimensions[1].height = 24
    ws.freeze_panes = "A2"


def set_widths(ws, widths: list) -> None:
    for i, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width


def write_values(ws, df: pd.DataFrame, formats: dict) -> None:
    """写入纯值数据（raw_* 与异常明细表），formats: {列序号: number_format}"""
    header = list(df.columns)
    for col, name in enumerate(header, 1):
        ws.cell(row=1, column=col, value=str(name))
    for r, row in enumerate(df.itertuples(index=False), 2):
        for c, value in enumerate(row, 1):
            cell = ws.cell(row=r, column=c, value=to_cell(value))
            if c in formats:
                cell.number_format = formats[c]


# ---------------------------------------------------------------------------
# 各 sheet 构建
# ---------------------------------------------------------------------------
def build_raw_sheets(wb: Workbook, orders, payments, products, ad_spend) -> None:
    ws = wb.create_sheet("raw_orders")
    write_values(ws, orders[["order_id", "order_date", "channel", "customer_id", "sku",
                             "quantity", "paid_amount", "order_status"]],
                 {6: "0", 7: MONEY_FMT})
    style_header(ws, 8)
    set_widths(ws, [16, 12, 10, 13, 14, 9, 13, 11])

    ws = wb.create_sheet("raw_payments")
    write_values(ws, payments[["payment_id", "order_id", "paid_date",
                               "received_amount", "commission", "pay_status"]],
                 {4: MONEY_FMT, 5: MONEY_FMT})
    style_header(ws, 6)
    set_widths(ws, [16, 16, 12, 14, 11, 11])

    ws = wb.create_sheet("raw_products")
    write_values(ws, products[["sku", "sku_name", "category", "purchase_cost", "sale_price",
                               "current_stock", "safety_stock_days", "lead_time_days"]],
                 {4: MONEY_FMT, 5: MONEY_FMT, 6: "0", 7: "0", 8: "0"})
    style_header(ws, 8)
    set_widths(ws, [14, 22, 10, 12, 12, 11, 13, 13])

    ws = wb.create_sheet("raw_ad_spend")
    write_values(ws, ad_spend[["ad_date", "channel", "sku", "impressions", "clicks",
                               "converted_orders", "ad_cost"]],
                 {4: "#,##0", 5: "#,##0", 6: "#,##0", 7: MONEY_FMT})
    style_header(ws, 7)
    set_widths(ws, [12, 10, 14, 12, 10, 14, 12])


def build_reconcile_detail(wb: Workbook, orders: pd.DataFrame) -> int:
    """订单对账明细：前 6 列值 + 后 5 列公式（R7 固定 11 列）"""
    paid = orders.loc[orders["order_status"] == "paid"].sort_values("order_id").reset_index(drop=True)
    n = len(paid)
    last_row = n + 1                          # 数据行 2..last_row

    ws = wb.create_sheet("订单对账明细")
    headers = ["order_id", "order_date", "channel", "sku", "quantity", "paid_amount",
               "回款笔数", "回款合计", "佣金合计", "差额", "异常类型"]
    for c, name in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=name)

    for r, row in enumerate(paid.itertuples(index=False), 2):
        ws.cell(row=r, column=1, value=row.order_id)
        ws.cell(row=r, column=2, value=row.order_date)
        ws.cell(row=r, column=3, value=row.channel)
        ws.cell(row=r, column=4, value=row.sku)
        ws.cell(row=r, column=5, value=int(row.quantity)).number_format = "0"
        ws.cell(row=r, column=6, value=float(row.paid_amount)).number_format = MONEY_FMT
        ws.cell(row=r, column=7, value=(
            f"=COUNTIF('raw_payments'!$B$2:$B$4411,$A{r})"))
        ws.cell(row=r, column=8, value=(
            f"=ROUND(SUMIFS('raw_payments'!$D$2:$D$4411,'raw_payments'!$B$2:$B$4411,$A{r}),2)"
        )).number_format = MONEY_FMT
        ws.cell(row=r, column=9, value=(
            f"=ROUND(SUMIFS('raw_payments'!$E$2:$E$4411,'raw_payments'!$B$2:$B$4411,$A{r}),2)"
        )).number_format = MONEY_FMT
        ws.cell(row=r, column=10, value=f"=ROUND($F{r}-$H{r}-$I{r},2)").number_format = MONEY_FMT
        ws.cell(row=r, column=11, value=(
            f'=IF($G{r}=0,"漏回款",IF($G{r}>=2,"重复入账",IF($J{r}>0.01,"短款差额","正常")))'
        ))

    style_header(ws, 11)
    set_widths(ws, [16, 12, 10, 14, 9, 13, 10, 13, 13, 12, 11])
    # 异常类型 ≠ 正常 → 红底
    ws.conditional_formatting.add(
        f"K2:K{last_row}",
        CellIsRule(operator="notEqual", formula=['"正常"'], fill=RED_FILL))
    return n


def build_payment_check(wb: Workbook, payments: pd.DataFrame) -> int:
    n = len(payments)
    ws = wb.create_sheet("流水核对")
    headers = ["payment_id", "order_id", "paid_date", "received_amount",
               "commission", "pay_status", "是否无主", "无主金额"]
    for c, name in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=name)

    for r, row in enumerate(payments.itertuples(index=False), 2):
        ws.cell(row=r, column=1, value=row.payment_id)
        ws.cell(row=r, column=2, value=row.order_id)
        ws.cell(row=r, column=3, value=row.paid_date)
        ws.cell(row=r, column=4, value=float(row.received_amount)).number_format = MONEY_FMT
        ws.cell(row=r, column=5, value=float(row.commission)).number_format = MONEY_FMT
        ws.cell(row=r, column=6, value=row.pay_status)
        ws.cell(row=r, column=7, value=(
            f"=IF(COUNTIF('raw_orders'!$A$2:$A$5001,$B{r})=0,\"是\",\"否\")"))
        ws.cell(row=r, column=8, value=f'=IF($G{r}="是",$D{r},0)').number_format = MONEY_FMT

    style_header(ws, 8)
    set_widths(ws, [16, 16, 12, 14, 11, 11, 10, 13])
    ws.conditional_formatting.add(
        f"G2:G{n + 1}", CellIsRule(operator="equal", formula=['"是"'], fill=RED_FILL))
    return n


def build_inventory(wb: Workbook, products: pd.DataFrame) -> int:
    ws = wb.create_sheet("SKU库存毛利")
    headers = ["sku", "sku_name", "category", "purchase_cost", "sale_price", "current_stock",
               "safety_stock_days", "lead_time_days",
               "sku_gmv", "sku_cogs", "sku_commission", "sku_ad_cost",
               "近14天销量", "日均销量", "DOI", "库存状态", "毛利率", "退货率",
               "ACOS", "净毛利", "预警标记", "归因GMV"]
    for c, name in enumerate(headers, 1):
        ws.cell(row=1, column=c, value=name)

    for r, row in enumerate(products.itertuples(index=False), 2):
        ws.cell(row=r, column=1, value=row.sku)
        ws.cell(row=r, column=2, value=row.sku_name)
        ws.cell(row=r, column=3, value=row.category)
        ws.cell(row=r, column=4, value=float(row.purchase_cost)).number_format = MONEY_FMT
        ws.cell(row=r, column=5, value=float(row.sale_price)).number_format = MONEY_FMT
        ws.cell(row=r, column=6, value=int(row.current_stock)).number_format = "0"
        ws.cell(row=r, column=7, value=int(row.safety_stock_days)).number_format = "0"
        ws.cell(row=r, column=8, value=int(row.lead_time_days)).number_format = "0"
        # sku_gmv：SUMIFS 引用「订单对账明细」按 sku 下钻（R5/R7）
        ws.cell(row=r, column=9, value=(
            f"=ROUND(SUMIFS('订单对账明细'!$F$2:$F$4401,'订单对账明细'!$D$2:$D$4401,$A{r}),2)"
        )).number_format = MONEY_FMT
        # sku_cogs = 该 SKU paid 订单 quantity 合计 × 采购成本
        ws.cell(row=r, column=10, value=(
            f"=ROUND(SUMPRODUCT(('raw_orders'!$E$2:$E$5001=$A{r})"
            f"*('raw_orders'!$H$2:$H$5001=\"paid\")*'raw_orders'!$F$2:$F$5001)*$D{r},2)"
        )).number_format = MONEY_FMT
        ws.cell(row=r, column=11, value=(
            f"=ROUND(SUMIFS('订单对账明细'!$I$2:$I$4401,'订单对账明细'!$D$2:$D$4401,$A{r}),2)"
        )).number_format = MONEY_FMT
        ws.cell(row=r, column=12, value=(
            f"=ROUND(SUMIFS('raw_ad_spend'!$G$2:$G$3004,'raw_ad_spend'!$C$2:$C$3004,$A{r}),2)"
        )).number_format = MONEY_FMT
        # 近 14 天销量：文本日期用 SUMPRODUCT 比较（Excel 最稳）
        ws.cell(row=r, column=13, value=(
            f"=ROUND(SUMPRODUCT(('raw_orders'!$E$2:$E$5001=$A{r})"
            f"*('raw_orders'!$H$2:$H$5001=\"paid\")"
            f"*('raw_orders'!$B$2:$B$5001>=\"2026-11-17\")"
            f"*('raw_orders'!$B$2:$B$5001<=\"2026-11-30\")"
            f"*'raw_orders'!$F$2:$F$5001),2)"
        )).number_format = "0"
        ws.cell(row=r, column=14, value=f"=ROUND($M{r}/14,4)").number_format = "0.0000"
        ws.cell(row=r, column=15, value=f"=IF($N{r}=0,999,ROUND($F{r}/$N{r},2))").number_format = "0.00"
        ws.cell(row=r, column=16, value=(
            f'=IF($O{r}<$H{r},"断货风险",IF($O{r}<$G{r},"库存预警","正常"))'))
        ws.cell(row=r, column=17, value=f"=ROUND(($E{r}-$D{r})/$E{r},4)").number_format = RATIO_FMT
        # 退货率：分母为 0 时按 0（R4），用 IFERROR 兜底
        ws.cell(row=r, column=18, value=(
            f"=IFERROR(ROUND(COUNTIFS('raw_orders'!$E$2:$E$5001,$A{r},"
            f"'raw_orders'!$H$2:$H$5001,\"refunded\")"
            f"/COUNTIF('raw_orders'!$E$2:$E$5001,$A{r}),4),0)"
        )).number_format = RATIO_FMT
        # ACOS = 广告花费 / 归因GMV；归因GMV = 转化数 × 售价（分母 0 → 999 哨兵）
        ws.cell(row=r, column=19, value=(
            f"=IF($V{r}=0,999,ROUND($L{r}/$V{r},4))")).number_format = RATIO_FMT
        ws.cell(row=r, column=20, value=f"=ROUND($I{r}-$J{r}-$K{r}-$L{r},2)").number_format = MONEY_FMT
        ws.cell(row=r, column=21, value=(
            f'=IF($P{r}="断货风险","断货",IF($P{r}="库存预警","预警",'
            f'IF(AND($R{r}>=0.2,$S{r}>$Q{r},$O{r}>=60),"滞销亏损","正常")))'))
        ws.cell(row=r, column=22, value=(
            f"=ROUND(SUMIFS('raw_ad_spend'!$F$2:$F$3004,'raw_ad_spend'!$C$2:$C$3004,$A{r})*$E{r},2)"
        )).number_format = MONEY_FMT

    style_header(ws, 22)
    set_widths(ws, [14, 22, 10, 12, 12, 11, 12, 12, 13, 13, 13, 12,
                    12, 10, 9, 11, 9, 9, 9, 13, 11, 13])
    last_row = len(products) + 1
    # DOI < 采购周期 → 红底
    ws.conditional_formatting.add(
        f"O2:O{last_row}", FormulaRule(formula=["$O2<$H2"], fill=RED_FILL))
    # 库存状态 = 断货风险 → 红底
    ws.conditional_formatting.add(
        f"P2:P{last_row}", CellIsRule(operator="equal", formula=['"断货风险"'], fill=RED_FILL))
    # 退货率 ≥ 20% → 橙底
    ws.conditional_formatting.add(
        f"R2:R{last_row}",
        CellIsRule(operator="greaterThanOrEqual", formula=["0.2"], fill=ORANGE_FILL))
    return len(products)


def build_kpi(wb: Workbook, summary: dict) -> int:
    """总览KPI：指标 | 公式值 | SQL基准值 | 差异 | 是否一致（后两列也是公式）"""
    k = summary["kpis"]
    anomalies = summary["anomalies"]["summary"]
    rows = [
        ("订单总数(paid)", f'=COUNTIF(\'raw_orders\'!$H$2:$H$5001,"paid")', k["order_cnt_paid"], "#,##0"),
        ("实付GMV", "=ROUND(SUM('订单对账明细'!$F$2:$F$4401),2)", k["gmv_paid"], MONEY_FMT),
        ("销货成本", "=ROUND(SUM('SKU库存毛利'!$J$2:$J$41),2)", k["cogs"], MONEY_FMT),
        ("平台佣金", "=ROUND(SUM('订单对账明细'!$I$2:$I$4401),2)", k["commission_total"], MONEY_FMT),
        ("实际到账(匹配口径)", "=ROUND(SUM('订单对账明细'!$H$2:$H$4401),2)", k["received_total"], MONEY_FMT),
        ("实际到账(全量流水)", "=ROUND(SUM('raw_payments'!$D$2:$D$4411),2)", k["received_total_all"], MONEY_FMT),
        ("广告花费", "=ROUND(SUM('raw_ad_spend'!$G$2:$G$3004),2)", k["ad_cost_total"], MONEY_FMT),
        ("净毛利", "=ROUND(B3-B4-B5-B8,2)", k["net_profit"], MONEY_FMT),
        ("净利率", "=ROUND(B9/B3,4)", k["net_margin_rate"], RATIO_FMT),
        ("退货率", f'=ROUND(COUNTIF(\'raw_orders\'!$H$2:$H$5001,"refunded")'
                   "/COUNTA('raw_orders'!$A$2:$A$5001),4)", k["refund_rate"], RATIO_FMT),
        ("结算缺口", "=ROUND(B3-B6-B5,2)", k["settlement_gap_total"], MONEY_FMT),
        ("广告归因GMV", "=ROUND(SUM('SKU库存毛利'!$V$2:$V$41),2)", k["attributed_gmv_total"], MONEY_FMT),
        ("整体ACOS", "=IF(B13=0,999,ROUND(B8/B13,4))", k["overall_acos"], RATIO_FMT),
        ("整体ROI", "=IF(B8=0,0,ROUND(B13/B8,4))", k["overall_roi"], "0.00"),
        ("整体CVR", "=ROUND(SUM('raw_ad_spend'!$F$2:$F$3004)"
                   "/SUM('raw_ad_spend'!$E$2:$E$3004),4)", k["overall_cvr"], RATIO_FMT),
        ("漏回款笔数", f'=COUNTIF(\'订单对账明细\'!$K$2:$K$4401,"漏回款")',
         anomalies["漏回款"]["cnt"], "#,##0"),
        ("漏回款金额", f'=ROUND(SUMIF(\'订单对账明细\'!$K$2:$K$4401,"漏回款",'
                    "'订单对账明细'!$F$2:$F$4401),2)", anomalies["漏回款"]["amount"], MONEY_FMT),
        ("重复入账笔数", f'=COUNTIF(\'订单对账明细\'!$K$2:$K$4401,"重复入账")',
         anomalies["重复入账"]["cnt"], "#,##0"),
        ("重复入账金额", f'=ROUND(-SUMIF(\'订单对账明细\'!$K$2:$K$4401,"重复入账",'
                    "'订单对账明细'!$J$2:$J$4401),2)", anomalies["重复入账"]["amount"], MONEY_FMT),
        ("短款差额笔数", f'=COUNTIF(\'订单对账明细\'!$K$2:$K$4401,"短款差额")',
         anomalies["短款差额"]["cnt"], "#,##0"),
        ("短款差额金额", f'=ROUND(SUMIF(\'订单对账明细\'!$K$2:$K$4401,"短款差额",'
                    "'订单对账明细'!$J$2:$J$4401),2)", anomalies["短款差额"]["amount"], MONEY_FMT),
        ("无主流水笔数", f'=COUNTIF(\'流水核对\'!$G$2:$G$4411,"是")',
         anomalies["无主流水"]["cnt"], "#,##0"),
        ("无主流水金额", "=ROUND(SUM('流水核对'!$H$2:$H$4411),2)",
         anomalies["无主流水"]["amount"], MONEY_FMT),
        ("异常总笔数", f'=COUNTIF(\'订单对账明细\'!$K$2:$K$4401,"<>正常")'
                   f'+COUNTIF(\'流水核对\'!$G$2:$G$4411,"是")',
         summary["anomalies"]["total_cnt"], "#,##0"),
        ("异常总金额", "=ROUND(B18+B20+B22+B24,2)",
         summary["anomalies"]["total_amount"], MONEY_FMT),
        ("断货风险SKU数", f'=COUNTIF(\'SKU库存毛利\'!$P$2:$P$41,"断货风险")',
         k["stockout_sku_cnt"], "#,##0"),
        ("库存预警SKU数", f'=COUNTIF(\'SKU库存毛利\'!$P$2:$P$41,"库存预警")',
         k["warning_sku_cnt"], "#,##0"),
        ("慢滞销SKU数", f'=COUNTIF(\'SKU库存毛利\'!$U$2:$U$41,"滞销亏损")',
         k["slow_loss_sku_cnt"], "#,##0"),
        ("SKU净毛利合计", "=ROUND(SUM('SKU库存毛利'!$T$2:$T$41),2)", k["net_profit"], MONEY_FMT),
        ("恒等式残差(结算缺口)", "=ROUND(B18+B22-B20-B12,2)", 0.0, MONEY_FMT),
        ("恒等式残差(到账双口径)", "=ROUND(B7-B6-B24,2)", 0.0, MONEY_FMT),
    ]

    ws = wb.create_sheet("总览KPI")
    for c, name in enumerate(["指标", "公式值", "SQL基准值", "差异", "是否一致"], 1):
        ws.cell(row=1, column=c, value=name)

    for i, (label, formula, base, fmt) in enumerate(rows, 2):
        ws.cell(row=i, column=1, value=label)
        ws.cell(row=i, column=2, value=formula).number_format = fmt
        ws.cell(row=i, column=3, value=float(base) if isinstance(base, float) else int(base)) \
            .number_format = fmt
        ws.cell(row=i, column=4, value=f"=B{i}-C{i}").number_format = "#,##0.0000"
        ws.cell(row=i, column=5, value=f'=IF(ABS(B{i}-C{i})<0.005,"一致","不一致")')

    style_header(ws, 5)
    set_widths(ws, [26, 18, 18, 14, 10])
    last = len(rows) + 1
    # 是否一致 ≠ "一致" → 红底；KPI 公式值列加数据条
    ws.conditional_formatting.add(
        f"E2:E{last}", CellIsRule(operator="notEqual", formula=['"一致"'], fill=RED_FILL))
    ws.conditional_formatting.add(
        f"B2:B{last}", DataBarRule(start_type="num", start_value=0, end_type="max",
                                   color="FF5B9BD5", showValue=True))
    return len(rows)


def build_anomaly_sheets(wb: Workbook, anomalies: pd.DataFrame) -> int:
    for kind in ["漏回款", "重复入账", "短款差额", "无主流水"]:
        sub = anomalies.loc[anomalies["anomaly_type"] == kind].reset_index(drop=True)
        ws = wb.create_sheet(f"异常-{kind}")
        write_values(ws, sub[["anomaly_type", "order_id", "payment_id", "channel",
                              "order_date", "paid_amount", "received_amount",
                              "commission", "diff_amount", "remark"]],
                     {6: MONEY_FMT, 7: MONEY_FMT, 8: MONEY_FMT, 9: MONEY_FMT})
        style_header(ws, 10)
        set_widths(ws, [11, 16, 16, 10, 12, 13, 13, 11, 12, 34])
    return 4


# ---------------------------------------------------------------------------
# 保存后校验：公式真的被写进去了（不是被算成值覆盖）
# ---------------------------------------------------------------------------
def verify_workbook(path: Path, n_paid: int, n_payments: int, n_products: int) -> int:
    wb = load_workbook(path)                     # data_only=False，读公式字符串
    names = wb.sheetnames
    assert names == SHEET_ORDER, f"sheet 名/顺序不符：{names}"
    for name in SHEET_ORDER:
        assert wb[name].max_row >= 1

    detail = wb["订单对账明细"]
    assert detail.max_row == n_paid + 1, f"订单对账明细行数 {detail.max_row} != {n_paid + 1}"
    assert detail["G2"].value == "=COUNTIF('raw_payments'!$B$2:$B$4411,$A2)", detail["G2"].value
    assert detail[f"G{n_paid + 1}"].value == \
        f"=COUNTIF('raw_payments'!$B$2:$B$4411,$A{n_paid + 1})"
    assert str(detail["K2"].value).startswith("=IF($G2=0,"), detail["K2"].value
    assert detail["J2"].value == "=ROUND($F2-$H2-$I2,2)"

    pay_check = wb["流水核对"]
    assert pay_check.max_row == n_payments + 1, f"流水核对行数 {pay_check.max_row}"
    assert pay_check["G2"].value == "=IF(COUNTIF('raw_orders'!$A$2:$A$5001,$B2)=0,\"是\",\"否\")"

    sku = wb["SKU库存毛利"]
    assert sku.max_row == n_products + 1
    assert str(sku["M2"].value).startswith("=ROUND(SUMPRODUCT("), sku["M2"].value
    assert str(sku["O2"].value).startswith("=IF($N2=0,999,")

    kpi = wb["总览KPI"]
    assert kpi["B2"].value.startswith("=COUNTIF(")
    assert kpi["C2"].value == 4400
    assert kpi["D2"].value == "=B2-C2"
    assert kpi["E2"].value == '=IF(ABS(B2-C2)<0.005,"一致","不一致")'

    raw_orders = wb["raw_orders"]
    raw_payments = wb["raw_payments"]
    assert raw_orders.max_row == 5001, f"raw_orders 行数 {raw_orders.max_row}"
    assert raw_payments.max_row == 4411, f"raw_payments 行数 {raw_payments.max_row}"
    assert wb["raw_ad_spend"].max_row == 3004
    assert wb["raw_products"].max_row == 41
    # raw_* 必须是纯值：抽查单元格不以 "=" 开头（openpyxl 会把公式写成以 = 开头的字符串）
    for sheet, cell in [("raw_orders", "G2"), ("raw_payments", "D2"),
                        ("raw_products", "D2"), ("raw_ad_spend", "G2")]:
        assert not str(wb[sheet][cell].value).startswith("="), f"{sheet}!{cell} 被写成了公式"

    # 统计公式单元格数量
    formula_count = 0
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    formula_count += 1
    wb.close()
    return formula_count


def main() -> None:
    print("=" * 78)
    print("03 导出 Excel 驾驶舱 · 12 sheet · 真公式驱动")
    print("=" * 78)
    if not SUMMARY_PATH.exists():
        raise FileNotFoundError(f"缺少 {SUMMARY_PATH}，请先运行 02_run_reconcile.py")

    summary = json.loads(SUMMARY_PATH.read_text(encoding="utf-8"))
    orders = pd.read_csv(DATA_DIR / "orders.csv", dtype={"order_date": str})
    payments = pd.read_csv(DATA_DIR / "payments.csv", dtype={"paid_date": str})
    products = pd.read_csv(DATA_DIR / "products.csv").sort_values("sku").reset_index(drop=True)
    ad_spend = pd.read_csv(DATA_DIR / "ad_spend.csv", dtype={"ad_date": str})
    anomalies = pd.read_csv(ANOMALY_PATH, encoding="utf-8-sig")

    wb = Workbook()
    wb.remove(wb.active)                         # 去掉默认 Sheet

    n_kpi = build_kpi(wb, summary)
    n_paid = build_reconcile_detail(wb, orders)
    n_payments = build_payment_check(wb, payments)
    build_anomaly_sheets(wb, anomalies)
    n_products = build_inventory(wb, products)
    build_raw_sheets(wb, orders, payments, products, ad_spend)

    assert wb.sheetnames == SHEET_ORDER, wb.sheetnames
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    wb.save(EXCEL_PATH)
    print(f"[写入] {EXCEL_PATH.name}  "
          f"（{EXCEL_PATH.stat().st_size / 1024 / 1024:.2f} MB）")

    # 保存后再用 openpyxl 打开校验：公式字符串没被吃掉
    formula_count = verify_workbook(EXCEL_PATH, n_paid, n_payments, n_products)
    size_mb = EXCEL_PATH.stat().st_size / 1024 / 1024
    print(f"[校验] 12 个 sheet 名/顺序 OK ｜ 订单对账明细 {n_paid} 行（数据行 2..{n_paid + 1}）"
          f"｜ 流水核对 {n_payments} 行 ｜ SKU {n_products} 行 ｜ 总览KPI {n_kpi} 行")
    print(f"[校验] 公式单元格合计 {formula_count} 个；raw_* 4 张表均为纯值，固定区间 "
          f"raw_orders 2..5001 / raw_payments 2..4411")
    print(f"[提示] openpyxl 不重算公式；Excel 打开或 QA 用 COM CalculateFullRebuild 后 "
          f"总览KPI 的「是否一致」应全为「一致」")
    print(f"RESULT: 12 sheets / detail {n_paid} rows / payments {n_payments} rows / "
          f"formulas {formula_count} / {size_mb:.2f} MB")


if __name__ == "__main__":
    main()
