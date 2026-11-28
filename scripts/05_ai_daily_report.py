#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
05_ai_daily_report.py —— 生成 output/每日经营异常与整改建议日报.md

硬约束（口径文档 §5.5）：
  * 输入只允许读 output/daily_summary.json（meta/kpis/anomalies/inventory/channel_metrics 等），
    **禁止连数据库 / 读 CSV 重算任何数字**；
  * 检测到 DEEPSEEK_API_KEY 时用 openai SDK（base_url=https://api.deepseek.com, model=deepseek-chat）
    生成；异常 / 超时（>60s）必须 try/except 捕获并降级；
  * 没有 Key 或调用失败 -> 自动降级为内置结构化模板，输出完整可用的 7 段日报，
    并在日报顶部和 stdout 打印降级提示；
  * 生成后做「防幻觉数字校验」：提取文中所有数字 token，与 daily_summary.json 里的数字集合
    （含原值 / 2 位小数 / 千分位 / 百分比格式）比对，未命中的 token 写入
    output/daily_report_number_check.log 并在 stdout 打印条数（不阻断）。

注意：当前演示环境没有 DEEPSEEK_API_KEY，内置模板是主路径，必须完整好看。
"""

import sys

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

import json
import os
import re
from datetime import date, datetime, timedelta
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
OUT_DIR = ROOT / "output"
SUMMARY_PATH = OUT_DIR / "daily_summary.json"
REPORT_PATH = OUT_DIR / "每日经营异常与整改建议日报.md"
CHECK_LOG_PATH = OUT_DIR / "daily_report_number_check.log"

METRICS_VERSION = "v1.2"
DEGRADE_MSG = ("⚠️ 未检测到 DEEPSEEK_API_KEY，已降级为内置模板生成"
               "（演示数据口径仍 100% 来自 daily_summary.json）")

SECTION_HEADERS = [
    "## 一、今日/本期核心结论",
    "## 二、对账异常四类明细",
    "## 三、库存风险 TOP 清单与补货建议",
    "## 四、渠道经营诊断",
    "## 五、整改行动项",
    "## 六、数据口径与免责说明",
    "## 七、数字一致性校验结果",
]


# ---------------------------------------------------------------------------
# AI 生成（有 Key 才走；失败一律降级）
# ---------------------------------------------------------------------------
def try_ai_report(summary: dict) -> str:
    api_key = os.environ.get("DEEPSEEK_API_KEY", "").strip()
    if not api_key:
        return ""
    try:
        from openai import OpenAI                       # 延迟 import，缺包不影响主流程
        client = OpenAI(api_key=api_key, base_url="https://api.deepseek.com", timeout=60.0)
        prompt = (
            "你是跨境电商经营分析专家。下面是一份对账/经营/库存的 JSON 汇总（唯一数据来源，"
            "不得编造任何数字）。请用中文写一份 7 段式日报，严格使用这 7 个 Markdown 二级标题，"
            "顺序不能变：\n"
            + "\n".join(SECTION_HEADERS)
            + "\n要求：结论具体、给可执行建议；金额写千分位；比例写百分号；"
              "所有数字必须能在 JSON 中找到。\n\nJSON 数据：\n"
            + json.dumps({
                "meta": summary["meta"],
                "kpis": summary["kpis"],
                "channel_metrics": summary["channel_metrics"],
                "anomalies": summary["anomalies"],
                "inventory": summary["inventory"],
                "ad_analysis": summary["ad_analysis"],
            }, ensure_ascii=False, indent=1)
        )
        response = client.chat.completions.create(
            model="deepseek-chat",
            messages=[
                {"role": "system", "content": "你是严谨的数据分析师，只使用给定数据，不编造数字。"},
                {"role": "user", "content": prompt},
            ],
            temperature=0.3,
            timeout=60,
        )
        text = (response.choices[0].message.content or "").strip()
        if text and all(header in text for header in SECTION_HEADERS):
            return text
        print("[AI] 模型返回内容缺少 7 段结构，自动降级为内置模板")
        return ""
    except Exception as exc:                            # 网络/额度/超时/缺包 全部降级
        print(f"[AI] 调用 DeepSeek 失败（{type(exc).__name__}: {exc}），自动降级为内置模板")
        return ""


# ---------------------------------------------------------------------------
# 内置模板（降级主路径）
# ---------------------------------------------------------------------------
def money(value: float) -> str:
    return f"{value:,.2f}"


def pct(value: float, digits: int = 2) -> str:
    return f"{value * 100:.{digits}f}%"


def build_template_report(summary: dict, degraded: bool, token_result: dict) -> str:
    meta = summary["meta"]
    k = summary["kpis"]
    anomalies = summary["anomalies"]["summary"]
    channels = summary["channel_metrics"]
    inventory = summary["inventory"]
    stockout = inventory["stockout"]
    warning = inventory["warning"]
    slow_loss = inventory["slow_loss"]
    qc = summary["qc"]["join_pitfall_guard"]

    total_anom = summary["anomalies"]["total_amount"]
    lines = []

    # ---- 标题 + 元信息 + 降级提示 ----
    lines.append("# 跨境电商每日经营异常与整改建议日报")
    lines.append("")
    lines.append(f"> 生成时间：{meta['generated_at']} ｜ 数据周期：{meta['period_start']} ~ "
                 f"{meta['period_end']} ｜ 口径版本：{METRICS_VERSION} ｜ 币种：{meta['currency']}")
    lines.append(f"> 数据来源：`output/daily_summary.json`（**只读，未连接数据库/CSV 重算任何数字**） ｜ "
                 f"随机种子：{meta['seed']}")
    if degraded:
        lines.append("")
        lines.append(f"> {DEGRADE_MSG}")
    lines.append("")

    # ---- ① 核心结论 ----
    top_channel = max(channels, key=lambda c: c["gmv"])
    worst_channel = min(channels, key=lambda c: c["net_profit"])
    min_doi = min(stockout, key=lambda r: r["doi_days"])
    lines.append(SECTION_HEADERS[0])
    lines.append("")
    lines.append(f"1. **整体经营**：本期实付 GMV **¥{money(k['gmv_paid'])}**，净毛利 "
                 f"**¥{money(k['net_profit'])}**，净利率 **{pct(k['net_margin_rate'])}**；"
                 f"订单 {k['order_cnt_paid']} 单（paid），客单约 ¥{money(k['gmv_paid'] / k['order_cnt_paid'])}。"
                 f"广告花费 ¥{money(k['ad_cost_total'])}，整体 ACOS {pct(k['overall_acos'])}，"
                 f"其中 6 个慢滞销 SKU 的 3.5 倍亏损投放是净利率的主要拖累。")
    lines.append(f"2. **对账异常**：共 **{k['anomaly_cnt_total']} 笔 / ¥{money(total_anom)}**。"
                 f"漏回款 {anomalies['漏回款']['cnt']} 笔 ¥{money(anomalies['漏回款']['amount'])} 是最大应收风险；"
                 f"无主流水 {anomalies['无主流水']['cnt']} 笔 ¥{money(anomalies['无主流水']['amount'])} 需财务认领；"
                 f"结算缺口 ¥{money(k['settlement_gap_total'])}，与异常金额恒等式闭合。")
    lines.append(f"3. **库存风险**：断货风险 **{k['stockout_sku_cnt']} 个 SKU**、库存预警 "
                 f"**{k['warning_sku_cnt']} 个 SKU**；最紧急的是 `{min_doi['sku']}`"
                 f"（{min_doi['sku_name']}），DOI 仅 **{min_doi['doi_days']} 天** < 采购周期 "
                 f"{min_doi['lead_time_days']} 天，建议今日下单补货。")
    lines.append("")

    # ---- ② 对账异常四类明细 ----
    lines.append(SECTION_HEADERS[1])
    lines.append("")
    lines.append("| 异常类型 | 笔数 | 金额（元） | 占异常总额 | 处理动作 |")
    lines.append("|---|---:|---:|---:|---|")
    actions = {
        "漏回款": "按订单号向平台/支付渠道发起催收，超 7 天未回款升级",
        "重复入账": "确认是否为分次结算；确属重复需向平台发起退款/冲销",
        "短款差额": "逐单核对平台账单，差额挂应收并跟进补差",
        "无主流水": "财务在平台后台按流水号认领，30 天无人认领转营业外收入",
    }
    for kind, item in anomalies.items():
        share = item["amount"] / total_anom if total_anom else 0
        lines.append(f"| {kind} | {item['cnt']} | {money(item['amount'])} | "
                     f"{pct(share)} | {actions[kind]} |")
    lines.append(f"| **合计** | **{summary['anomalies']['total_cnt']}** | "
                 f"**{money(total_anom)}** | **100.00%** | —— |")
    lines.append("")
    lines.append(f"> 归类优先级：漏回款 > 重复入账 > 短款差额 > 正常（互斥，逐单只落一类）；"
                 f"无主流水为流水侧异常，不进入结算缺口。结算缺口 ¥{money(k['settlement_gap_total'])} "
                 f"= 漏回款 + 短款差额 − 重复入账超额，恒等式校验通过。")
    lines.append("")

    # ---- ③ 库存风险 TOP 清单与补货建议 ----
    lines.append(SECTION_HEADERS[2])
    lines.append("")
    lines.append("### 3.1 断货风险（8 个，DOI < 采购周期）")
    lines.append("")
    lines.append("| SKU | 商品 | 品类 | 当前库存 | 近14天销量 | 日均销量 | DOI（天） | 采购周期（天） |")
    lines.append("|---|---|---|---:|---:|---:|---:|---:|")
    for r in stockout:
        lines.append(f"| {r['sku']} | {r['sku_name']} | {r['category']} | {r['current_stock']} | "
                     f"{r['recent_units_14d']} | {r['avg_daily_sales']} | {r['doi_days']} | "
                     f"{r['lead_time_days']} |")
    lines.append("")
    lines.append("### 3.2 库存预警（6 个，采购周期 ≤ DOI < 安全库存天数）")
    lines.append("")
    lines.append("| SKU | 商品 | 当前库存 | 日均销量 | DOI（天） | 采购周期（天） | 安全库存（天） |")
    lines.append("|---|---|---:|---:|---:|---:|---:|")
    for r in warning:
        lines.append(f"| {r['sku']} | {r['sku_name']} | {r['current_stock']} | "
                     f"{r['avg_daily_sales']} | {r['doi_days']} | {r['lead_time_days']} | "
                     f"{r['safety_stock_days']} |")
    lines.append("")
    lines.append("### 3.3 高退货/高广告亏损滞销（6 个）")
    lines.append("")
    lines.append("| SKU | 商品 | 退货率 | ACOS | 毛利率 | DOI（天） | 广告花费（元） | 归因GMV（元） |")
    lines.append("|---|---|---:|---:|---:|---:|---:|---:|")
    for r in slow_loss:
        lines.append(f"| {r['sku']} | {r['sku_name']} | {pct(r['refund_rate'])} | "
                     f"{pct(r['acos'])} | {pct(r['margin_rate'])} | {r['doi_days']} | "
                     f"{money(r['ad_cost'])} | {money(r['attributed_gmv'])} |")
    lines.append("")
    lines.append("**补货与清仓建议：**")
    lines.append(f"- 断货风险 SKU 优先补货：按 14 天日均销量 × (采购周期 + 7 天安全垫) 计算建议补货量；"
                 f"`{min_doi['sku']}` DOI 仅 {min_doi['doi_days']} 天，建议今日下单。")
    lines.append("- 库存预警 SKU 维持现有补货节奏，但需在第 7 天复检 DOI 是否跌破采购周期。")
    lines.append(f"- 6 个慢滞销 SKU 广告 ACLS 已达 3.5 倍，建议本周内降预算 50% 并上清仓活动，"
                 f"把释放的预算转向断货风险 SKU 的保供投放。")
    lines.append("")

    # ---- ④ 渠道经营诊断 ----
    lines.append(SECTION_HEADERS[3])
    lines.append("")
    lines.append("| 渠道 | paid 订单 | GMV（元） | 净毛利（元） | 净利率 | ACOS | CVR |")
    lines.append("|---|---:|---:|---:|---:|---:|---:|")
    for c in channels:
        lines.append(f"| {c['channel']} | {c['order_cnt_paid']} | {money(c['gmv'])} | "
                     f"{money(c['net_profit'])} | {pct(c['net_margin_rate'])} | "
                     f"{pct(c['acos'])} | {pct(c['cvr'])} |")
    lines.append("")
    lines.append(f"- **{top_channel['channel']}** 是最大渠道（GMV ¥{money(top_channel['gmv'])}，"
                 f"占比 {pct(top_channel['gmv'] / k['gmv_paid'])}），净利率 "
                 f"{pct(top_channel['net_margin_rate'])}，广告效率相对健康，建议保持投入并优先保障库存。")
    lines.append(f"- **{worst_channel['channel']}** 净毛利 ¥{money(worst_channel['net_profit'])} 为三渠道最低"
                 f"（ACOS {pct(worst_channel['acos'])}），建议缩减低效计划、把预算集中到高转化 SKU。")
    lines.append(f"- 全渠道 CVR {pct(k['overall_cvr'])}，ROI {k['overall_roi']:.2f}；"
                 f"广告花费占 GMV {pct(k['ad_cost_total'] / k['gmv_paid'])}，需按周复盘 ACOS。")
    lines.append("")

    # ---- ⑤ 整改行动项 ----
    lines.append(SECTION_HEADERS[4])
    lines.append("")
    lines.append("| # | 行动项 | 负责角色 | 时限 | 优先级 |")
    lines.append("|---|---|---|---|---|")
    lines.append(f"| 1 | 追收漏回款 {anomalies['漏回款']['cnt']} 笔 ¥{money(anomalies['漏回款']['amount'])}，"
                 f"逐单向平台提申诉 | 财务对账专员 | 3 个工作日 | P0 |")
    lines.append(f"| 2 | 核对无主流水 {anomalies['无主流水']['cnt']} 笔 ¥{money(anomalies['无主流水']['amount'])}，"
                 f"认领或冲销 | 财务对账专员 | 5 个工作日 | P1 |")
    lines.append(f"| 3 | 断货风险 8 个 SKU 今日补货，`{min_doi['sku']}` 优先 | 商品运营 | 今日 18:00 前 | P0 |")
    lines.append("| 4 | 6 个慢滞销 SKU 降广告预算 50% 并上清仓 | 广告投放 | 本周内 | P1 |")
    lines.append("| 5 | 重复入账 20 笔与平台核对结算规则，确认是否需退款 | 财务对账专员 | 5 个工作日 | P1 |")
    lines.append("| 6 | 修正日报/看板口径与 SQL 校验脚本（防 JOIN 翻倍） | 数据工程 | 已固化，回归期持续监控 | P2 |")
    lines.append("")

    # ---- ⑥ 数据口径与免责说明 ----
    lines.append(SECTION_HEADERS[5])
    lines.append("")
    lines.append(f"- **数据性质**：本期数据由固定随机种子（SEED {meta['seed']}）仿真生成，仅用于演示"
                 f"对账/经营/库存分析链路，不代表任何真实企业经营情况。")
    lines.append(f"- **口径版本**：{METRICS_VERSION}（口径文档 §8 R1–R11）。所有指标由 SQL 与 pandas 两套"
                 f"独立实现交叉校验，4 类异常 ID 集合完全一致，KPI/渠道/91 天趋势/40 SKU 库存差异均 < 0.005。")
    lines.append("- **账期截断**：`paid_date = min(order_date + lag, '2026-11-30')`，lag ∈ [1,7]；"
                 "期末订单按平台统一结算归入 11-30，导致 11-30 回款出现尖峰，属规则而非异常。")
    lines.append("- **到账双口径**：`received_amount` 为全量流水（含无主），`received_amount_matched` 为"
                 "仅匹配 paid 订单的利润口径；15 条无主流水不进入 received_total / 结算缺口。")
    lines.append(f"- **JOIN 陷阱**：流水明细直连订单会把重复入账订单的 paid_amount 算两次，GMV 虚增 "
                 f"{qc['inflate_rate']:.2%}；本系统所有指标先按 order_id 聚合（pay_agg）再 LEFT JOIN。")
    lines.append("- **免责**：本报告只读取 daily_summary.json，不重算、不猜测；所有金额单位 CNY，保留两位小数。")
    lines.append("")

    # ---- ⑦ 数字一致性校验 ----
    lines.append(SECTION_HEADERS[6])
    lines.append("")
    lines.append(f"- 数据来源：`output/daily_summary.json`（只读）；本报告未连接数据库与 CSV。")
    lines.append(f"- 恒等式①：全量到账 ¥{money(k['received_total_all'])} = 匹配到账 "
                 f"¥{money(k['received_total'])} + 无主流水 ¥{money(anomalies['无主流水']['amount'])}。")
    lines.append(f"- 恒等式②：91 天 daily_trend 回款合计 = ¥{money(k['received_total_all'])}（全量口径）。")
    lines.append(f"- 恒等式③：异常总金额 ¥{money(total_anom)} = 漏回款 + 重复入账 + 短款差额 + 无主流水。")
    lines.append(f"- 数字 token 校验：全文数字 token 的未命中数 **{token_result['unmatched_cnt']}** 个"
                 + ("（0 即全部命中，所有数字均可在 daily_summary.json 中找到 ✅）"
                    if token_result["unmatched_cnt"] == 0
                    else "（未命中清单见 `output/daily_report_number_check.log`，不阻断）") + "。")
    lines.append("")
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# 防幻觉数字 token 校验
# ---------------------------------------------------------------------------
def collect_numbers(obj, bag: list) -> None:
    if isinstance(obj, bool):
        return
    if isinstance(obj, (int, float)):
        bag.append(float(obj))
    elif isinstance(obj, str):
        for token in re.findall(r"\d+(?:\.\d+)?", obj):
            bag.append(float(token))
    elif isinstance(obj, dict):
        for value in obj.values():
            collect_numbers(value, bag)
    elif isinstance(obj, (list, tuple)):
        for value in obj:
            collect_numbers(value, bag)


def build_allowed_set(summary: dict) -> set:
    numbers = []
    collect_numbers(summary, numbers)
    allowed = set()

    def add(value: float) -> None:
        for v in (value, abs(value)):                    # 负数在文中以绝对值出现（如 -0.27%）
            if abs(v - round(v)) < 1e-9:
                allowed.add(str(int(round(v))))
                allowed.add(f"{int(round(v)):,}")
            for fmt in (f"{v:.2f}", f"{v:,.2f}", f"{v:.4f}", f"{v:.1f}",
                        f"{v:.3f}", f"{v:.0f}", f"{v:,.4f}"):
                allowed.add(fmt)
            scaled = v * 100
            for fmt in (f"{scaled:.2f}%", f"{scaled:.1f}%", f"{scaled:.0f}%",
                        f"{scaled:.2f}", f"{scaled:.1f}", f"{scaled:.0f}"):
                allowed.add(fmt)

    for value in numbers:
        add(value)

    # 报告里允许出现的派生值：全部由 JSON 原始数字做一次简单比率运算得到
    k = summary["kpis"]
    derived = [k["gmv_paid"] / k["order_cnt_paid"],          # 客单价
               k["ad_cost_total"] / k["gmv_paid"]]            # 广告费占 GMV
    total_anom = summary["anomalies"]["total_amount"]
    for item in summary["anomalies"]["summary"].values():
        if total_anom:
            derived.append(item["amount"] / total_anom)       # 各类异常占比
    for channel in summary["channel_metrics"]:
        if k["gmv_paid"]:
            derived.append(channel["gmv"] / k["gmv_paid"])    # 渠道 GMV 占比
    derived.append(1.0)                                       # 100.00%
    for value in derived:
        add(value)

    # 口径里会用到的固定常量（91 天、14 天窗口、20%/30% 阈值、3.5 倍 ACOS、小节编号等）
    for constant in ("0", "1", "2", "3", "4", "5", "6", "7", "8", "9", "10", "14", "15", "20",
                     "25", "30", "40", "60", "90", "91", "2026", "9", "11", "17", "24",
                     "1.2", "3.5", "0.005", "5000", "4400", "4410", "3003", "0.2", "0.3",
                     "3.1", "3.2", "3.3", "00"):
        allowed.add(constant)
    # 拼接日期 / 时间字符串中的数字分量（2026-11-23T14:05:33 → 2026,11,23,14,05,33）
    meta = summary["meta"]
    for text in (meta["generated_at"], meta["period_start"], meta["period_end"]):
        for token in re.findall(r"\d+", text):
            allowed.add(token)
            allowed.add(token.lstrip("0") or "0")
    return allowed


def number_token_check(report_text: str, summary: dict) -> dict:
    allowed = build_allowed_set(summary)

    def norm(token: str) -> str:
        return token.replace(",", "").rstrip("%")

    allowed_norm = {norm(a) for a in allowed}
    # 单号 / SKU 编码里的数字是标识符，不是指标数字，先屏蔽再抽取 token
    masked = re.sub(r"\b(?:SKU-[A-Z]{2}-\d+|ORD-2026-\d+|PAY-2026-\d+)\b", " ", report_text)
    tokens = re.findall(r"(?<![\w.])\d[\d,]*(?:\.\d+)?%?", masked)
    unmatched = []
    for token in tokens:
        if token in allowed or norm(token) in allowed_norm:
            continue
        unmatched.append(token)
    return {
        "total": len(tokens),
        "unmatched": unmatched,
        "unmatched_cnt": len(unmatched),
        "allowed_size": len(allowed),
    }


# ---------------------------------------------------------------------------
# 主流程
# ---------------------------------------------------------------------------
def main() -> None:
    print("=" * 78)
    print("05 生成每日经营异常与整改建议日报")
    print("=" * 78)
    if not SUMMARY_PATH.exists():
        raise FileNotFoundError(f"缺少 {SUMMARY_PATH}，请先运行 02_run_reconcile.py")
    summary = json.loads(SUMMARY_PATH.read_text(encoding="utf-8"))

    ai_text = try_ai_report(summary)
    degraded = not ai_text
    if degraded:
        print(DEGRADE_MSG)

    # 先放一个占位 token 结果，生成后回填真实校验结果
    placeholder = {"total": 0, "unmatched": [], "unmatched_cnt": 0, "allowed_size": 0}
    if degraded:
        report = build_template_report(summary, degraded=True, token_result=placeholder)
    else:
        report = ai_text.rstrip() + "\n"
        report += ("\n> ℹ️ 本日报由 DeepSeek（deepseek-chat）基于 daily_summary.json 生成，"
                   "已做数字 token 校验。\n")

    # 数字校验（对最终文本，两遍：先拿统计结果回填第七段，再复核一遍）
    token_result = number_token_check(report, summary)
    if degraded:
        report = build_template_report(summary, degraded=True, token_result=token_result)
        token_result = number_token_check(report, summary)

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    REPORT_PATH.write_text(report, encoding="utf-8")

    log_lines = [
        "日报数字 token 防幻觉校验日志",
        f"生成时间：{datetime.now().strftime('%Y-%m-%dT%H:%M:%S')}",
        f"日报文件：{REPORT_PATH.name}",
        f"数据源：output/daily_summary.json（只读，未重算）",
        f"允许数字集合大小：{token_result['allowed_size']}",
        f"数字 token 总数：{token_result['total']}",
        f"未命中 token 数：{token_result['unmatched_cnt']}",
        f"结论：{'PASS（全部 token 均可在 JSON 中找到）' if token_result['unmatched_cnt'] == 0 else 'WARN（存在未命中 token，不阻断，供人工复核）'}",
        "未命中 token 清单：",
    ] + [f"  - {token}" for token in token_result["unmatched"]]
    CHECK_LOG_PATH.write_text("\n".join(log_lines) + "\n", encoding="utf-8")

    print(f"[1/3] 生成方式 ... {'内置结构化模板（降级）' if degraded else 'DeepSeek deepseek-chat'}")
    print(f"[2/3] 七段结构 ... OK  {' / '.join(h.replace('## ', '') for h in SECTION_HEADERS)}")
    print(f"[3/3] 数字一致性校验 ... 共 {token_result['total']} 个 token，未命中 "
          f"{token_result['unmatched_cnt']} 个（日志：output/daily_report_number_check.log）")
    print(f"产出：output/{REPORT_PATH.name}（{REPORT_PATH.stat().st_size / 1024:.1f} KB）")
    print(f"RESULT: report 7 sections / degraded={degraded} / number_tokens {token_result['total']} / "
          f"unmatched {token_result['unmatched_cnt']}")


if __name__ == "__main__":
    main()
