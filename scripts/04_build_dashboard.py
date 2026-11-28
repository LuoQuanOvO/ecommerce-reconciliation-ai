#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
04_build_dashboard.py —— 生成 output/dashboard.html（单文件、双击离线可打开）

图表（6 个，≥5 组）：
  1) 分渠道 GMV 与净毛利对比（柱状 + 折线双轴）
  2) 每日订单与回款趋势（双折线双轴）
  3) 广告 ACOS 与转化率（柱 + 线双轴）
  4) 4 类对账异常金额分布（饼图）+ 异常笔数（柱状）
  5) 库存断货/预警排行（横向条形，DOI vs 采购周期）
顶部另有 KPI 卡片区 + 口径版本号 + 账期截断 / JOIN 陷阱注记。

离线化（口径文档 §8 R9）：
  把 pyecharts 生成的外链 echarts.min.js 整段替换为 assets/echarts.min.js 内联代码。
  判定标准不是「HTML 里出现 http 字样」（ECharts 源码自带 SVG/XML 命名空间常量），
  而是四条外部资源引用的命中数必须为 0：
    <script src="http...">、<link href="http...">、url(http...)、@import url(http...)
  并且：内联 JS > 500KB、echarts.init 出现 ≥ 5 次、最终文件 > 1MB。
  残留的 http(s) 字符串会打印到 output/dashboard_build.log 供人工判读。
"""

import sys

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

import json
import re
from pathlib import Path

from pyecharts import options as opts
from pyecharts.charts import Bar, Line, Page, Pie
from pyecharts.globals import ThemeType

ROOT = Path(__file__).resolve().parents[1]
OUT_DIR = ROOT / "output"
SUMMARY_PATH = OUT_DIR / "daily_summary.json"
ECHARTS_PATH = ROOT / "assets" / "echarts.min.js"
HTML_PATH = OUT_DIR / "dashboard.html"
BUILD_LOG_PATH = OUT_DIR / "dashboard_build.log"

# R9 的四条「外部资源引用」黑名单（命中数必须为 0）
EXTERNAL_PATTERNS = [
    (r'<script[^>]+src\s*=\s*["\']https?://', "script src 外链"),
    (r'<link[^>]+href\s*=\s*["\']https?://', "link href 外链"),
    (r'url\(\s*["\']?https?://', "CSS url() 外链"),
    (r'@import\s+url?\(\s*["\']?https?://', "@import 外链"),
]
ECHARTS_SRC_TAG = re.compile(
    r'<script[^>]*src\s*=\s*["\']https?://assets\.pyecharts\.org[^"\']*["\'][^>]*>\s*</script>',
    re.I)


def fmt_money(value: float) -> str:
    return f"¥{value:,.2f}"


def fmt_pct(value: float) -> str:
    return f"{value * 100:.2f}%"


# ---------------------------------------------------------------------------
# 6 个图表
# ---------------------------------------------------------------------------
def chart_channel(summary: dict) -> Bar:
    cm = summary["channel_metrics"]
    channels = [c["channel"] for c in cm]
    gmv = [round(c["gmv"], 2) for c in cm]
    net = [round(c["net_profit"], 2) for c in cm]
    margin = [round(c["net_margin_rate"] * 100, 2) for c in cm]

    bar = (
        Bar(init_opts=opts.InitOpts(width="100%", height="430px", theme=ThemeType.LIGHT))
        .add_xaxis(channels)
        .add_yaxis("GMV（元）", gmv, yaxis_index=0,
                   label_opts=opts.LabelOpts(is_show=False),
                   itemstyle_opts=opts.ItemStyleOpts(color="#2F5597"))
        .add_yaxis("净毛利（元）", net, yaxis_index=0,
                   label_opts=opts.LabelOpts(is_show=False),
                   itemstyle_opts=opts.ItemStyleOpts(color="#ED7D31"))
        .extend_axis(
            yaxis=opts.AxisOpts(
                name="净利率", type_="value", position="right",
                axislabel_opts=opts.LabelOpts(formatter="{value}%"),
                splitline_opts=opts.SplitLineOpts(is_show=False)))
        .set_global_opts(
            title_opts=opts.TitleOpts(
                title="1 · 分渠道 GMV 与净毛利对比",
                subtitle="柱状为金额（左轴），折线为净利率（右轴）"),
            legend_opts=opts.LegendOpts(pos_top="2%", pos_right="2%"),
            tooltip_opts=opts.TooltipOpts(trigger="axis", axis_pointer_type="shadow"),
            yaxis_opts=opts.AxisOpts(
                name="金额（元）",
                axislabel_opts=opts.LabelOpts(formatter="{value}")),
            xaxis_opts=opts.AxisOpts(name="渠道"),
        )
    )
    line = (
        Line()
        .add_xaxis(channels)
        .add_yaxis("净利率", margin, yaxis_index=1, is_symbol_show=True,
                   label_opts=opts.LabelOpts(is_show=False),
                   itemstyle_opts=opts.ItemStyleOpts(color="#70AD47"))
        # overlap 时 Line 自带的坐标轴会产生顶层重复标签，隐藏掉（轴由 Bar 提供）
        .set_global_opts(
            xaxis_opts=opts.AxisOpts(is_show=False),
            yaxis_opts=opts.AxisOpts(is_show=False))
    )
    return bar.overlap(line)


def chart_daily(summary: dict) -> Line:
    daily = summary["daily_trend"]
    dates = [r["date"][5:] for r in daily]           # MM-DD，横轴更紧凑
    orders = [r["order_cnt_paid"] for r in daily]
    received = [round(r["received_amount"], 2) for r in daily]

    line = (
        Line(init_opts=opts.InitOpts(width="100%", height="430px", theme=ThemeType.LIGHT))
        .add_xaxis(dates)
        .add_yaxis("每日 paid 订单数", orders, yaxis_index=0,
                   is_smooth=True, is_symbol_show=False,
                   label_opts=opts.LabelOpts(is_show=False),
                   itemstyle_opts=opts.ItemStyleOpts(color="#2F5597"))
        .extend_axis(
            yaxis=opts.AxisOpts(
                name="回款金额（元）", type_="value", position="right",
                splitline_opts=opts.SplitLineOpts(is_show=False)))
        .add_yaxis("每日回款额（全量流水，含无主）", received, yaxis_index=1,
                   is_smooth=True, is_symbol_show=False,
                   label_opts=opts.LabelOpts(is_show=False),
                   itemstyle_opts=opts.ItemStyleOpts(color="#ED7D31"))
        .set_global_opts(
            title_opts=opts.TitleOpts(
                title="2 · 每日订单与回款趋势（91 天）",
                subtitle="11-30 回款尖峰为 R2 账期截断（期末统一结算）导致，非异常"),
            legend_opts=opts.LegendOpts(pos_top="2%", pos_right="2%"),
            tooltip_opts=opts.TooltipOpts(trigger="axis"),
            datazoom_opts=[opts.DataZoomOpts(range_start=0, range_end=100)],
            yaxis_opts=opts.AxisOpts(name="订单数"),
            xaxis_opts=opts.AxisOpts(name="日期"),
        )
    )
    return line


def chart_ad(summary: dict) -> Bar:
    ad = summary["ad_analysis"]["by_channel"]
    channels = [c["channel"] for c in ad]
    acos = [round(c["acos"] * 100, 2) for c in ad]
    cvr = [round(c["cvr"] * 100, 2) for c in ad]

    bar = (
        Bar(init_opts=opts.InitOpts(width="100%", height="430px", theme=ThemeType.LIGHT))
        .add_xaxis(channels)
        .add_yaxis("ACOS（%）", acos, yaxis_index=0,
                   label_opts=opts.LabelOpts(formatter="{c}%", position="top"),
                   itemstyle_opts=opts.ItemStyleOpts(color="#C00000"))
        .extend_axis(
            yaxis=opts.AxisOpts(
                name="CVR（%）", type_="value", position="right",
                axislabel_opts=opts.LabelOpts(formatter="{value}%"),
                splitline_opts=opts.SplitLineOpts(is_show=False)))
        .set_global_opts(
            title_opts=opts.TitleOpts(
                title="3 · 广告 ACOS 与转化率（分渠道）",
                subtitle="ACOS 含 6 个慢滞销 SKU 的 3.5 倍亏损投放，整体被显著拉高"),
            legend_opts=opts.LegendOpts(pos_top="2%", pos_right="2%"),
            tooltip_opts=opts.TooltipOpts(trigger="axis"),
            yaxis_opts=opts.AxisOpts(
                name="ACOS（%）", axislabel_opts=opts.LabelOpts(formatter="{value}%")),
            xaxis_opts=opts.AxisOpts(name="渠道"),
        )
    )
    line = (
        Line()
        .add_xaxis(channels)
        .add_yaxis("CVR（%）", cvr, yaxis_index=1, is_symbol_show=True,
                   label_opts=opts.LabelOpts(is_show=False),
                   itemstyle_opts=opts.ItemStyleOpts(color="#2F5597"))
        .set_global_opts(
            xaxis_opts=opts.AxisOpts(is_show=False),
            yaxis_opts=opts.AxisOpts(is_show=False))
    )
    return bar.overlap(line)


def chart_anomaly_pie(summary: dict) -> Pie:
    items = [(k, v["amount"]) for k, v in summary["anomalies"]["summary"].items()]
    pie = (
        Pie(init_opts=opts.InitOpts(width="100%", height="430px", theme=ThemeType.LIGHT))
        .add(
            "异常金额（元）", items,
            radius=["32%", "62%"],
            center=["50%", "56%"],
            label_opts=opts.LabelOpts(formatter="{b}: {d}%"),
        )
        .set_colors(["#C00000", "#ED7D31", "#FFC000", "#2F5597"])
        .set_global_opts(
            title_opts=opts.TitleOpts(
                title="4-1 · 4 类对账异常金额分布",
                subtitle="无主流水是流水侧异常，不进入结算缺口"),
            legend_opts=opts.LegendOpts(pos_bottom="1%", pos_left="center"),
            tooltip_opts=opts.TooltipOpts(
                trigger="item", formatter="{b}<br/>{c} 元（{d}%）"),
        )
    )
    return pie


def chart_anomaly_bar(summary: dict) -> Bar:
    items = summary["anomalies"]["summary"]
    kinds = list(items.keys())
    counts = [items[k]["cnt"] for k in kinds]
    bar = (
        Bar(init_opts=opts.InitOpts(width="100%", height="430px", theme=ThemeType.LIGHT))
        .add_xaxis(kinds)
        .add_yaxis("异常笔数", counts,
                   label_opts=opts.LabelOpts(is_show=True, position="top"),
                   itemstyle_opts=opts.ItemStyleOpts(color="#C00000"))
        .set_global_opts(
            title_opts=opts.TitleOpts(
                title="4-2 · 4 类对账异常笔数",
                subtitle=f"合计 {summary['anomalies']['total_cnt']} 笔 / "
                         f"{summary['anomalies']['total_amount']:,.2f} 元"),
            legend_opts=opts.LegendOpts(is_show=False),
            tooltip_opts=opts.TooltipOpts(trigger="axis"),
            yaxis_opts=opts.AxisOpts(name="笔数"),
            xaxis_opts=opts.AxisOpts(name="异常类型"),
        )
    )
    return bar


def chart_inventory(summary: dict) -> Bar:
    rows = summary["inventory"]["stockout"] + summary["inventory"]["warning"]
    rows = sorted(rows, key=lambda r: r["doi_days"])
    # 标签用短码 + 状态，避免横向条形图左侧类目文字过长压到柱子上
    short_status = {"断货风险": "断货", "库存预警": "预警"}
    skus = [f"{r['sku'].replace('SKU-', '')} {short_status.get(r['stock_status'], r['stock_status'])}"
            for r in rows]
    doi = [r["doi_days"] for r in rows]
    lead = [r["lead_time_days"] for r in rows]
    bar = (
        Bar(init_opts=opts.InitOpts(width="100%", height="620px", theme=ThemeType.LIGHT))
        .add_xaxis(skus)
        .add_yaxis("DOI（可售天数）", doi,
                   label_opts=opts.LabelOpts(is_show=True, position="right"),
                   itemstyle_opts=opts.ItemStyleOpts(color="#C00000"))
        .add_yaxis("采购周期（天）", lead,
                   label_opts=opts.LabelOpts(is_show=False),
                   itemstyle_opts=opts.ItemStyleOpts(color="#2F5597"))
        .reversal_axis()
        .set_global_opts(
            title_opts=opts.TitleOpts(
                title="5 · 库存断货 / 预警排行（DOI vs 采购周期）",
                subtitle="DOI 低于采购周期 → 断货风险；低于安全库存天数 → 库存预警"),
            legend_opts=opts.LegendOpts(pos_top="2%", pos_right="2%"),
            tooltip_opts=opts.TooltipOpts(trigger="axis", axis_pointer_type="shadow"),
            xaxis_opts=opts.AxisOpts(name="天数"),
            yaxis_opts=opts.AxisOpts(
                name="SKU", axislabel_opts=opts.LabelOpts(font_size=10)),
        )
    )
    return bar


# ---------------------------------------------------------------------------
# KPI 卡片区 / 页面头
# ---------------------------------------------------------------------------
def build_header_html(summary: dict) -> str:
    k = summary["kpis"]
    qc = summary["qc"]["join_pitfall_guard"]
    meta = summary["meta"]
    cards = [
        ("实付 GMV", fmt_money(k["gmv_paid"]), "paid 订单实付金额"),
        ("净毛利", fmt_money(k["net_profit"]), f"净利率 {fmt_pct(k['net_margin_rate'])}"),
        ("平台佣金", fmt_money(k["commission_total"]), "含重复入账两行佣金"),
        ("广告花费", fmt_money(k["ad_cost_total"]), f"整体 ACOS {fmt_pct(k['overall_acos'])}"),
        ("paid 订单", f"{k['order_cnt_paid']:,}", f"全部订单 {k['order_cnt_total']:,}"),
        ("对账异常", f"{k['anomaly_cnt_total']} 笔", f"异常金额 {fmt_money(k['anomaly_amt_total'])}"),
        ("断货风险 SKU", f"{k['stockout_sku_cnt']} 个", f"库存预警 {k['warning_sku_cnt']} 个"),
        ("慢滞销亏损 SKU", f"{k['slow_loss_sku_cnt']} 个", "退货率≥20% + ACOS>毛利率 + 滞销"),
    ]
    cards_html = "".join(
        f'<div class="kpi-card"><div class="kpi-label">{label}</div>'
        f'<div class="kpi-value">{value}</div><div class="kpi-sub">{sub}</div></div>'
        for label, value, sub in cards)
    return f"""
<div class="dash-header">
  <h1>跨境电商对账与经营预警驾驶舱</h1>
  <div class="dash-meta">
    口径版本 <b>v1.2</b>（口径文档 §8 R1–R11） ｜ 数据周期 {meta['period_start']} ~ {meta['period_end']}
    ｜ 币种 {meta['currency']} ｜ SEED {meta['seed']} ｜ 生成时间 {meta['generated_at']}
  </div>
  <div class="kpi-grid">{cards_html}</div>
  <div class="dash-notes">
    <span class="note">📌 账期截断口径：<code>paid_date = min(order_date + lag, '2026-11-30')</code>（lag∈[1,7]），
    期末订单统一结算归入 11-30，全量流水均落在 9/1–11/30 内。</span>
    <span class="note">📌 JOIN 翻倍陷阱：错误地用流水明细直连订单算 GMV 会得到
    {fmt_money(qc['gmv_naive_join'])}，比正确值 {fmt_money(qc['gmv_correct'])} 虚增
    <b>{qc['inflate_rate']:.2%}</b>（重复入账订单被算两次）。本看板所有指标均先按 order_id 聚合再 JOIN。</span>
    <span class="note">📌 到账双口径：daily_trend.received_amount 为全量流水（含 15 条无主），
    received_amount_matched 为仅匹配 paid 订单的利润口径。</span>
  </div>
</div>
"""


STYLE = """
<style>
  body { margin: 0; background: #f4f6fb; font-family: "Microsoft YaHei", "PingFang SC", Arial, sans-serif; color: #1f2937; }
  .dash-header { padding: 22px 26px 8px 26px; background: linear-gradient(135deg, #1F3864 0%, #2F5597 60%, #4472C4 100%); color: #fff; }
  .dash-header h1 { margin: 0 0 6px 0; font-size: 26px; letter-spacing: 1px; }
  .dash-meta { font-size: 13px; opacity: .92; margin-bottom: 16px; }
  .kpi-grid { display: flex; flex-wrap: wrap; gap: 12px; margin-bottom: 14px; }
  .kpi-card { flex: 1 1 0; min-width: 0; background: rgba(255,255,255,.96); color: #1f2937;
              border-radius: 10px; padding: 12px 14px; box-shadow: 0 2px 8px rgba(0,0,0,.12); }
  .kpi-label { font-size: 12px; color: #5b6b8c; }
  .kpi-value { font-size: 21px; font-weight: 700; color: #1F3864; margin: 2px 0; }
  .kpi-sub { font-size: 11px; color: #8a94a6; }
  .dash-notes { display: flex; flex-wrap: wrap; gap: 10px; padding: 4px 0 16px 0; font-size: 12px; }
  .note { flex: 1 1 320px; background: rgba(255,255,255,.14); border: 1px solid rgba(255,255,255,.25);
          border-radius: 8px; padding: 8px 10px; line-height: 1.5; }
  .note code { background: rgba(255,255,255,.22); padding: 1px 4px; border-radius: 3px; }
  .page { padding: 10px 18px 30px 18px; }
  .chart-container { width: 100% !important; }
  .chart-container { background: #fff; border-radius: 10px; box-shadow: 0 1px 6px rgba(0,0,0,.08);
                     margin: 14px 0; padding: 6px; }
  .footer { text-align: center; color: #8a94a6; font-size: 12px; padding: 18px 0 6px 0; }
</style>
"""


# ---------------------------------------------------------------------------
# 组装 + 内联 + 断言
# ---------------------------------------------------------------------------
def inline_echarts(html: str, echarts_js: str) -> tuple:
    html, replaced = ECHARTS_SRC_TAG.subn(lambda _m: f"<script>{echarts_js}</script>", html)
    if replaced == 0:
        # 兜底：page 模板里可能直接出现裸 src 属性
        html = html.replace(
            '<script type="text/javascript" src="https://assets.pyecharts.org/assets/v6/echarts.min.js"></script>',
            f"<script>{echarts_js}</script>")
        replaced = 1 if "<script>" + echarts_js[:80] in html else 0
    assert replaced >= 1, "没有找到 pyecharts 的 echarts.min.js 外链标签，内联失败"
    return html, replaced


def main() -> None:
    print("=" * 78)
    print("04 生成离线看板 output/dashboard.html")
    print("=" * 78)
    if not SUMMARY_PATH.exists():
        raise FileNotFoundError(f"缺少 {SUMMARY_PATH}，请先运行 02_run_reconcile.py")
    if not ECHARTS_PATH.exists():
        raise FileNotFoundError(f"缺少 {ECHARTS_PATH}（预置的 ECharts 资源，请勿删除 assets/ 目录）")

    summary = json.loads(SUMMARY_PATH.read_text(encoding="utf-8"))
    echarts_js = ECHARTS_PATH.read_text(encoding="utf-8")
    assert "</script" not in echarts_js.lower(), "ECharts 源码含 </script，内联需要额外转义"

    charts = [
        chart_channel(summary),
        chart_daily(summary),
        chart_ad(summary),
        chart_anomaly_pie(summary),
        chart_anomaly_bar(summary),
        chart_inventory(summary),
    ]

    page = Page(layout=Page.SimplePageLayout,
                page_title="跨境电商对账与经营预警驾驶舱 · 离线版")
    page.add(*charts)
    html = page.render_embed()

    header_html = build_header_html(summary)
    footer = ('<div class="footer">数据为固定随机种子生成的仿真数据（SEED '
              f'{summary["meta"]["seed"]}），口径版本 v1.2 ｜ 单文件离线看板，echarts 已内联，无外链</div>')
    body_match = re.search(r"<body[^>]*>", html, flags=re.I)
    assert body_match is not None, "pyecharts 模板中未找到 <body> 标签"
    html = html[:body_match.end()] + header_html + html[body_match.end():]
    html = html.replace("</body>", footer + "</body>")
    html = html.replace("</head>", STYLE + "</head>")
    # pyecharts Page 默认会给图表套一个 .chart-container，这里保证每个图表卡片有背景
    html, replaced = inline_echarts(html, echarts_js)

    # ---- R9 断言 ----
    ext_hits = {}
    for pattern, label in EXTERNAL_PATTERNS:
        hits = re.findall(pattern, html, flags=re.I)
        ext_hits[label] = len(hits)
        assert not hits, f"仍存在外部资源引用（{label}）：{hits[:3]}"
    assert len(echarts_js.encode("utf-8")) > 500 * 1024, "内联 ECharts 体积不足 500KB"
    init_count = html.count("echarts.init")
    assert init_count >= 5, f"echarts.init 出现 {init_count} 次，应 ≥ 5"
    size_bytes = len(html.encode("utf-8"))
    assert size_bytes > 1024 * 1024, f"最终 HTML {size_bytes / 1024 / 1024:.2f}MB，应 > 1MB"

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    HTML_PATH.write_text(html, encoding="utf-8")

    # ---- 残留 http(s) 字符串来源（ECharts 源码自带，非外链请求）----
    residual = sorted(set(re.findall(r"https?://[A-Za-z0-9.\-/_%#?=&:;~]+", html)))
    source_map = []
    for url in residual:
        if "w3.org" in url:
            source_map.append(f"{url}  ← XML/SVG 命名空间常量（ECharts 内部渲染使用，不发起请求）")
        elif "apache.org" in url:
            source_map.append(f"{url}  ← ECharts 源码 Apache License 注释")
        elif "github.com" in url:
            source_map.append(f"{url}  ← ECharts 源码 zrender LICENSE 注释")
        else:
            source_map.append(f"{url}  ← 未知来源（请人工确认）")

    log_lines = [
        "dashboard.html 构建日志",
        f"生成时间：{summary['meta']['generated_at']}",
        f"图表数量：{len(charts)} 个（6 个图表 / 5 组）",
        f"内联 ECharts：{len(echarts_js.encode('utf-8')) / 1024:.0f} KB（assets/echarts.min.js）",
        f"最终 HTML：{size_bytes / 1024 / 1024:.2f} MB",
        f"echarts.init 出现次数：{init_count}",
        "外部资源引用断言（命中数必须为 0）：",
    ] + [f"  - {label}：{hits}" for label, hits in ext_hits.items()] + [
        f"内联替换的 script 标签数：{replaced}",
        f"残留 http(s) 字符串：{len(residual)} 处（均为 JS 源码常量，非外链）",
    ] + [f"  - {line}" for line in source_map]
    BUILD_LOG_PATH.write_text("\n".join(log_lines) + "\n", encoding="utf-8")

    print(f"[1/3] 图表 ... OK  {len(charts)} 个（渠道对比 / 每日趋势 / 广告 / 异常饼图+柱状 / 库存排行）")
    print(f"[2/3] 内联 echarts ... OK  {len(echarts_js) / 1024:.0f} KB，替换 {replaced} 个外链 script")
    print(f"[3/3] 离线断言 ... OK  外部资源引用 0 / echarts.init {init_count} 次 / "
          f"文件 {size_bytes / 1024 / 1024:.2f} MB")
    print(f"      残留 http(s) 字符串 {len(residual)} 处（ECharts 源码的 SVG/XML 命名空间与 License 注释，"
          f"不发起网络请求，详见 output/dashboard_build.log）")
    print(f"产出：output/dashboard.html（双击即可离线打开）、output/dashboard_build.log")
    print(f"RESULT: 6 charts / html {size_bytes / 1024 / 1024:.2f} MB / external_refs 0 / "
          f"echarts.init {init_count}")


if __name__ == "__main__":
    main()
