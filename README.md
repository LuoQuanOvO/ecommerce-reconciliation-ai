# 跨境电商多渠道对账、库存预警与 AI 日报系统

> 一个**端到端、可复现、离线可演示**的数据项目：从仿真数据生成 → SQL/Python 双口径对账 → Excel 全公式驾驶舱 → 离线看板 → AI 日报，把电商财务对账与商品运营的关键口径全部“算死、对平、可解释”。
>
> 数据为**固定随机种子生成的仿真脱敏数据**，不含任何真实店铺、订单或客户信息；口径、实现与校验过程全部公开可复现。

---

## 目录

- [1. 项目定位与解决的问题](#1-项目定位与解决的问题)
- [2. 业务痛点：为什么需要这个系统](#2-业务痛点为什么需要这个系统)
- [3. 系统架构与数据流](#3-系统架构与数据流)
- [4. 目录结构](#4-目录结构)
- [5. 技术栈与选型理由](#5-技术栈与选型理由)
- [6. 强制交付文件清单](#6-强制交付文件清单)
- [7. 快速开始 / 运行方式](#7-快速开始--运行方式)
- [8. 产出物说明](#8-产出物说明)
- [9. 核心效果展示](#9-核心效果展示)
- [10. 口径、可信度与可复现性](#10-口径可信度与可复现性)
- [11. 已知边界与“不做的事”](#11-已知边界与不做的事)
- [12. 相关文档](#12-相关文档)

---

## 1. 项目定位与解决的问题

| 维度 | 说明 |
|---|---|
| 业务场景 | 跨境电商（Amazon / Ozon / 独立站）多渠道经营，财务对账与商品运营 |
| 覆盖链路 | 业务口径设计 → SQL 建模 → pandas 独立复算 → Excel 公式化交付 → 可视化看板 → AI 自动化日报 → 交叉质检 |
| 核心思路 | 不止“会出图”，而是**先锁口径、再双口径互证、最后三方交叉对平**；每个数字都能一路追到明细行 |
| 可演示性 | `python run_all.py` 一条命令从零跑通；`output/dashboard.html` 双击离线可看，不依赖网络和服务器 |

**覆盖的业务能力**：

- 数据分析：SQL 聚合/窗口/CTE、指标口径、分渠道/分日趋势、异常归因。
- 业务对账：应收-实收-佣金三方勾稽、四类差异识别、结算缺口恒等式。
- 商品运营：DOI 可售天数、断货/预警/滞销分层、广告 ACOS 与毛利联动诊断。
- AI 业务提效：日报自动生成、防幻觉数字校验、无 Key 自动降级。

---

## 2. 业务痛点：为什么需要这个系统

1. **平台打款和订单从来不是一一对应**：漏回款、重复入账、短款差额、无主流水混在一起，财务用 VLOOKUP + 肉眼核对，一遇到“一个订单两笔流水”就把 GMV 算重，越对越乱。
2. **库存只看件数，不看能卖几天**：断货和积压同时存在，采购凭感觉下单，缺货丢单、压货占资金。
3. **广告、毛利、退货三张表各算各的**：高退货 + 高 ACOS + 滞销的 SKU 还在持续烧钱，却没有一张表把它们挑出来。
4. **日报靠人写、数字靠手抄**：业务每天要花时间拼日报；让 AI 来写，它又会“编”出不存在的数字。
5. **数据库、Excel、看板三套口径对不上**：老板问“到底哪个数对”，没人能回答——这是最致命的信任问题。

本项目就是把这 5 个痛点做成一整套**可运行、可对平、可解释**的闭环。

---

## 3. 系统架构与数据流

```text
┌──────────────────────────────────────────────────────────────────────────────┐
│  01_generate_data.py   SEED = 20261123（固定随机种子，结果完全可复现）            │
│  · 40 products / 5000 orders / 4410 payments / 3003 ad_spend（91 天×3 渠道×11 SKU）│
│  · 精确埋点：25 漏回款 / 20 重复入账 / 30 短款差额 / 15 无主流水（共 90 条明细）      │
│  · 库存：stock_status 8 断货 / 6 预警 / 26 正常；R8 排名分层 8/6/6/20（R11 双口径）    │
│  · 结尾 assert 行数、异常条数、库存分层、正常单“到账+佣金=实付”全部硬断言              │
└───────────────┬──────────────────────────────────────────────────────────────┘
                │ 写入
                ▼
     data/ecommerce.db（SQLite：products / orders / payments / ad_spend）
     data/*.csv（utf-8-sig，Excel 直接打开不乱码）
                │
      ┌─────────┴───────────────────────────────┐
      ▼                                         ▼
┌──────────────────────────────┐   ┌────────────────────────────────────┐
│ 02_run_reconcile.py          │   │ 03_export_excel.py                  │
│ · SQL 口径（sql/reconciliation.sql）│ │ · 12 个 sheet 的“驾驶舱”             │
│ · pandas 口径独立重算         │   │ · raw_* 纯值；明细/汇总全真实公式       │
│ · 交叉校验：4 类异常 ID 集合相等、│   │ · 总览KPI：公式值|SQL基准值|差异|是否一致│
│   金额差 < 0.005、91 天补 0    │   │ · Excel CalculateFullRebuild 后全“一致”│
└──────────────┬───────────────┘   └────────────────────────────────────┘
               │
               ├──> output/reconcile_anomalies.csv   （4 类异常明细，90 条）
               └──> output/daily_summary.json         （唯一数字源 / 单一事实来源）
                        │
            ┌───────────┴─────────────┐
            ▼                         ▼
┌────────────────────────┐  ┌──────────────────────────────────────────────┐
│ 04_build_dashboard.py  │  │ 05_ai_daily_report.py                        │
│ · pyecharts 至少 5 组图 │  │ · 只读 daily_summary.json（禁止连库/CSV 重算）  │
│ · 内联 assets/echarts   │  │ · 有 DEEPSEEK_API_KEY → LLM 生成              │
│ · 单文件、零外链、离线  │  │ · 无 Key / 超时 / 报错 → 内置模板自动降级      │
└───────────┬────────────┘  │ · 数字 token 防幻觉校验 → number_check.log      │
            ▼               └───────────────────┬──────────────────────────┘
   output/dashboard.html                        ▼
                                    output/每日经营异常与整改建议日报.md
                        ▲
                        └── run_all.py：串行调度 01→05，逐步计时，末尾打印质检汇总
                            （异常条数 25/20/30/15、SQL vs Python 一致性、文件清单与大小）
```

**一句话数据流**：`01 造数 → DB/CSV → 02 双口径对账 → daily_summary.json（唯一数字源）→ 03 Excel / 04 看板 / 05 AI 日报 → run_all.py 一键质检`。

---

## 4. 目录结构

```text
ecommerce-reconciliation-ai/
├── README.md                        # 本文件：项目总览与运行说明
├── requirements.txt                 # 依赖清单
├── run_all.py                       # 一键串行执行 01→05
├── assets/
│   └── echarts.min.js               # ECharts v6.0.0（只读；构建时整段内联进看板）
├── docs/
│   ├── metrics_definition.md        # 指标口径定义 v1.2（BINDING，口径唯一真源，含 R1–R11 裁定与 T5 修复）
│   └── images/                      # README 使用的效果截图（运行后更新）
├── sql/
│   └── reconciliation.sql           # 核心对账 SQL（先聚合再 LEFT JOIN，防一对多翻倍）
├── scripts/
│   ├── 01_generate_data.py          # 数据生成 + 异常埋点 + 硬断言
│   ├── 02_run_reconcile.py          # SQL ∩ pandas 双口径对账与交叉校验
│   ├── 03_export_excel.py           # openpyxl 生成 12 sheet 公式化驾驶舱
│   ├── 04_build_dashboard.py        # pyecharts + 内联 ECharts 生成离线看板
│   └── 05_ai_daily_report.py        # AI 日报（LLM / 模板降级 + 防幻觉校验）
├── data/                            # 运行后生成：ecommerce.db + 4 个 CSV
└── output/                          # 运行后生成：看板、Excel、JSON、异常 CSV、日报
```

---

## 5. 技术栈与选型理由

| 层 | 技术 | 版本 | 选型理由 |
|---|---|---|---|
| 语言 | Python | 3.12.4 | 数据生成、pandas 复算、Excel/看板/日报一条语言打通，减少上下文切换 |
| 数据处理 | pandas | 2.2.2 | 与 SQL 完全独立地重算一遍，构成“第二口径”，是交叉校验的基础 |
| 数据库 | SQLite | 标准库 | **零安装、单文件、可随项目交付**；CTE / 窗口函数足够承担对账逻辑。目标是让任何人 5 分钟跑通全链路，而不是搭一套生产集群 |
| SQL | 标准 SQL（CTE） | — | 对账逻辑用 SQL 表达最贴近业务语言，也方便财务/运营复核 |
| Excel | openpyxl | 3.1.2 | 把 SQL 结果落成**真实公式**而不是死值，业务改数据后能重算；`CalculateFullRebuild` 后与 SQL 逐行对平 |
| 可视化 | pyecharts + ECharts | 2.1.0 / v6.0.0 | 图表配置可控；ECharts 整段内联进单个 HTML，**双击离线可看、零外链** |
| AI | DeepSeek API + openai SDK | 可选 | LLM 负责“写人话”，数字只来自 JSON；无 Key 自动降级模板，演示永不翻车 |
| 质检 | Excel COM / Chrome headless | — | 独立第三方验证 Excel 公式重算与看板离线渲染（校验口径见 §10.3） |

**为什么不上 Java / Spring Boot / Docker / MySQL / 前后端分离？**

> 需要先说明的是：**本项目的重点是把“业务口径能否对平、交付是否可信”做到位，而不是展示部署架构的复杂度。**
> SQLite 单文件 + 纯 Python + 单文件 HTML，任何人的电脑上 `pip install -r requirements.txt && python run_all.py` 就能从零复现；引入 Java/Docker/MySQL 只会抬高运行门槛、把 30 秒的运行变成半小时的环境搭建，对“证明分析能力”没有增量。到什么规模用什么工具——那是能力判断，不是堆技术栈。

---

## 6. 强制交付文件清单

项目严格按 8 个代码文件 + 6 类产出物交付，文件名一字不差：

| # | 文件 | 职责 | 验收方式 |
|---|---|---|---|
| 1 | `requirements.txt` | 依赖清单（openai 为可选依赖，05 内部延迟 import） | `pip install -r` 成功 |
| 2 | `sql/reconciliation.sql` | 核心对账 SQL：pay_agg 先聚合再 LEFT JOIN、4 类异常、KPI/渠道/日趋势/DOI | 可在 sqlite3 直接执行 |
| 3 | `scripts/01_generate_data.py` | 固定种子造数 + 异常埋点 + 库存分层 + 硬断言 | 行数/条数断言全过 |
| 4 | `scripts/02_run_reconcile.py` | SQL ∩ pandas 双口径，输出异常 CSV 与 `daily_summary.json` | 异常 ID 集合相等、金额差 < 0.005 |
| 5 | `scripts/03_export_excel.py` | 12 sheet 全公式驾驶舱 | Excel 重算后 KPI 全“一致” |
| 6 | `scripts/04_build_dashboard.py` | 5 组图、ECharts 内联、离线单文件 | 零外链、canvas 正常渲染 |
| 7 | `scripts/05_ai_daily_report.py` | AI 日报 + 降级模板 + 防幻觉数字校验 | 7 段齐全、数字校验日志存在 |
| 8 | `run_all.py` | 串行调度 01→05 + 逐步计时 + 质检汇总 | 一条命令全绿、失败非 0 退出 |

**6 类产出物**（全部在 `output/`，运行后自动生成）：

`reconcile_anomalies.csv`、`daily_summary.json`、`经营对账与库存预警驾驶舱.xlsx`、`dashboard.html`、`每日经营异常与整改建议日报.md`、`daily_report_number_check.log`。

---

## 7. 快速开始 / 运行方式

### 7.1 环境

```bash
python --version          # 3.12.x（开发环境 3.12.4）
pip install -r requirements.txt
```

> `openai` 是可选的：没有 `DEEPSEEK_API_KEY` 时，05 脚本会自动降级为内置模板，**不影响整条流水线跑通**。

### 7.2 一键运行（推荐）

```bash
python run_all.py
```

串行执行 01→05，期间打印：

```text
[1/5] 生成仿真数据 ............ OK  5000 orders / 4410 payments / 3003 ad rows
[2/5] 双口径对账 .............. OK  90 条异常 / SQL vs Python 一致
[3/5] 导出 Excel 驾驶舱 ....... OK  12 sheets
[4/5] 构建离线看板 ............ OK  output/dashboard.html
[5/5] 生成 AI 日报 ............ OK  output/每日经营异常与整改建议日报.md
==========================================================
质检汇总：漏回款 25 / 重复入账 20 / 短款差额 30 / 无主流水 15（合计 90）
SQL vs Python：每日 / 渠道 / 总额 全部一致
产出文件：...（大小 + 总耗时）
```

任一步失败会**明确报错并以非 0 退出码结束**，不会静默吞错。

### 7.3 分步运行（调试/讲解用）

```bash
python scripts/01_generate_data.py
python scripts/02_run_reconcile.py
python scripts/03_export_excel.py
python scripts/04_build_dashboard.py
python scripts/05_ai_daily_report.py
```

### 7.4 离线看板

生成后**直接双击** `output/dashboard.html` 即可打开，无需联网、无需起服务（ECharts 已整段内联，HTML 内无任何 `http(s)` 外链）。

### 7.5 可选：接入 AI 日报

```bash
# Windows PowerShell
$env:DEEPSEEK_API_KEY="你的 key"
python scripts/05_ai_daily_report.py
```

没有 Key 时会在日报顶部与 stdout 明确提示降级：
`⚠️ 未检测到 DEEPSEEK_API_KEY，已降级为内置模板生成（演示数据口径仍 100% 来自 daily_summary.json）`。

---

## 8. 产出物说明

| 产出物 | 内容 | 谁会用 |
|---|---|---|
| `output/reconcile_anomalies.csv` | 4 类对账异常明细（漏回款 25 / 重复入账 20 / 短款差额 30 / 无主流水 15，共 90 条），含异常类型、订单/流水号、渠道、金额、差额、备注 | 财务对账、业务追款 |
| `output/daily_summary.json` | 全系统唯一数字源：KPI、分渠道、91 天日趋势、异常汇总、库存清单、广告分析、QC 结果 | 03/04/05 三个下游模块 + QA |
| `output/经营对账与库存预警驾驶舱.xlsx` | 12 sheet：总览KPI、订单对账明细、流水核对、4 张异常表、SKU库存毛利、4 张 raw_* 原始数据 | 业务/财务直接用 Excel 复核 |
| `output/dashboard.html` | 单文件离线看板：KPI 卡片 + 5 组图 + 生成时间/口径版本号 | 演示、业务日报大屏 |
| `output/每日经营异常与整改建议日报.md` | 7 段结构化日报：核心结论、异常明细、库存风险 TOP、渠道诊断、整改行动项、口径说明、数字校验 | 老板/运营每日晨会 |
| `output/daily_report_number_check.log` | 日报“防幻觉”数字校验日志：未命中 JSON 的数字 token 逐条记录 | 质检、验证 AI 可控性 |

**`daily_summary.json` 关键结构**（键名锁定，下游依赖）：

```text
meta（生成时间/周期/币种/渠道/种子/engine）
kpis（订单数 5000/paid 4400/cancelled 250/refunded 350、GMV、COGS、佣金、到账、到账全量 received_total_all、广告、净毛利、净利率、退款率、结算缺口、ACOS/ROI/CVR、异常条数与金额、库存三口径计数：stock_status 8/6/26、slow_loss 6、R8 排名分层 8/6/6/20）
channel_metrics（分渠道：订单数、GMV、COGS、佣金、广告、净毛利、净利率、ACOS、CVR）
daily_trend（连续 91 天、无单日补 0；含 order_cnt_paid / gmv_paid / refund_cnt / payment_cnt / received_amount（全量流水含无主）/ received_amount_matched（仅匹配 paid）/ ad_cost）
anomalies（4 类异常的 cnt / amount + 合计）
inventory（断货/预警/慢滞销清单及 DOI、日均销量等）
ad_analysis（整体 ACOS/ROI/CVR + 分渠道）
qc（SQL vs Python 一致性、join 陷阱对照：naive join 虚增率）
```

---

## 9. 核心效果展示

> 以下截图为运行 `python run_all.py` 后对产出物的实拍，存放于 `docs/images/`。

### 9.1 离线看板 `output/dashboard.html`（至少 5 组图）

1. **分渠道 GMV 与净毛利对比**（柱状 + 折线双轴）：一眼看出哪个渠道“卖得多但不赚钱”。
2. **每日订单与回款趋势**（双折线，91 天补 0）：订单量和回款额是否同步；期末订单按 R2 账期截断归入 11-30，保证逐日加总 = 区间总额。
3. **广告 ACOS 与转化率**（柱 + 线 / 散点）：找到“花钱多、转化差”的投放组合。
4. **4 类对账异常金额分布**（饼图 + 柱状）：漏回款/重复入账/短款/无主流水各占多少。
5. **库存断货预警排行**（横向条形，DOI vs 采购周期）：哪些 SKU 会在采购周期内断货。

顶部还有 KPI 卡片区 + 生成时间 + 口径版本号，全部 HTML 直出，断网可看。

![离线驾驶舱：KPI 卡片 + 分渠道 GMV/净毛利 + 91 天订单与回款趋势](docs/images/dashboard.png)

### 9.2 Excel 驾驶舱 `output/经营对账与库存预警驾驶舱.xlsx`（12 sheet）

| 分类 | Sheet | 说明 |
|---|---|---|
| 汇总 | `总览KPI` | 五列：指标 / 公式值 / SQL基准值 / 差异 / 是否一致；公式全部 SUMIFS/COUNTIF 驱动 |
| 对账 | `订单对账明细` | 11 列固定（R7）：order_id / order_date / channel / sku / quantity / paid_amount 为值，回款笔数 / 回款合计 / 佣金合计 / 差额 / 异常类型为公式；恰好 4400 行（数据行 2..4401） |
| 对账 | `流水核对` | 每笔支付一行；`是否无主` 用 COUNTIF 判断订单是否存在 |
| 异常 | `异常-漏回款`、`异常-重复入账`、`异常-短款差额`、`异常-无主流水` | 4 类异常明细表，条件格式标红 |
| 库存 | `SKU库存毛利` | 近14天销量、日均销量、DOI、库存状态、毛利率、退货率、ACOS、净毛利、预警标记（全公式） |
| 原始 | `raw_orders`、`raw_payments`、`raw_products`、`raw_ad_spend` | 纯数据（值），供公式引用，**不得改成公式** |

格式：深色表头白字加粗、冻结首行、自适应列宽、金额 `#,##0.00`、比例 `0.00%`、条件格式（异常类型 ≠ 正常 红底、DOI < 采购周期 红底、退款率 ≥ 20% 橙底、断货风险 红底）、KPI 区数据条。

> `总览KPI` 的「是否一致」列全部为「一致」，即 Excel 公式重算结果与 SQLite 口径逐行对平；`SKU库存毛利` 用条件格式标出 8 断货 / 6 预警 / 6 慢滞销。

### 9.3 AI 日报 `output/每日经营异常与整改建议日报.md`（7 段结构）

1. 今日/本期核心结论（3 条）
2. 对账异常四类明细表
3. 库存风险 TOP 清单与补货建议
4. 渠道经营诊断
5. 整改行动项（负责角色 + 时限 + 优先级）
6. 数据口径与免责说明
7. 数字一致性校验结果（防幻觉）

日报输入**只允许**读 `daily_summary.json`，生成后还要把文中所有数字 token 与 JSON 数字集合（原值 / 2 位小数 / 千分位 / 百分比）比对，未命中的记入 `daily_report_number_check.log`，从机制上避免 AI“编数字”。

> 未配置 `DEEPSEEK_API_KEY` 时，日报顶部会打印降级提示，正文数字仍 100% 取自 `daily_summary.json`。

---

## 10. 口径、可信度与可复现性

### 10.1 口径版本

- 当前口径：**v1.2（BINDING）**（v1.0 首次锁定 → 八项基础裁定 → v1.2 补丁：R9–R11 澄清 + T5 无主流水去伪造，2026-11-23），唯一真源见 [`docs/metrics_definition.md`](docs/metrics_definition.md)。**代码 / `daily_summary.json` / Excel / 看板 / AI 日报 / 本文档版本号统一为 v1.2**。
- 口径变更纪律：任何模块发现口径冲突 → 先修订口径文档、再改代码；**禁止各模块自行改数**。
- 关键口径一览：25/20/30/15 四类异常；**库存三套口径（R11，严禁混用）**——`stock_status` 计数 = 断货 8 / 预警 6 / **正常 26**（6 个慢滞销按 DOI 公式必判“正常”，是正确行为）、慢滞销 = 6（三条件单独判定，且 ⊂ `stock_status='正常'`）、R8 **排名分层 = 8/6/6/20**（rank 15–34 为“正常层”20 个）；DOI 三档（`DOI < 采购周期` 断货风险、`采购周期 ≤ DOI < 安全库存天数` 预警、其余正常，无销量时 `DOI = 999` 哨兵）、净毛利 = GMV − COGS − 佣金 − 广告、`settlement_gap = GMV − 到账 − 佣金`。

**口径裁定全集：R1–R11 + T5 数据修复（也是质检的判定基准）**：

| 编号 | 裁定内容 | 为什么重要 |
|---|---|---|
| R1 | 订单状态**精确分配**：`paid = 4400`、`cancelled = 250`、`refunded = 350`；正常回款订单 4325 单，流水 `4325×1 + 20×2 + 30×1 + 0 + 15 = 4410` 行 | 让 5000/4410/25/20/30/15 五个断言同时成立，不是“碰巧对上” |
| R2 | `paid_date = min(order_date + lag, '2026-11-30')`，`lag ∈ [1,7]`，跨期末按**账期截断**归入 11-30（平台期末统一结算，不是造假） | 解决“末段订单到账日必然越界”的硬矛盾，并保证 91 天日趋势合计 = 区间总额 |
| R3 | 生成顺序锁定：订单 → 状态 → 慢滞销**等量置换** → 指认异常单 → 生成流水 → 14 天销量 → 赋库存 → 广告 | 强制退货率与“三类状态总数”不打架 |
| R4 | `refund_rate` 分母为 0 时取 `0.0`（Excel 用 `IFERROR`）；慢滞销只从“有订单的 SKU”取，强制退货 `ceil(订单数×30%)`，若总和 >300 降为 22% 并断言仍成立 | 消除 `#DIV/0!` 与“抽到 0 订单 SKU”的随机风险 |
| R5 | SKU 级净毛利 = `sku_gmv_paid − sku_cogs − sku_commission − sku_ad_cost`，其中佣金走 `pay_agg` 下钻（重复入账两行都计入） | 把利润口径下沉到 SKU，支撑“哪个 SKU 在亏钱”的商品运营结论 |
| R6 | `daily_trend` 增加 `received_amount_matched`；`payment_cnt/received_amount` 为**全量流水口径（含 15 条无主）**，另加 `kpis.received_total_all`；三条恒等式 QA 必验 | 同一屏里区分“银行到账视角”和“利润匹配视角”，避免两种到账混用 |
| R7 | Excel `订单对账明细` 固定 11 列（前 6 值、后 5 公式），数据行 2..4401 | 让 `SKU库存毛利` 能按 SKU 用 SUMIFS 下钻 |
| R8 | **排名分层**（≠ `stock_status`）：40 个 SKU 按近 14 天销量降序，rank 1–8 断货风险、9–14 库存预警、35–40 慢滞销、rank 15–34 为“正常层”20 个；Top8 `avg_daily_sales > 0` 断言 | 分层数量不靠运气，QA 可复现；注意它是“排名层”，不是 §R11 的状态计数 |
| R9 | 看板“离线无外链”只禁**外部资源引用**：`<script src=http…>`、`<link href=http…>`、`url(http…)`、`@import url(http…)` 四条正则命中数均为 0；正向断言内联 ECharts > 500KB、`echarts.init` 出现 ≥ 5 次、HTML 文件 > 1MB；ECharts 源码内约 6 处 SVG/XML 命名空间字符串不发起网络请求，登记后人工确认，不据此判失败 | 避免把源码字符串误判成外链，离线双击可看这件事才敢写进交付 |
| R10 | **不采纳**“把 11-30 订单整批置 cancelled”来规避日期矛盾 | 统一走 R2 账期截断：11-30 订单 `paid_date == order_date == 2026-11-30`，正常参与 GMV / 14 天销量 / DOI，不特殊剔除，也不制造“期末无成交”的空洞 |
| R11 | `stock_status` 计数与 R8 排名分层是两个口径，严禁混用或互相反推 | 三套分开说：`stock_status` = 断货 8 / 预警 6 / **正常 26**；慢滞销 = 6（⊂ 正常）；R8 排名分层 = 8/6/6/20。这是最容易混用、也最容易被追问的一处 |
| T5 | 无主流水构造**去伪造痕迹**：金额与正常回款**同分布**（均值约 ¥783 vs 正常约 ¥733，约 1.07 倍、不偏高）；订单号为 8000–30000 的**散落历史批次号段**（互不重复、非连号、非 9 开头） | 真实业务中无主流水无法靠金额分布或号段规律识别，杜绝“一眼看出是刻意埋点”，数据可信度更高 |

> 一句话记住版本：**v1.2 = v1.0 首锁 + 八项基础裁定 + R9–R11 澄清 + T5 去伪造**；5000/4410/3003/25/20/30/15/8/6/6 等确定性数字保持不变。

### 10.2 可复现性

- **固定随机种子 `SEED = 20261123`**：同环境重复运行，`daily_summary.json` 数字完全一致，QA 会重跑两次比对。
- 数据规模为确定性断言：`orders = 5000`（**paid 4400 / cancelled 250 / refunded 350**，R1）、`payments = 4410`、`products = 40`、`ad_spend = 3003`；异常 `25 / 20 / 30 / 15`（合计 90 条明细）；库存按 R11 三套口径分别断言：`stock_status` = 断货 8 / 预警 6 / **正常 26**、慢滞销 = 6（⊂ 正常）、R8 排名分层 = 8/6/6/20（rank 15–34 正常层，Top8 `avg_daily_sales > 0`）。
- 所有金额保留 2 位小数、比例为 4 位小数，SQL / pandas / Excel 三者允许误差 ≤ 0.01。

### 10.3 三方交叉校验（这个项目最值钱的部分）

1. **SQL vs Python**：两套口径**独立**实现，4 类异常比较的是 **ID 集合是否相等**（不是条数相等），KPI/渠道/每日/库存差异 `< 0.005`。
2. **Excel vs 数据库**：Excel 里全是真实公式，`CalculateFullRebuild` 后逐行断言“是否一致 = 一致”。
3. **独立质检**：第三方质检员不复用项目代码，自己用 sqlite3/pandas/Excel COM/Chrome headless 重算与验渲染。

### 10.4 一对多 JOIN 翻倍坑（踩坑证据）

`orders LEFT JOIN payments` 明细直连时，20 个“重复入账”订单的 `paid_amount` 会被计两次，GMV 虚增。正确写法必须**先按 order_id 聚合流水，再 LEFT JOIN**：

```sql
WITH pay_agg AS (
  SELECT order_id, COUNT(*) AS pay_cnt,
         ROUND(SUM(received_amount),2) AS recv_sum,
         ROUND(SUM(commission),2) AS comm_sum
  FROM payments GROUP BY order_id)
SELECT o.*, COALESCE(p.pay_cnt,0) ...
FROM orders o LEFT JOIN pay_agg p ON o.order_id = p.order_id
WHERE o.order_status = 'paid';
```

`daily_summary.json → qc.join_pitfall_guard` 里同时保存了“错误写法算出的 GMV（gmv_naive_join）”“正确 GMV（gmv_correct）”和“虚增率（inflate_rate）”，把这个坑变成可验证数字——**用一组可验证的数字说明“为什么要注意 JOIN 陷阱”，比空口描述有说服力得多**（具体数值以运行结果为准）。

### 10.5 断言机制（防“跑出来但算错了”）

`01` 脚本结束前、`02` 脚本交叉校验时都会 assert：行数与状态精确分配（5000 = 4400 paid + 250 cancelled + 350 refunded）、四类异常条数、库存三套口径（`stock_status` 8/6/26、慢滞销 6 ⊂ 正常、R8 排名分层 8/6/6/20 且 Top8 日均销量 > 0）、正常订单 `received + commission == paid_amount`（精确到分）、分渠道 GMV 之和等于总 GMV（±0.01）、R6 三条到账恒等式（`received_total_all = received_total + 无主流水金额` 等）。任一条不过直接抛异常，绝不输出“看起来对”的结果。

---

## 11. 已知边界与“不做的事”

**已知边界**：

- **数据是仿真生成的**，不是真实店铺数据。目的是用可控脏数据复现真实业务的四类对账差异与库存风险；所有数字均可复现、可追溯。
- **单币种（CNY）**：不涉及汇率换算与多平台结算币种差异。
- **库存为快照**：不含在途库存、多仓分布、批次/效期。
- **广告为归因模拟**：`converted_orders` 由仿真给出，不含真实归因窗口（7 天点击/1 天浏览等）。
- **日报为只读产物**：AI 只负责组织语言，数字全部来自 `daily_summary.json`，不做二次计算。

**明确不做的事（保持项目聚焦）**：

- 不做用户登录、权限、多租户、微服务、K8s 部署——这是工程问题，不是本项目的考核点。
- 不接真实电商平台 API/网银流水——涉及账号与合规，仿真数据足够证明分析能力。
- 不做实时流式对账——T+1 批量对账是这门业务的主流节奏。
- 不堆砌 BI 平台（Tableau/Superset）——单文件 HTML 更适合“双击即演示”。

---

## 12. 相关文档

- 📐 [指标口径定义 v1.2（BINDING）](docs/metrics_definition.md)：字段字典、公式、判定规则、SQL/Excel 双实现、JOIN 防翻倍、结算缺口恒等式，以及 R1–R11 口径裁定 + T5 无主流水去伪造说明。
- 🧾 质检：由独立第三方流程（不复用项目代码）用 sqlite3 / pandas / Excel COM / Chrome headless 重算与渲染验证，质检报告不随仓库发布。


