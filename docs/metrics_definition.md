# 跨境电商对账系统 · 指标口径定义 v1.2（BINDING）

> **本文件是本项目的口径定义 v1.2（BINDING），也是全项目口径的唯一真源。**
> 版本演进：v1.0 首次锁定 → v1.1 八项补充裁定（§8，R1–R8）→ v1.2 补丁（§8，R9–R11 + T5 数据修复）；**§8 优先于本文上文任何冲突表述**。
> SQL / Python / Excel / 看板 / AI 日报任一模块的字段、公式、判定规则，都以本文件（含 §8）为准；
> **发现口径冲突时，必须先修订本文档再改代码，禁止各模块自行改口径。**
> 口径版本：**v1.2**（2026-11-23：v1.0 首次锁定 → AMENDMENT v1.1 裁定 8 项 → v1.2 同步 R9–R11 澄清与 T5 无主流水构造修复）；随机种子：`SEED = 20261123`（全流程可复现）。

---

## 0. 通用约定

| 约定项 | 规定 | SQL 实现 | Excel 实现 |
|---|---|---|---|
| 金额精度 | `round(x, 2)`，两位小数，货币 CNY | `ROUND(x, 2)` | `ROUND(x,2)`、数字格式 `#,##0.00` |
| 数量 | 整数 | `INTEGER` / `SUM(quantity)` | 常规整数格式 |
| 比例 | 4 位小数（净利率/退款率） | `ROUND(x, 4)` | `ROUND(x,4)`，显示 `0.00%` |
| 日期 | TEXT，`YYYY-MM-DD`（ISO 字典序即可比较） | `BETWEEN '2026-11-17' AND '2026-11-30'` | 文本直接 `>=`/`<=` 比较（见 §3.4） |
| 渠道 | 仅三值：`Amazon`、`Ozon`、`独立站` | `IN ('Amazon','Ozon','独立站')` | 等值匹配 |
| 金额比较容差 | SQL vs Python vs Excel 允许 `|误差| ≤ 0.01`；KPI 一致性判定用 `< 0.005` | `ABS(a-b) < 0.005` | `IF(ABS(差异)<0.005,"一致","不一致")` |
| 哨兵值 | 分母为 0 时：`DOI=999.0`、`ACOS=999.0`；**禁止改成 0 或 NULL 参与比较** | `CASE WHEN denom=0 THEN 999.0` | `IF(denom=0,999,...)` |
| 到账日期 | `paid_date = min(order_date + lag, '2026-11-30')`，`lag ∈ [1,7]`（R2 账期截断口径，见 §1.3） | `DATE(MIN(...))` / Python `min()` | 由 02 输出到 raw_payments（纯值） |

**Excel 基准列序约定**（由 §5.3 已锁定的单元格引用反推，`03_export_excel.py` 按此列序导出，`raw_*` 为纯值）：

| 工作表 | 列序（A→） | 数据行区间 |
|---|---|---|
| `raw_orders` | order_id, order_date, channel, customer_id, sku, quantity, paid_amount, order_status | 2–5001 |
| `raw_payments` | payment_id, order_id, paid_date, received_amount, commission, pay_status | 2–4411（**已锁定 B=order_id、D=received_amount、E=commission**） |
| `raw_products` | sku, sku_name, category, purchase_cost, sale_price, current_stock, safety_stock_days, lead_time_days | 2–41 |
| `raw_ad_spend` | ad_date, channel, sku, impressions, clicks, converted_orders, ad_cost | 2–3004 |

> 派生表（订单对账明细 / 流水核对 / SKU库存毛利 / 总览KPI）的列序由 `03` 脚本实现；本文公式中 `[列名]` 表示该表对应列，落地时以实际列字母替换。**`订单对账明细` 的 11 列已由 R7 固定**（见 §2.5）。

**行数硬性断言（`01` 脚本结束前 assert、`02` 自检、QA 复验）**：
`orders = 5000`（paid **4400** / cancelled **250** / refunded **350**，R1）、`payments = 4410`、`products = 40`、`ad_spend = 3003`；异常 `漏回款 25 / 重复入账 20 / 短款差额 30 / 无主流水 15`（合计 90 条明细）；库存按 **R11 两套口径分开断言**——`stock_status` 三值计数 = **断货风险 8 / 库存预警 6 / 正常 26**；`slow_loss` 慢滞销 = **6**（且必为 `stock_status='正常'` 的子集）；R8 排名分层 = **8 断货 / 6 预警 / 6 慢滞销 / 20 正常层**（rank 15–34）。两套口径严禁混用或互相反推。

---

## 1. 数据表字段字典（`data/ecommerce.db`，SQLite）

### 1.1 products（40 行）

| 字段 | 类型 | 含义 | 取值域 | 示例 |
|---|---|---|---|---|
| sku | TEXT PRIMARY KEY | 商品编码 | `SKU-{品类2字母}-{3位序号}`，如 `SKU-EL-001` | `SKU-EL-001` |
| sku_name | TEXT | 商品名（中文） | 非空 | `无线蓝牙耳机` |
| category | TEXT | 品类 | 6 类：`3C数码`/`家居百货`/`美妆个护`/`服饰配件`/`户外运动`/`母婴玩具` | `3C数码` |
| purchase_cost | REAL | 采购成本/件 | > 0，且 `< sale_price` | `45.00` |
| sale_price | REAL | 售价/件 | > 0 | `129.00` |
| current_stock | INTEGER | 当前库存件数 | ≥ 0；**在订单生成之后按 §3.5 构造赋值** | `86` |
| safety_stock_days | INTEGER | 安全库存天数（目标覆盖天数） | > `lead_time_days` | `45` |
| lead_time_days | INTEGER | 采购周期天数（下单到入库） | > 0 | `15` |

### 1.2 orders（**恰好 5000 行**）

| 字段 | 类型 | 含义 | 取值域 | 示例 |
|---|---|---|---|---|
| order_id | TEXT PRIMARY KEY | 订单号 | `ORD-2026-{6位序号}`，序号 1..5000 | `ORD-2026-000001` |
| order_date | TEXT | 下单日期 | `2026-09-01` ~ `2026-11-30` | `2026-09-01` |
| channel | TEXT | 销售渠道 | `Amazon`/`Ozon`/`独立站` | `Amazon` |
| customer_id | TEXT | 客户号 | `CUST-{5位}`，800 个客户池 | `CUST-00001` |
| sku | TEXT | 外键 → products.sku | 40 个 SKU 之一 | `SKU-EL-001` |
| quantity | INTEGER | 数量 | 1..5（偏向 1） | `2` |
| paid_amount | REAL | 实付金额 | `round(qty × sale_price × (1 − 折扣), 2)`，折扣 `U(0.02,0.25)` | `241.78` |
| order_status | TEXT | 订单状态 | **`paid`=4400 / `cancelled`=250 / `refunded`=350（R1 精确分配，合计 5000）** | `paid` |

### 1.3 payments（**恰好 4410 行**）

| 字段 | 类型 | 含义 | 取值域 | 示例 |
|---|---|---|---|---|
| payment_id | TEXT PRIMARY KEY | 流水号 | `PAY-2026-{6位序号}` | `PAY-2026-000001` |
| order_id | TEXT | 关联订单号（**可能游离，不设外键约束**） | 正常为 orders.order_id；无主流水为 `ORD-2026-{6位}` 的**散落历史批次号段**：在 8000~30000 之间随机、互不重复、**禁止连号、禁止 9 开头号段**，orders 中不存在 | `ORD-2026-010793`（无主）/ `ORD-2026-000001`（正常） |
| paid_date | TEXT | 到账日期 | **`= min(order_date + lag, '2026-11-30')`**，`lag ∈ [1,7]`（R2 账期截断） | `2026-09-03` |
| received_amount | REAL | 实际到账金额 | ≥ 0 | `220.50` |
| commission | REAL | 平台佣金 | ≥ 0 | `21.28` |
| pay_status | TEXT | 流水状态 | `settled` / `pending` | `settled` |

**R2 账期截断口径（必须写进文档与看板注记）**：
`paid_date = min(order_date + lag, '2026-11-30')`，`lag ∈ [1,7]`。
- 常规订单：按订单日期滞后 1–7 天到账；
- **跨期末（11-24 之后）的订单：统一按账期截断归入 2026-11-30**，相当于平台在期末做统一结算。
- 这不是“改到账日造假”，而是明确写死的**账期截断规则**；其收益是所有流水日期都落在 `2026-09-01 ~ 2026-11-30` 内，保证「每日回款趋势」的 91 天合计与区间总额严格一致，QA 可以逐日加总核对。
- **R10 最终实现口径（覆盖“把 11-30 订单全部置 cancelled”的提案，不采纳）**：禁止用“整批置 cancelled”规避日期矛盾（会制造 11-30 无成交空洞，且与 250 条随机 cancelled 口径不符）。对 11-30 的订单，截断后 `paid_date == order_date == 2026-11-30`；11-30 当天的 paid 订单**正常参与 GMV、近 14 天销量与库存 DOI 计算，不得特殊剔除**。

**行数构成（对账范围 = `order_status='paid'` 的订单）**：

| 订单类型 | 每单流水行数 | 条数 |
|---|---|---|
| 正常回款订单 | 1 行 | paid 订单数 − 75 = **4325 单 → 4325 行** |
| 重复入账订单 | 2 行（**两行金额与佣金完全相同**） | 20 单 → 40 行 |
| 短款订单 | 1 行 | 30 单 → 30 行 |
| 漏回款订单 | 0 行 | 25 单 |
| 无主流水的游离流水 | 1 行 | 15 行（order_id 为 `ORD-2026-{6位}` 的**散落历史批次号段**：8000~30000 随机、互不重复、禁止连号与 9 开头号段，orders 中不存在） |
| `cancelled` / `refunded` 订单 | 0 行 | 不生成流水（口径明确：对账范围仅 paid 订单） |

> 合计：`4325 + 40 + 30 + 0 + 15 = 4410` 行（R1 断言）。
> 重复入账的两行流水均满足 `received + commission == paid_amount`，故单行看是“正常”的，只有按 order_id 聚合到 2 笔才能识别——这是它难被肉眼发现的原因。
> **T5 无主流水构造（去伪造痕迹）**：15 行无主流水的**金额与正常回款同分布**（样本均值约 ¥783.46，正常回款约 ¥732.52，约 1.07 倍，不偏高），订单号采用**散落历史批次号段**（8000~30000、互不重复、禁止连号、禁止 9 开头）。目的：真实业务中“无主流水”本来就无法靠金额分布或号段规律区分，**不得出现“无主流水金额显著偏高 / 号段一眼可辨”的刻意造假痕迹**。

### 1.4 ad_spend（**91 天 × 3 渠道 × 11 个 SKU = 3003 行**）

| 字段 | 类型 | 含义 | 取值域 | 示例 |
|---|---|---|---|---|
| ad_date | TEXT | 广告日期 | `2026-09-01` ~ `2026-11-30`，91 天全覆盖 | `2026-09-01` |
| channel | TEXT | 投放渠道 | `Amazon`/`Ozon`/`独立站` | `Ozon` |
| sku | TEXT | 外键 → products.sku | 每天每渠道随机抽 11 个 SKU | `SKU-HM-007` |
| impressions | INTEGER | 曝光量 | 正整数 | `12000` |
| clicks | INTEGER | 点击量 | `≤ impressions` | `360` |
| converted_orders | INTEGER | 归因转化订单数 | `≤ clicks` | `18` |
| ad_cost | REAL | 广告花费 | ≥ 0 | `152.40` |

> 构造要求：40 个 SKU 在 91 天里 **都要被覆盖到**（每天每渠道随机抽 11 个 SKU，抽满 3003 行），保证每个 SKU 至少出现约 40 次。
> 慢滞销 6 个 SKU 的广告花费按 `3.5 × attributed_gmv` 覆盖赋值（R3 第 ⑧ 步），保证 `acos = 3.5 > margin_rate` 稳定命中。

### 1.5 R1 订单状态精确分配与行数自洽

- 订单状态：`paid = 4400`、`cancelled = 250`、`refunded = 350`（合计 5000）。
- 对账范围内流水行数 `= 4325×1 + 20×2 + 30×1 + 0 + 15 = 4410` ✅；若 paid 不是 4400，任一行数断言必破。
- `daily_summary.json` 的 `kpis.order_cnt_paid` **必须等于 4400**、`order_cnt_cancelled = 250`、`order_cnt_refunded = 350`。
- 600 个非 paid 订单 = 250 cancelled + 350 refunded，均不生成流水。
- 状态分配必须走 R3 顺序（§3.5），其中慢滞销退货率用“等量置换”实现，**不改变三类总数**。

---

## 2. 对账口径

### 2.1 对账范围

- **仅 `order_status='paid'` 的订单**（4400 单）。`cancelled` / `refunded` 订单不生成流水、不参与对账。
- 无主流水是“流水侧”异常，**不要求**其 order_id 在 orders 中存在。

### 2.2 四类异常：判定条件、金额口径、条数

| # | 异常类型 | 判定（对 paid 订单，**按序唯一归类**） | 条数 | 金额口径 | `reconcile_anomalies.csv` 的 `diff_amount` |
|---|---|---|---|---|---|
| ① | `漏回款` | 该 order_id 在 payments 中**笔数 = 0** | **25** | `= paid_amount`（应收未收全额） | `= paid_amount` |
| ② | `重复入账` | 该 order_id 在 payments 中**笔数 ≥ 2**（两行金额与佣金完全相同） | **20** | `= SUM(received) − (paid_amount − SUM(commission))`，化简后 `= paid_amount` | `= 超额金额`（即上式） |
| ③ | `短款差额` | 笔数 = 1 **且** `diff = ROUND(paid_amount − received − commission, 2) > 0.01` | **30** | `= diff`（缺口 `= paid × U(0.08,0.18)`，且 `≥ 1.00`） | `= 缺口 diff` |
| ④ | `无主流水` | `payments.order_id` 在 orders 中**不存在** | **15** | `= received_amount`（逐行） | `= received_amount` |

**归类优先级（互斥，逐条订单只落一类）**：`漏回款 > 重复入账 > 短款差额 > 正常`。

### 2.3 归类伪代码（Python / Excel 共用逻辑）

```text
# 先按 order_id 聚合流水（防一对多翻倍，见 §5）
pay_agg = payments.groupby('order_id').agg(
    pay_cnt = ('payment_id', 'count'),
    recv_sum = ('received_amount', 'sum'),
    comm_sum = ('commission', 'sum'))

for o in paid_orders:                      # 仅 order_status == 'paid'
    cnt  = pay_agg.get(o.order_id, 0)      # 无流水 → 0
    recv = pay_agg.get(o.order_id, 0)
    comm = pay_agg.get(o.order_id, 0)
    diff = ROUND(o.paid_amount - recv - comm, 2)
    if cnt == 0:                 anomaly = '漏回款',    amount = o.paid_amount
    elif cnt >= 2:               anomaly = '重复入账',  amount = recv - (o.paid_amount - comm)
    elif diff > 0.01:            anomaly = '短款差额',  amount = diff
    else:                        anomaly = '正常',      amount = 0

for p in payments:                          # 流水侧独立扫描
    if p.order_id not in orders: anomaly = '无主流水', amount = p.received_amount
```

**正常订单强校验**：`ROUND(received + commission − paid_amount, 2) == 0`（精确到分，diff 恰为 0）。

### 2.4 SQL 实现（核心：先聚合再 LEFT JOIN）

```sql
-- ① 回款聚合子查询：一个 order_id 只产出一行
WITH pay_agg AS (
  SELECT order_id,
         COUNT(*)                        AS pay_cnt,
         ROUND(SUM(received_amount), 2)  AS recv_sum,
         ROUND(SUM(commission), 2)       AS comm_sum
  FROM payments
  GROUP BY order_id
),
-- ② 对账明细：paid 订单 LEFT JOIN 聚合结果，不翻倍
recon AS (
  SELECT o.order_id, o.channel, o.order_date, o.paid_amount,
         COALESCE(p.pay_cnt, 0)                                   AS pay_cnt,
         COALESCE(p.recv_sum, 0)                                  AS recv_sum,
         COALESCE(p.comm_sum, 0)                                  AS comm_sum,
         ROUND(o.paid_amount - COALESCE(p.recv_sum,0)
               - COALESCE(p.comm_sum,0), 2)                       AS diff
  FROM orders o
  LEFT JOIN pay_agg p ON o.order_id = p.order_id
  WHERE o.order_status = 'paid'
)
-- ③ 四类异常（订单侧用 CASE，流水侧单独 UNION）
SELECT '漏回款' AS anomaly_type, order_id, paid_amount AS amount
FROM recon WHERE pay_cnt = 0
UNION ALL
SELECT '重复入账', order_id, ROUND(recv_sum - (paid_amount - comm_sum), 2)
FROM recon WHERE pay_cnt >= 2
UNION ALL
SELECT '短款差额', order_id, diff
FROM recon WHERE pay_cnt = 1 AND diff > 0.01
UNION ALL
SELECT '无主流水', order_id, received_amount
FROM payments WHERE order_id NOT IN (SELECT order_id FROM orders);
```

### 2.5 Excel 实现（`订单对账明细`，R7 固定 11 列）

**列清单（顺序固定，前 6 列为值、后 5 列为公式）**：

`order_id, order_date, channel, sku, quantity, paid_amount, 回款笔数, 回款合计, 佣金合计, 差额, 异常类型`

**行数**：= paid 订单数 = **4400**，数据行固定为 **2..4401**（R7）。

| 公式列 | Excel 公式 |
|---|---|
| 回款笔数 | `=COUNTIF(raw_payments!$B$2:$B$4411, $A2)` |
| 回款合计 | `=ROUND(SUMIFS(raw_payments!$D$2:$D$4411, raw_payments!$B$2:$B$4411, $A2), 2)` |
| 佣金合计 | `=ROUND(SUMIFS(raw_payments!$E$2:$E$4411, raw_payments!$B$2:$B$4411, $A2), 2)` |
| 差额 | `=ROUND([paid_amount]-[回款合计]-[佣金合计], 2)` |
| 异常类型 | `=IF([回款笔数]=0,"漏回款",IF([回款笔数]>=2,"重复入账",IF([差额]>0.01,"短款差额","正常")))` |

> `$A` 固定为 order_id（相对行引用），向下填充到第 4401 行。该表同时是 `SKU库存毛利` 做 SKU 下钻（GMV / 佣金）的数据源（R5/R7）。

### 2.6 无主流水 Excel 实现（`流水核对`）

每笔支付一行（4410 行）：

| 公式列 | Excel 公式 |
|---|---|
| 是否无主 | `=IF(COUNTIF(raw_orders!$A$2:$A$5001, $B2)=0, "是", "否")` |
| 无主金额 | `=IF([是否无主]="是", [received_amount], 0)` |

### 2.7 异常产出口径（`output/reconcile_anomalies.csv`）

列顺序固定：`anomaly_type, order_id, payment_id, channel, order_date, paid_amount, received_amount, commission, diff_amount, remark`

- 漏回款 / 重复入账 / 短款差额：**一行一单**（channel、order_date 取订单；payment_id 为空或取第一笔；received_amount、commission 取聚合值）。
- 无主流水：**一行一笔支付**（channel 留空，`pay_status` 写入 remark）。
- `diff_amount`：漏回款 = paid_amount；重复入账 = 超额金额；短款 = 缺口；无主流水 = received_amount。

---

## 3. 库存与 SKU 指标口径

### 3.1 近 14 天窗口与 DOI

- 窗口：`2026-11-17` ~ `2026-11-30`（**含首尾，共 14 天**），**只统计 `paid` 订单的量**（数量，不是订单数）。
- `recent_units_14d = SUM(orders.quantity)`，条件 `order_status='paid'` 且 `order_date ∈ [2026-11-17, 2026-11-30]`。
- `avg_daily_sales = ROUND(recent_units_14d / 14.0, 4)`。
- `doi_days = ROUND(current_stock / avg_daily_sales, 2)`；**若 `avg_daily_sales = 0` → `doi_days = 999.0`（哨兵值，代表“近 14 天无销量”）**。
  - 哨兵语义：999 是“分母为零”的显式标记，参与比较时表现为“可售天数极长”（因此 `999 ≥ 60` 会被判为滞销，`999 ≥ safety_stock_days` 会被判为 `正常`）；**禁止把它改成 0 / NULL**，否则状态判定全错。

**SQL**：

```sql
WITH recent AS (
  SELECT o.sku, SUM(o.quantity) AS recent_units_14d
  FROM orders o
  WHERE o.order_status = 'paid'
    AND o.order_date BETWEEN '2026-11-17' AND '2026-11-30'
  GROUP BY o.sku
)
SELECT p.sku, p.current_stock, COALESCE(r.recent_units_14d, 0) AS recent_units_14d,
       ROUND(COALESCE(r.recent_units_14d,0) / 14.0, 4)          AS avg_daily_sales,
       CASE WHEN COALESCE(r.recent_units_14d,0) = 0 THEN 999.0
            ELSE ROUND(p.current_stock / (COALESCE(r.recent_units_14d,0)/14.0), 2) END AS doi_days,
       p.lead_time_days, p.safety_stock_days
FROM products p
LEFT JOIN recent r ON p.sku = r.sku;
```

### 3.2 库存三档状态判定

```text
if doi_days < lead_time_days:          stock_status = "断货风险"   # 恰好 8 个
elif doi_days < safety_stock_days:     stock_status = "库存预警"   # 恰好 6 个（等价于 lead_time_days <= doi_days < safety_stock_days）
else:                                  stock_status = "正常"       # 其余
```

**Excel**（`SKU库存毛利`）：

```excel
库存状态 =IF([DOI]<[采购周期天数],"断货风险",IF([DOI]<[安全库存天数],"库存预警","正常"))
```

> **R11：`stock_status` 三值计数与 R8 排名分层是两个口径，严禁混用。** 按上面 DOI 公式，数据集实际 `stock_status` 计数 = **断货风险 8 / 库存预警 6 / 正常 26**——那 6 个慢滞销 SKU 属于“库存过量”，`DOI≈90 ≥ safety_stock_days`，按公式**必然判为「正常」**（这是正确行为，不是 bug）。「正常层 20」指的是 **R8 排名分层里 rank 15–34 的 20 个 SKU**，与 `stock_status` 计数不是一回事。慢滞销必须用三条件单独判：`refund_rate>=0.20 AND acos>margin_rate AND doi_days>=60`，结果恰为 6 个，且必定是 `stock_status='正常'` 的子集。

### 3.3 SKU 其他指标

| 指标 | 公式 | SQL | Excel |
|---|---|---|---|
| `refund_rate`（退货率） | 该 SKU `refunded` 订单数 / 该 SKU 全部订单数（分母含 paid+cancelled+refunded）；**订单数为 0 时 `refund_rate = 0.0`（R4）** | `CASE WHEN COUNT(*)=0 THEN 0.0 ELSE ROUND(refunded/COUNT(*),4) END` | `=IFERROR(ROUND([退款订单数]/[全部订单数],4),0)` |
| `margin_rate`（毛利率） | `(sale_price − purchase_cost) / sale_price` | `ROUND((sale_price-purchase_cost)/sale_price, 4)` | `=ROUND(([售价]-[采购成本])/[售价],4)` |
| `attributed_gmv`（归因GMV） | `SUM(ad_spend.converted_orders × products.sale_price)` 按 SKU 汇总 | `SUM(a.converted_orders * p.sale_price)` | `=ROUND(SUMIFS(raw_ad_spend![converted_orders],[sku列],$A2)*[售价],2)` |
| `acos` | `ad_cost 汇总 / attributed_gmv`；`attributed_gmv = 0` 时 **`acos = 999.0` 哨兵** | `CASE WHEN gmv=0 THEN 999.0 ELSE ROUND(ad_cost/gmv,4) END` | `=IF([归因GMV]=0,999,ROUND([广告花费]/[归因GMV],4))` |
| `is_slow_moving`（滞销） | `doi_days >= 60`（布尔） | `doi_days >= 60` | `=IF([DOI]>=60,"是","否")` |
| `is_slow_loss`（慢滞销亏损） | `refund_rate >= 0.20` **AND** `acos > margin_rate` **AND** `is_slow_moving` | 三个条件 `AND` | `=IF(AND([退货率]>=0.2,[ACOS]>[毛利率],[DOI]>=60),"是","否")` |

### 3.4 Excel 文本日期的 14 天窗口写法

`raw_orders.order_date` 是 TEXT（`YYYY-MM-DD`），Excel 中优先用 SUMPRODUCT 做文本比较（最稳）：

```excel
近14天销量 =ROUND(SUMPRODUCT(
    (raw_orders!$E$2:$E$5001=$A2)
  * (raw_orders!$H$2:$H$5001="paid")
  * (raw_orders!$B$2:$B$5001>="2026-11-17")
  * (raw_orders!$B$2:$B$5001<="2026-11-30")
  *  raw_orders!$F$2:$F$5001),2)

日均销量 =ROUND([近14天销量]/14,4)
DOI      =IF([日均销量]=0,999,ROUND([当前库存]/[日均销量],2))
```

等价 SUMIFS（ISO 文本可字典序比较，二选一，`03` 脚本统一用一种并全表一致）：

```excel
=ROUND(SUMIFS(raw_orders!$F$2:$F$5001,raw_orders!$E$2:$E$5001,$A2,
              raw_orders!$H$2:$H$5001,"paid",
              raw_orders!$B$2:$B$5001,">="&"2026-11-17",
              raw_orders!$B$2:$B$5001,"<="&"2026-11-30"),2)
```

### 3.5 生成顺序（R3，强约束）与库存确定性分层（R8）

**R3 生成顺序（`01_generate_data.py` 必须照此顺序，防止数量断言互相打架）**：

```text
① 生成 40 products（成本 / 售价 / 安全库存天数 / 采购周期）
② 生成 5000 orders（日期 / 渠道 / 客户 / SKU / 数量 / 实付），此时全为占位状态
③ 分配状态：随机序 → 精确 250 cancelled、350 refunded、其余 4400 paid（R1）
④ 慢滞销 6 个 SKU 的退货率置换：把这 6 个 SKU 的部分 paid 改成 refunded，
   同时把等量的其他 SKU 的 refunded 改回 paid —— 三类总数保持不变（等量置换，不是新增退货）
⑤ 从 paid 订单中指认 25 漏回款 / 20 重复入账 / 30 短款 的 order_id（三者互不重叠）
⑥ 按 §1.3 生成 4410 条流水（paid_date 按 R2 截断）
⑦ 由最终 paid 订单算近 14 天销量 → 赋 current_stock（R8：8/6/6/20 分层）
⑧ 生成 ad_spend 3003 行，并对慢滞销 6 个 SKU 覆盖 ad_cost = 3.5 × attributed_gmv
```

**R8 库存分层（40 个 SKU 按 `recent_units_14d` 降序排名，确定性）**：

| 排名 | 分层 | current_stock 赋值 | 结果校验 |
|---|---|---|---|
| 1–8 | **断货风险** | `max(3, floor(avg_daily_sales × lead_time_days × 0.4))` | `DOI < lead_time_days`；且 Top8 的 `avg_daily_sales` 必须全部 > 0 |
| 9–14 | **库存预警** | `safety_stock_days = lead_time_days + 15`；`current_stock = floor(avg_daily_sales × (lead_time_days + 7))` | `lead_time_days ≤ DOI < safety_stock_days` |
| 35–40 | **慢滞销** | `current_stock = max(50, floor(avg_daily_sales × 90))`（且从“**有订单**的 SKU”中取，R4） | `refund_rate ≥ 0.20`、`acos > margin_rate`、`DOI ≥ 60` |
| 其余 20 | **正常** | `current_stock = floor(avg_daily_sales × (safety_stock_days + 15))`；`avg=0` 时给 `500` | `DOI ≥ safety_stock_days` |

> **R11 口径提醒**：本表的“其余 20”是 **R8 排名分层**里的 20 个 SKU（rank 15–34），它们的 `stock_status` 均为 `正常`；但数据集整体 `stock_status` 计数是 **正常 26**（包含 6 个慢滞销）。两处“20 / 26”不是矛盾，是两个口径，QA 断言时必须分开验（见 §6 第 6 条）。

**R4 退货率除零与强制退货比例**：

- 慢滞销 6 个 SKU 必须从「**有订单**的 SKU」中按近 14 天销量升序取前 6 个（即排名 35–40 且订单数 > 0），规避 `0/0`。
- 强制退货数 `= ceil(该 SKU 订单数 × 0.30)`，使 `refund_rate = 0.30 ≥ 0.20`；若 `sum(forced) > 300` 则降为 `0.22`（仍 ≥ 0.20）并 assert 仍成立。
- `refund_rate` 分母为 0 时按 `0.0` 处理（SQL `CASE`、pandas `fillna(0)`、Excel `IFERROR(...,0)` 三处一致）。
- 备注：R3 第 ④ 步“等量置换”保证 250/350/4400 三类总数不变，这是“强制退货率”与“行数断言”不打架的关键。

**R5 SKU 级净毛利（补定义）**：

```text
sku_net_profit = sku_gmv_paid − sku_cogs − sku_commission − sku_ad_cost
```

- `sku_gmv_paid`：该 SKU 的 paid 订单 `paid_amount` 合计；
- `sku_cogs`：该 SKU 的 paid 订单 `quantity × purchase_cost` 合计；
- `sku_commission`：该 SKU 的 paid 订单在 `pay_agg` 中的佣金合计（**重复入账两行都计入**）；
- `sku_ad_cost`：`ad_spend` 中该 SKU 的 `ad_cost` 合计。

**Excel 实现（`SKU库存毛利` 按 SKU 下钻，R5+R7）**：

```excel
sku_gmv        =ROUND(SUMIFS(订单对账明细![paid_amount], 订单对账明细![sku], $A2),2)
sku_cogs       =ROUND(SUMPRODUCT((raw_orders!$E$2:$E$5001=$A2)*(raw_orders!$H$2:$H$5001="paid")*raw_orders!$F$2:$F$5001)*[采购成本],2)
sku_commission =ROUND(SUMIFS(订单对账明细![佣金合计], 订单对账明细![sku], $A2),2)
sku_ad_cost    =ROUND(SUMIFS(raw_ad_spend!$G$2:$G$3004, raw_ad_spend!$C$2:$C$3004, $A2),2)
净毛利         =ROUND([sku_gmv]-[sku_cogs]-[sku_commission]-[sku_ad_cost],2)
```

---

## 4. 经营指标口径（全系统唯一版本）

对账/经营范围：`orders` 中 `order_status='paid'` 的 4400 单（下称 paid 订单）。

| 指标 | 公式 | SQL | Excel（公式值） |
|---|---|---|---|
| `gmv_paid` | `SUM(orders.paid_amount)` where `status='paid'` | `ROUND(SUM(paid_amount),2)` | `=ROUND(SUMIFS(raw_orders!$G$2:$G$5001,raw_orders!$H$2:$H$5001,"paid"),2)` |
| `cogs` | `SUM(orders.quantity × products.purchase_cost)` where `status='paid'` | 见下 SQL | `=ROUND(SUM(SKU库存毛利![sku_cogs]),2)`（40 个 SKU 的 sku_cogs 合计 = 全部 paid 订单 COGS） |
| `commission_total` | `SUM(payments.commission)`，仅限能关联到 paid 订单的流水（**重复入账两行都计入**） | 见下 SQL | `=ROUND(SUM(订单对账明细![佣金合计]),2)` |
| `received_total` | `SUM(payments.received_amount)`，同上口径（仅匹配到 paid 订单） | 见下 SQL | `=ROUND(SUM(订单对账明细![回款合计]),2)` |
| `received_total_all` | `SUM(全部 payments.received_amount)`，**含 15 条无主流水**（R6，“银行到账视角”） | `ROUND(SUM(received_amount),2)` | `=ROUND(SUM(raw_payments!$D$2:$D$4411),2)` |
| `ad_cost_total` | `SUM(ad_spend.ad_cost)`（全部 3003 行，不分渠道） | `ROUND(SUM(ad_cost),2)` | `=ROUND(SUM(raw_ad_spend!$G$2:$G$3004),2)` |
| `net_profit`（净毛利） | `gmv_paid − cogs − commission_total − ad_cost_total` | 见下 | `=ROUND([GMV]-[COGS]-[佣金]-[广告],2)` |
| `net_margin_rate` | `net_profit / gmv_paid`，保留 4 位小数 | `ROUND(x,4)` | `=ROUND([净毛利]/[GMV],4)` |
| `refund_rate`（全局） | `refunded 订单数 / 全部订单数`，保留 4 位（=350/5000） | `ROUND(refunded_cnt/5000.0,4)` | `=ROUND(COUNTIF(raw_orders!$H$2:$H$5001,"refunded")/5000,4)` |
| `settlement_gap_total` | `ROUND(gmv_paid − received_total − commission_total, 2)` | 见下 | `=ROUND([GMV]-[到账]-[佣金],2)` |
| `overall_acos` | `ad_cost_total / attributed_gmv_total` | 同 | `=ROUND([广告]/[归因GMV],4)` |
| `overall_roi` | `attributed_gmv_total / ad_cost_total` | 同 | `=ROUND([归因GMV]/[广告],4)` |
| `overall_cvr` | `SUM(converted_orders) / SUM(clicks)` | 同 | `=ROUND(SUM(raw_ad_spend!$F$2:$F$3004)/SUM(raw_ad_spend!$E$2:$E$3004),4)` |

**SQL（KPI 一屏算完；注意所有“订单×流水”指标都走 pay_agg 聚合）**：

```sql
WITH pay_agg AS (
  SELECT order_id,
         COUNT(*)                        AS pay_cnt,
         ROUND(SUM(received_amount), 2)  AS recv_sum,
         ROUND(SUM(commission), 2)       AS comm_sum
  FROM payments GROUP BY order_id
),
paid AS (
  SELECT o.order_id, o.paid_amount, o.quantity, p.purchase_cost
  FROM orders o JOIN products p ON o.sku = p.sku
  WHERE o.order_status = 'paid'
)
SELECT
  ROUND(SUM(paid_amount), 2)                                  AS gmv_paid,
  ROUND(SUM(quantity * purchase_cost), 2)                     AS cogs,
  (SELECT ROUND(SUM(pa.comm_sum),2) FROM paid p
     JOIN pay_agg pa ON p.order_id = pa.order_id)             AS commission_total,
  (SELECT ROUND(SUM(pa.recv_sum),2) FROM paid p
     JOIN pay_agg pa ON p.order_id = pa.order_id)             AS received_total,
  (SELECT ROUND(SUM(ad_cost),2) FROM ad_spend)                AS ad_cost_total,
  (SELECT ROUND(SUM(received_amount),2) FROM payments)        AS received_total_all
FROM paid;
```

`net_profit = gmv_paid − cogs − commission_total − ad_cost_total`；`overall_acos = ad_cost_total / attributed_gmv_total`，其中 `attributed_gmv_total = SUM(ad_spend.converted_orders × products.sale_price)`（全表）。

**分渠道口径**：订单侧指标（订单数、GMV、COGS、佣金、到账、净毛利）按 `orders.channel` 归属；广告侧指标（广告花费、归因GMV、ACOS、CVR）按 `ad_spend.channel`。分渠道 GMV 之和必须等于总 GMV（±0.01）。

### 4.1 `settlement_gap` 交叉校验恒等式（QA 必验）

定义：`settlement_gap_total = ROUND(gmv_paid − received_total − commission_total, 2)`。

对每个 paid 订单，其缺口贡献 `= paid_amount − recv_sum − comm_sum`：漏回款贡献 `paid`，短款贡献 `diff`，重复入账贡献 `paid − 2×paid = −paid`（因重复流水两行均满足 `received + commission = paid`），正常订单贡献 `0`。故恒等式成立：

```text
settlement_gap_total
  = 漏回款金额 + 短款差额金额 − 重复入账超额金额
    （允许 |误差| ≤ 0.01）

其中：重复入账超额金额 = SUM(received) − (paid_amount − SUM(commission))
                      = 重复入账订单的 paid_amount 之和
```

Excel 侧等价校验（`订单对账明细` 的 `差额` 列）：

```excel
=ROUND(SUMIF(订单对账明细![异常类型],"漏回款",订单对账明细![paid_amount])
     + SUMIF(订单对账明细![异常类型],"短款差额",订单对账明细![差额])
     + SUMIF(订单对账明细![异常类型],"重复入账",订单对账明细![差额]),2)
```

> 15 条无主流水**不进入** `received_total` / `commission_total` / `settlement_gap`（它们关联不到 paid 订单），只在对账异常清单中单独列示金额，避免污染结算缺口。

### 4.2 总览KPI 的“是否一致”判定（§5.3 锁定）

`总览KPI` 五列结构：`指标 | 公式值 | SQL基准值 | 差异 | 是否一致`。
`公式值` 全部来自 `订单对账明细` / `流水核对` / `SKU库存毛利` 的 COUNTIF/SUMIF/SUMIFS；`SQL基准值` 由 Python 从 `output/daily_summary.json` 写入；`是否一致 =IF(ABS(差异)<0.005,"一致","不一致")`。
QA 会在 Excel 中 `CalculateFullRebuild` 后逐行断言全部“一致”。

### 4.3 每日趋势的流水双口径（R6，原 §5.2 未定义）

`daily_trend` 每行字段（顺序固定）：

```text
date, order_cnt_paid, gmv_paid, refund_cnt, payment_cnt,
received_amount, received_amount_matched, ad_cost
```

| 字段 | 口径 |
|---|---|
| `order_cnt_paid` | 当日 paid 订单数（按 order_date） |
| `gmv_paid` | 当日 paid 订单实付 GMV（按 order_date） |
| `refund_cnt` | 当日 refunded 订单数（按 order_date） |
| `payment_cnt` | 当日全部流水笔数（**含 15 条无主流水**，按 paid_date，“银行到账视角”） |
| `received_amount` | 当日全部流水到账额（**含无主**，按 paid_date） |
| `received_amount_matched` | 仅**已匹配 paid 订单**的当日到账额（利润口径） |
| `ad_cost` | 当日广告花费（按 ad_date） |

**R6 恒等式（QA 必验，允许 ±0.01）**：

```text
kpis.received_total_all == received_total + 无主流水金额
SUM(daily_trend.received_amount) == received_total_all
SUM(daily_trend.received_amount_matched) == received_total
并且 daily_trend 必须连续 91 天全覆盖（无单日补 0）
```

**SQL 骨架**：

```sql
WITH RECURSIVE cal(d) AS (
  SELECT '2026-09-01'
  UNION ALL SELECT date(d, '+1 day') FROM cal WHERE d < '2026-11-30'
),
pay_by_date AS (
  SELECT paid_date AS d, COUNT(*) AS cnt, ROUND(SUM(received_amount),2) AS amt
  FROM payments GROUP BY paid_date
),
pay_matched AS (
  SELECT p.paid_date AS d, ROUND(SUM(p.received_amount),2) AS amt
  FROM payments p JOIN orders o ON p.order_id = o.order_id
  WHERE o.order_status = 'paid' GROUP BY p.paid_date
)
SELECT cal.d,
  (SELECT COUNT(*) FROM orders o WHERE o.order_status='paid'  AND o.order_date=cal.d) AS order_cnt_paid,
  (SELECT ROUND(SUM(o.paid_amount),2) FROM orders o WHERE o.order_status='paid' AND o.order_date=cal.d) AS gmv_paid,
  (SELECT COUNT(*) FROM orders o WHERE o.order_status='refunded' AND o.order_date=cal.d) AS refund_cnt,
  COALESCE(pd.cnt,0) AS payment_cnt,
  COALESCE(pd.amt,0) AS received_amount,
  COALESCE(pm.amt,0) AS received_amount_matched,
  (SELECT ROUND(SUM(ad_cost),2) FROM ad_spend a WHERE a.ad_date=cal.d) AS ad_cost
FROM cal
LEFT JOIN pay_by_date pd ON cal.d = pd.d
LEFT JOIN pay_matched pm ON cal.d = pm.d
ORDER BY cal.d;
```

---

## 5. 一对多 JOIN 陷阱（必须按此写法，双向都要防）

**错误写法**：`orders LEFT JOIN payments` 明细级 JOIN，会让重复入账订单的 `paid_amount` 被算两次（甚至 91 天趋势、分渠道 GMV 全部虚增）。Python 侧 `orders.merge(payments, how='left')` 后直接 `sum(paid_amount)` 同理。

**正确写法**：先子查询按 `order_id` 聚合回款，再 LEFT JOIN（与 §2.4、§4 一致）：

```sql
WITH pay_agg AS (
  SELECT order_id,
         COUNT(*)                        AS pay_cnt,
         ROUND(SUM(received_amount), 2)  AS recv_sum,
         ROUND(SUM(commission), 2)       AS comm_sum
  FROM payments GROUP BY order_id)
SELECT o.*, COALESCE(p.pay_cnt,0) AS pay_cnt, COALESCE(p.recv_sum,0) AS recv_sum
FROM orders o LEFT JOIN pay_agg p ON o.order_id = p.order_id
WHERE o.order_status = 'paid';
```

```python
# Python 侧同理
pay_agg = payments.groupby('order_id').agg(
    pay_cnt=('payment_id','count'),
    recv_sum=('received_amount','sum'),
    comm_sum=('commission','sum')).reset_index()
orders = orders.merge(pay_agg, how='left', on='order_id')
orders[['pay_cnt','recv_sum','comm_sum']] = orders[['pay_cnt','recv_sum','comm_sum']].fillna(0)
# 禁止：orders.merge(payments 明细) 之后再 sum(paid_amount)
```

**为什么要聚合**：重复入账的 20 个订单每单 2 行流水，**金额、佣金都要按订单加总（两行都计入）**，但 `paid_amount` 只能计 1 次。聚合后一个 order_id 恰好一行，两个方向都不会翻倍；`sku_commission`（R5）也必须在 `pay_agg` 之后下钻到 SKU。

**踩坑证据（`daily_summary.json → qc.join_pitfall_guard`）**：

```text
gmv_naive_join = 用错误写法算出的 GMV（重复入账订单 paid_amount 被计 2 次）
gmv_correct     = gmv_paid
inflate_rate    = ROUND((gmv_naive_join - gmv_correct) / gmv_correct, 4)
```

理论虚增额 = 20 个重复入账订单的 `paid_amount` 之和（因为每单被多算 1 遍）；`inflate_rate` 是把这个坑写成可验证数字的证据，必须写进 README 与看板注记。

---

## 6. 验收清单（每个公式两种实现都必须跑通）

| # | 验收点 | SQL | Excel | 判定 |
|---|---|---|---|---|
| 1 | 订单状态精确分配 | `GROUP BY order_status` | `COUNTIF(raw_orders!H, "paid"/"cancelled"/"refunded")` | 4400 / 250 / 350，合计 5000（R1） |
| 2 | 4 类异常条数 | 25/20/30/15，合计 90 | `COUNTIF(异常类型)` 四行 | 数量相等且**ID 集合相等**（SQL vs pandas vs Excel） |
| 3 | `gmv_paid` | CTE 计算 | 明细 `paid_amount` SUM | 差 `< 0.005` |
| 4 | `settlement_gap_total` | §4 | 明细 `差额` SUM 或 §4.1 恒等式 | 差 `< 0.005` 且恒等式 `|误差|≤0.01` |
| 5 | `net_profit` / `net_margin_rate` | §4 | KPI 行 | 差 `< 0.005` / `<0.0001` |
| 6 | 库存两套口径（R11） | DOI 三档 + `is_slow_loss` | `SKU库存毛利` 状态列 | **`stock_status` 计数 = 8/6/26**；**`slow_loss` = 6 且 ⊂ `stock_status='正常'`**；**R8 排名分层 = 8/6/6/20**；三套结果均**集合相等**（不是数量相等） |
| 7 | 91 天日趋势 | 日历补 0 | —— | 91 行、无缺日 |
| 8 | R6 到账双口径恒等式 | §4.3 | —— | 三条恒等式均 `|误差|≤0.01` |
| 9 | 分渠道 GMV 之和 | `GROUP BY channel` | 明细按渠道 SUMIFS | 与总 GMV 差 ≤ 0.01 |
| 10 | paid 订单非异常单 | `received+commission==paid_amount` | 明细 `差额=0` | 差额为 0（精确到分） |
| 11 | Excel 明细结构 | —— | sheet 列名/行数 | 11 列固定、4400 行（2..4401），后 5 列为公式（R7） |
| 12 | SKU 净毛利 | §3.5 R5 | `SKU库存毛利` 净毛利列 | 40 行 SKU 合计与总净毛利差 ≤ 0.01 |

---

## 7. 修订记录

| 版本 | 日期 | 修订人 | 变更内容 |
|---|---|---|---|
| v1.0 | 2026-11-23 | 口径负责人 | 首次锁定：表结构、25/20/30/15 四类异常、8/6/6 库存分层、DOI/999 哨兵、净毛利公式、settlement_gap 恒等式、JOIN 防翻倍写法。 |
| v1.1 | 2026-11-23 | 口径负责人 | 裁定并同步 8 项：**R1** 状态精确分配 4400/250/350（流水 4410 自洽）；**R2** `paid_date=min(order_date+lag,'2026-11-30')` 账期截断；**R3** 生成顺序锁定（状态→等量置换→指认异常→生成流水→14天销量→库存→广告）；**R4** 退货率除零取 0.0、慢滞销只从有订单 SKU 取、强制退货 `ceil(30%)` 且超额降 0.22；**R5** SKU 级净毛利 = sku_gmv−sku_cogs−sku_commission−sku_ad_cost；**R6** daily_trend 新增 `received_amount_matched`、`received_total_all` 与三条恒等式；**R7** Excel 订单对账明细 11 列固定；**R8** 库存 8/6/6/20 按近 14 天销量排名确定性生成。 |
| v1.2 | 2026-11-23 | 口径负责人 | **T5 无主流水构造去伪造痕迹（同分布金额 + 散落号段）**：无主流水 order_id 改为 `ORD-2026-{6位}` 散落历史批次号段（8000~30000、互不重复、禁止连号、禁止 9 开头），金额与正常回款同分布（约 1.07 倍、不偏高）；同步 本文档 §8 **R9**（看板“离线无外链”准确断言口径，属 04/QA 范畴，本文不展开）、**R10**（11-30 账期截断的最终实现口径，11-30 paid 订单正常参与 GMV/14 天销量/DOI）、**R11**（`stock_status` 计数 8/6/26 与 R8 排名分层 8/6/6/20 是两个口径，严禁混用）。 |

---

## 8. 口径风险登记与裁定结果（v1.1 / v1.2 已全部关闭）

> v1.0 落地时登记的 5 类风险、后续补充的 3 项、以及 v1.2 的 T5 数据修复与 R9–R11 澄清，均已在 §8 裁定并同步，**不再存在待确认口径**。

| 编号 | 原问题 | v1.1 / v1.2 裁定（已生效） | 本文对应章节 |
|---|---|---|---|
| R1 | paid 订单数未显式给出，但由 4410 流水可反推 | `paid=4400 / cancelled=250 / refunded=350`；正常回款 4325 单；流水 = 4325+40+30+0+15 = 4410 | §1.2 / §1.3 / §1.5 |
| R2 | `paid_date ≤ 2026-11-30` 与 `lag ≥ 1` 对 11-30 订单硬矛盾 | 改为 `paid_date = min(order_date + lag, '2026-11-30')`，明确为**账期截断**口径；R10 补充：11-30 订单截断后 `paid_date == order_date == 2026-11-30`，正常参与 GMV / 14 天销量 / DOI | §1.3 |
| R3 | 强制退货会改变三类订单总数，先后顺序未定 | 生成顺序锁定，慢滞销退货用**等量置换**，三类总数不变 | §3.5 |
| R4 | `refund_rate` 分母为 0 未定义；慢滞销可能抽到 0 订单 SKU | 分母 0 → `0.0`；慢滞销只从有订单 SKU 取；强制退货 `ceil(30%)`，`sum>300` 时降 0.22 | §3.3 / §3.5 |
| R5 | SKU 级净毛利未定义 | `sku_net_profit = sku_gmv_paid − sku_cogs − sku_commission − sku_ad_cost`（佣金走 pay_agg） | §3.5 |
| R6 | `daily_trend` 的流水口径未定义（是否含无主流水） | 双口径：`payment_cnt/received_amount` 全量（含无主）、`received_amount_matched` 仅匹配；新增 `received_total_all` + 三条恒等式 | §4.3 |
| R7 | Excel 明细列不固定，SKU 表无法下钻 | 11 列固定（前 6 值、后 5 公式），行数 4400（2..4401） | §2.5 |
| R8 | 库存分层可能靠随机，数量不稳 | 按近 14 天销量降序排名：1–8 断货、9–14 预警、35–40 慢滞销、其余正常；Top8 `avg>0` 断言 | §3.5 |
| R9 | 看板“离线无外链”正则误伤 ECharts 源码里的 SVG/XML 命名空间字符串 | 只禁**外部资源引用**：`<script src=http…>`、`<link href=http…>`、`url(http…)`、`@import url(http…)` 四条命中数均为 0；正向断言内联 JS > 500KB、`echarts.init` ≥ 5 次、文件 > 1MB；ECharts 源码内约 6 处不可删的命名空间字符串常量登记人工确认，不据此判失败 | 详见 本文档 §8 R9（看板/QA 范畴，本文不展开） |
| R10 | 有人提议把 11-30 订单整批置 cancelled 以规避日期矛盾 | **不采纳**；统一按 R2 截断，11-30 paid 订单正常参与 GMV / 14 天销量 / DOI，不得特殊剔除 | §1.3 |
| R11 | `stock_status` 三值计数与 R8“正常层 20”被混用 | 分开：`stock_status` 计数 = **8/6/26**；`slow_loss` = **6**（⊂ `stock_status='正常'`）；R8 排名分层 = **8/6/6/20**；严禁互相反推 | §0 / §3.2 / §3.5 / §6 |

**仍有两条“边界说明”（不是矛盾，是文档义务）**：
1. **账期截断是业务规则，不是造假**：末段订单到账日归入 11-30，需在看板注记与 README 中说明。
2. **AI 日报只读 `daily_summary.json`**：R6 双口径后，日报中凡提及“到账”必须写清是“匹配口径（利润）”还是“全量流水口径（银行）”，避免同一数字两种口径混用。
