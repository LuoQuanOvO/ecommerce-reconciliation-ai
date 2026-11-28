-- =============================================================================
-- sql/reconciliation.sql —— 跨境电商对账核心查询（SQLite 方言）
-- 口径版本：口径文档 v1.2（含 AMENDMENT §8 R1~R11）
--
-- 本文件被 scripts/02_run_reconcile.py 逐条执行：用 `-- @QUERY: <name>` 标记
-- 拆分成多个独立查询，结果与 pandas 侧「各自独立实现」的结果做双向交叉校验。
--
-- ⚠️ 一对多 JOIN 陷阱（本文件所有查询都必须遵守）：
--    错误写法：  orders LEFT JOIN payments  —— 重复入账订单有 2 行流水，
--               paid_amount 会被算 2 次，GMV / 每日趋势 / 分渠道全部虚增。
--    正确写法：  先 `pay_agg` 子查询按 order_id 聚合（一个 order_id 只产出一行），
--               再 LEFT JOIN 回 orders。Python 侧同理：先 groupby(order_id)
--               再 merge，禁止拿流水明细直接 merge 后 sum(paid_amount)。
-- =============================================================================


-- -----------------------------------------------------------------------------
-- Q1 订单级对账明细（正确写法示范：pay_agg 先聚合，再 LEFT JOIN）
-- 输出：每个 paid 订单一行，回款笔数 / 回款合计 / 佣金合计 / 差额
-- -----------------------------------------------------------------------------
-- @QUERY: order_pay_detail
WITH pay_agg AS (
    SELECT order_id,
           COUNT(*)                       AS pay_cnt,
           ROUND(SUM(received_amount), 2) AS recv_sum,
           ROUND(SUM(commission), 2)      AS comm_sum
    FROM payments
    GROUP BY order_id
)
SELECT o.order_id,
       o.order_date,
       o.channel,
       o.sku,
       o.quantity,
       o.paid_amount,
       COALESCE(p.pay_cnt, 0)  AS pay_cnt,
       COALESCE(p.recv_sum, 0) AS recv_sum,
       COALESCE(p.comm_sum, 0) AS comm_sum,
       ROUND(o.paid_amount - COALESCE(p.recv_sum, 0) - COALESCE(p.comm_sum, 0), 2) AS diff
FROM orders o
LEFT JOIN pay_agg p ON o.order_id = p.order_id
WHERE o.order_status = 'paid';


-- -----------------------------------------------------------------------------
-- Q2 异常① 漏回款：paid 订单在 payments 中一笔流水都没有
-- 金额口径：应收未收全额 = paid_amount
-- -----------------------------------------------------------------------------
-- @QUERY: anomaly_missing
WITH pay_agg AS (
    SELECT order_id, COUNT(*) AS pay_cnt
    FROM payments
    GROUP BY order_id
)
SELECT o.order_id, o.paid_amount AS amount
FROM orders o
LEFT JOIN pay_agg p ON o.order_id = p.order_id
WHERE o.order_status = 'paid'
  AND COALESCE(p.pay_cnt, 0) = 0
ORDER BY o.order_id;


-- -----------------------------------------------------------------------------
-- Q3 异常② 重复入账：同一 order_id 出现 ≥ 2 笔流水（两行金额与佣金完全相同）
-- 金额口径：SUM(received) - (paid_amount - SUM(commission))，化简后 = paid_amount
-- -----------------------------------------------------------------------------
-- @QUERY: anomaly_duplicate
WITH pay_agg AS (
    SELECT order_id,
           COUNT(*)                       AS pay_cnt,
           ROUND(SUM(received_amount), 2) AS recv_sum,
           ROUND(SUM(commission), 2)      AS comm_sum
    FROM payments
    GROUP BY order_id
)
SELECT o.order_id,
       o.paid_amount,
       p.pay_cnt,
       p.recv_sum,
       p.comm_sum,
       ROUND(p.recv_sum - (o.paid_amount - p.comm_sum), 2) AS amount
FROM orders o
JOIN pay_agg p ON o.order_id = p.order_id
WHERE o.order_status = 'paid'
  AND p.pay_cnt >= 2
ORDER BY o.order_id;


-- -----------------------------------------------------------------------------
-- Q4 异常③ 短款差额：恰好 1 笔流水，且 ROUND(paid - received - commission, 2) > 0.01
-- 金额口径：缺口 diff
-- -----------------------------------------------------------------------------
-- @QUERY: anomaly_short
WITH pay_agg AS (
    SELECT order_id,
           COUNT(*)                       AS pay_cnt,
           ROUND(SUM(received_amount), 2) AS recv_sum,
           ROUND(SUM(commission), 2)      AS comm_sum
    FROM payments
    GROUP BY order_id
)
SELECT o.order_id,
       o.paid_amount,
       p.recv_sum,
       p.comm_sum,
       ROUND(o.paid_amount - p.recv_sum - p.comm_sum, 2) AS amount
FROM orders o
JOIN pay_agg p ON o.order_id = p.order_id
WHERE o.order_status = 'paid'
  AND p.pay_cnt = 1
  AND ROUND(o.paid_amount - p.recv_sum - p.comm_sum, 2) > 0.01
ORDER BY o.order_id;


-- -----------------------------------------------------------------------------
-- Q5 异常④ 无主流水：payments.order_id 在 orders 中不存在（流水侧独立扫描）
-- 金额口径：逐笔 received_amount
-- -----------------------------------------------------------------------------
-- @QUERY: anomaly_orphan
SELECT p.payment_id,
       p.order_id,
       p.paid_date,
       p.received_amount,
       p.commission,
       p.pay_status
FROM payments p
LEFT JOIN orders o ON p.order_id = o.order_id
WHERE o.order_id IS NULL
ORDER BY p.payment_id;


-- -----------------------------------------------------------------------------
-- Q6 全量 KPI（利润口径：佣金/到账只算「能关联到 paid 订单」的流水，重复入账两行都计入；
--    received_total_all 是银行到账口径，含 15 条无主流水，见 R6）
-- -----------------------------------------------------------------------------
-- @QUERY: kpi
WITH pay_agg AS (
    SELECT order_id,
           COUNT(*)                       AS pay_cnt,
           ROUND(SUM(received_amount), 2) AS recv_sum,
           ROUND(SUM(commission), 2)      AS comm_sum
    FROM payments
    GROUP BY order_id
),
paid AS (
    SELECT o.order_id, o.paid_amount, o.quantity, p.purchase_cost
    FROM orders o
    JOIN products p ON o.sku = p.sku
    WHERE o.order_status = 'paid'
),
paid_pay AS (
    SELECT paid.order_id, pay_agg.recv_sum, pay_agg.comm_sum
    FROM paid
    JOIN pay_agg ON paid.order_id = pay_agg.order_id
),
base AS (
    SELECT
        ROUND(SUM(paid.paid_amount), 2)                        AS gmv_paid,
        ROUND(SUM(paid.quantity * paid.purchase_cost), 2)      AS cogs,
        ROUND((SELECT SUM(recv_sum) FROM paid_pay), 2)         AS received_total,
        ROUND((SELECT SUM(comm_sum) FROM paid_pay), 2)         AS commission_total,
        (SELECT ROUND(SUM(received_amount), 2) FROM payments)  AS received_total_all,
        (SELECT ROUND(SUM(ad_cost), 2) FROM ad_spend)          AS ad_cost_total,
        (SELECT ROUND(SUM(a.converted_orders * p.sale_price), 2)
           FROM ad_spend a JOIN products p ON a.sku = p.sku)   AS attributed_gmv_total,
        (SELECT COUNT(*) FROM orders WHERE order_status = 'paid')      AS order_cnt_paid,
        (SELECT COUNT(*) FROM orders WHERE order_status = 'cancelled') AS order_cnt_cancelled,
        (SELECT COUNT(*) FROM orders WHERE order_status = 'refunded')  AS order_cnt_refunded,
        (SELECT COUNT(*) FROM orders)                                  AS order_cnt_total,
        (SELECT COUNT(*) FROM products)                                AS sku_cnt,
        (SELECT COUNT(*) FROM payments)                                AS payment_row_cnt,
        (SELECT COUNT(*) FROM ad_spend)                                AS ad_row_cnt,
        (SELECT SUM(converted_orders) FROM ad_spend)                   AS converted_orders_total,
        (SELECT SUM(clicks) FROM ad_spend)                             AS clicks_total
    FROM paid
)
SELECT gmv_paid,
       cogs,
       commission_total,
       received_total,
       received_total_all,
       ad_cost_total,
       attributed_gmv_total,
       order_cnt_paid,
       order_cnt_cancelled,
       order_cnt_refunded,
       order_cnt_total,
       sku_cnt,
       payment_row_cnt,
       ad_row_cnt,
       ROUND(gmv_paid - cogs - commission_total - ad_cost_total, 2)                    AS net_profit,
       ROUND((gmv_paid - cogs - commission_total - ad_cost_total) / gmv_paid, 4)       AS net_margin_rate,
       ROUND(order_cnt_refunded * 1.0 / order_cnt_total, 4)                            AS refund_rate,
       ROUND(gmv_paid - received_total - commission_total, 2)                          AS settlement_gap_total,
       CASE WHEN attributed_gmv_total = 0 THEN 999.0
            ELSE ROUND(ad_cost_total / attributed_gmv_total, 4) END                    AS overall_acos,
       CASE WHEN ad_cost_total = 0 THEN 0.0
            ELSE ROUND(attributed_gmv_total / ad_cost_total, 4) END                    AS overall_roi,
       ROUND(converted_orders_total * 1.0 / clicks_total, 4)                           AS overall_cvr
FROM base;


-- -----------------------------------------------------------------------------
-- Q7 分渠道经营指标
--   订单侧（订单数/GMV/COGS/佣金/到账）按 orders.channel；
--   广告侧（广告花费/归因 GMV/ACOS/CVR）按 ad_spend.channel。
-- -----------------------------------------------------------------------------
-- @QUERY: channel_metrics
WITH pay_agg AS (
    SELECT order_id,
           COUNT(*)                       AS pay_cnt,
           ROUND(SUM(received_amount), 2) AS recv_sum,
           ROUND(SUM(commission), 2)      AS comm_sum
    FROM payments
    GROUP BY order_id
),
paid AS (
    SELECT o.order_id, o.channel, o.paid_amount, o.quantity, p.purchase_cost
    FROM orders o
    JOIN products p ON o.sku = p.sku
    WHERE o.order_status = 'paid'
),
order_side AS (
    SELECT d.channel,
           COUNT(*)                                                AS order_cnt_paid,
           ROUND(SUM(d.paid_amount), 2)                            AS gmv,
           ROUND(SUM(d.quantity * d.purchase_cost), 2)             AS cogs,
           ROUND(SUM(COALESCE(pa.comm_sum, 0)), 2)                 AS commission
    FROM paid d
    LEFT JOIN pay_agg pa ON d.order_id = pa.order_id
    GROUP BY d.channel
),
ad_side AS (
    SELECT a.channel,
           ROUND(SUM(a.ad_cost), 2)                                AS ad_cost,
           ROUND(SUM(a.converted_orders * p.sale_price), 2)        AS attributed_gmv,
           SUM(a.converted_orders)                                 AS converted_orders,
           SUM(a.clicks)                                           AS clicks
    FROM ad_spend a
    JOIN products p ON a.sku = p.sku
    GROUP BY a.channel
)
SELECT o.channel,
       o.order_cnt_paid,
       o.gmv,
       o.cogs,
       o.commission,
       COALESCE(a.ad_cost, 0)                                                              AS ad_cost,
       ROUND(o.gmv - o.cogs - o.commission - COALESCE(a.ad_cost, 0), 2)                     AS net_profit,
       ROUND((o.gmv - o.cogs - o.commission - COALESCE(a.ad_cost, 0)) / o.gmv, 4)           AS net_margin_rate,
       CASE WHEN COALESCE(a.attributed_gmv, 0) = 0 THEN 999.0
            ELSE ROUND(COALESCE(a.ad_cost, 0) / a.attributed_gmv, 4) END                    AS acos,
       ROUND(a.converted_orders * 1.0 / a.clicks, 4)                                        AS cvr
FROM order_side o
LEFT JOIN ad_side a ON o.channel = a.channel
ORDER BY CASE o.channel WHEN 'Amazon' THEN 1 WHEN 'Ozon' THEN 2 ELSE 3 END;


-- -----------------------------------------------------------------------------
-- Q8 每日趋势（R6 双口径）：用递归日历 CTE 保证 91 天连续、无单日补 0
--   payment_cnt / received_amount      = 全量流水（含 15 条无主，银行到账视角）
--   received_amount_matched           = 仅匹配到 paid 订单的到账（利润口径）
-- -----------------------------------------------------------------------------
-- @QUERY: daily_trend
WITH RECURSIVE cal(d) AS (
    SELECT '2026-09-01'
    UNION ALL
    SELECT date(d, '+1 day') FROM cal WHERE d < '2026-11-30'
),
pay_all_date AS (
    SELECT paid_date AS d,
           COUNT(*)                       AS pay_cnt,
           ROUND(SUM(received_amount), 2) AS recv_amt
    FROM payments
    GROUP BY paid_date
),
pay_matched_date AS (
    SELECT p.paid_date AS d,
           ROUND(SUM(p.received_amount), 2) AS recv_amt
    FROM payments p
    JOIN orders o ON p.order_id = o.order_id
    WHERE o.order_status = 'paid'
    GROUP BY p.paid_date
)
SELECT cal.d AS date,
       (SELECT COUNT(*) FROM orders o
         WHERE o.order_status = 'paid' AND o.order_date = cal.d)                     AS order_cnt_paid,
       (SELECT ROUND(SUM(o.paid_amount), 2) FROM orders o
         WHERE o.order_status = 'paid' AND o.order_date = cal.d)                     AS gmv_paid,
       (SELECT COUNT(*) FROM orders o
         WHERE o.order_status = 'refunded' AND o.order_date = cal.d)                  AS refund_cnt,
       COALESCE(pd.pay_cnt, 0)                                                        AS payment_cnt,
       COALESCE(pd.recv_amt, 0)                                                       AS received_amount,
       COALESCE(pm.recv_amt, 0)                                                       AS received_amount_matched,
       (SELECT ROUND(SUM(a.ad_cost), 2) FROM ad_spend a WHERE a.ad_date = cal.d)      AS ad_cost
FROM cal
LEFT JOIN pay_all_date pd ON cal.d = pd.d
LEFT JOIN pay_matched_date pm ON cal.d = pm.d
ORDER BY cal.d;


-- -----------------------------------------------------------------------------
-- Q9 库存与 SKU 指标（DOI / 状态 / 退货率 / 毛利率 / ACOS）
--   近 14 天窗口 = 2026-11-17 ~ 2026-11-30（含首尾），只统计 paid 订单的 quantity。
--   avg_daily_sales 先 ROUND(...,4)，DOI 用该四舍五入值计算，与 Excel 公式逐字一致。
--   avg_daily_sales = 0 时 DOI = 999.0（哨兵值，代表近 14 天无销量）。
-- -----------------------------------------------------------------------------
-- @QUERY: inventory_metrics
WITH recent AS (
    SELECT sku, SUM(quantity) AS recent_units_14d
    FROM orders
    WHERE order_status = 'paid'
      AND order_date BETWEEN '2026-11-17' AND '2026-11-30'
    GROUP BY sku
),
order_stat AS (
    SELECT sku,
           COUNT(*)                                                       AS order_cnt,
           SUM(CASE WHEN order_status = 'refunded' THEN 1 ELSE 0 END)     AS refunded_cnt
    FROM orders
    GROUP BY sku
),
ad_stat AS (
    SELECT a.sku,
           ROUND(SUM(a.ad_cost), 2)                                   AS ad_cost,
           ROUND(SUM(a.converted_orders * p.sale_price), 2)           AS attributed_gmv
    FROM ad_spend a
    JOIN products p ON a.sku = p.sku
    GROUP BY a.sku
),
base AS (
    SELECT p.sku,
           p.sku_name,
           p.category,
           p.current_stock,
           p.safety_stock_days,
           p.lead_time_days,
           p.purchase_cost,
           p.sale_price,
           COALESCE(r.recent_units_14d, 0)                             AS recent_units_14d,
           ROUND(COALESCE(r.recent_units_14d, 0) / 14.0, 4)            AS avg_daily_sales,
           COALESCE(os.order_cnt, 0)                                   AS order_cnt,
           COALESCE(os.refunded_cnt, 0)                                AS refunded_cnt,
           COALESCE(ad.ad_cost, 0)                                     AS ad_cost,
           COALESCE(ad.attributed_gmv, 0)                              AS attributed_gmv
    FROM products p
    LEFT JOIN recent r     ON p.sku = r.sku
    LEFT JOIN order_stat os ON p.sku = os.sku
    LEFT JOIN ad_stat ad   ON p.sku = ad.sku
)
SELECT sku, sku_name, category, current_stock, safety_stock_days, lead_time_days,
       recent_units_14d,
       avg_daily_sales,
       CASE WHEN recent_units_14d = 0 THEN 999.0
            ELSE ROUND(current_stock / avg_daily_sales, 2) END                  AS doi_days,
       ROUND((sale_price - purchase_cost) / sale_price, 4)                      AS margin_rate,
       CASE WHEN order_cnt = 0 THEN 0.0
            ELSE ROUND(refunded_cnt * 1.0 / order_cnt, 4) END                   AS refund_rate,
       ad_cost,
       attributed_gmv,
       CASE WHEN attributed_gmv = 0 THEN 999.0
            ELSE ROUND(ad_cost / attributed_gmv, 4) END                         AS acos
FROM base
ORDER BY sku;


-- -----------------------------------------------------------------------------
-- Q10 JOIN 陷阱「踩坑证据」：故意用错误写法算 GMV（重复入账订单被算 2 次）
--   该值只用于 daily_summary.json → qc.join_pitfall_guard 展示虚增率，不用于任何经营指标。
-- -----------------------------------------------------------------------------
-- @QUERY: join_pitfall_naive
SELECT ROUND(SUM(o.paid_amount), 2) AS gmv_naive_join
FROM orders o
LEFT JOIN payments p ON o.order_id = p.order_id
WHERE o.order_status = 'paid';
