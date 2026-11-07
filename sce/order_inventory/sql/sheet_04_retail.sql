-- ============================================================
-- Sheet: 3 零售发货 Retail
-- 数据源: iscewmsdb.dwd_outbound（发货单据） + iscewmsdb.dwd_pick（拣货箱号）
-- 单据类型: Document_Type IN (9123000, 9123008)
--   9123000 = 零售发货主单
--   9123008 = 零售发货补充单（量极小）
-- 字段映射:
--   Allocate_Date  -> 业务日期 (date) 【口径字段，按配货日归集】
--   Sheet_Date     -> 门店下单日期 (date)，仅作参考，不再作为归集口径
--   Brand_ID       -> 品牌编码（存在 NULL，归为「未分类」）
--   Brand_Name     -> 品牌名称
--   Sheet_ID       -> 单据编码
--   Seq_ID         -> 行号
--   Store_ID       -> 门店编码
--   Store_Name     -> 门店名称
--   Order_Qty      -> 订单数量
--   dwd_pick.BoxNo -> 实际拣货箱数（COUNT DISTINCT BoxNo，仅 9123000 有拣货明细）
-- 口径说明（重要）:
--   1) 归集日期统一用 dwd_outbound.Allocate_Date（配货日）。
--      Sheet_Date 是门店下单日，与配货日可能相差数天（跨日、跨月均有），
--      若按 Sheet_Date 归集，当日「发货」会严重滞后（下单当天往往尚未配货）。
--   2) dwd_pick 表无 Allocate_Date 字段，其 Sheet_Date 本身就是拣货/配货日
--      （与 Allocate_No 同日生成），因此拣货箱数与主表 Allocate_Date 天然同口径。
--   3) Allocate_Date 为 NULL 表示该单尚未实际配货，不计入任何时段。
--   拣货箱数按「品牌 × 日期」先聚合（dwd_pick 与 dwd_outbound 粒度不同，
--   直接 JOIN 会造成行数翻倍），再 LEFT JOIN 回主表，保证 1:1 不产生扇出。
-- ============================================================

-- @query:brand_period
-- 五时段品牌维度长表：每行 = 一个时段 × 一个品牌
-- period 取值: today / this_week / last_week / this_month / last_month
SELECT
    p.period                          AS period,
    IFNULL(d.Brand_ID, -1)            AS brand_code,
    IFNULL(d.Brand_Name, '未分类')     AS brand_name,
    COUNT(DISTINCT d.Store_ID)        AS store_cnt,
    COUNT(DISTINCT d.Sheet_ID)        AS order_cnt,
    COUNT(*)                          AS line_cnt,
    SUM(d.Order_Qty)                  AS qty,
    IFNULL(k.pick_ctn, 0)             AS pick_ctn
FROM iscewmsdb.dwd_outbound d
INNER JOIN (
              SELECT 'today'      AS period, {{TODAY_DATE}} AS d_start,      {{TODAY_DATE}} AS d_end
    UNION ALL SELECT 'this_week',  {{THIS_WEEK_START}},  {{THIS_WEEK_END}}
    UNION ALL SELECT 'last_week',  {{LAST_WEEK_START}},  {{LAST_WEEK_END}}
    UNION ALL SELECT 'this_month', {{THIS_MONTH_START}}, {{THIS_MONTH_END}}
    UNION ALL SELECT 'last_month', {{LAST_MONTH_START}}, {{LAST_MONTH_END}}
) p
    ON d.Allocate_Date BETWEEN p.d_start AND p.d_end
LEFT JOIN (
    -- 拣货箱数：品牌 × 时段 聚合（每个品牌每时段仅 1 行，不会放大主表行数）
    SELECT
        IFNULL(pk.Brand_ID, -1)       AS brand_code,
        p2.period                     AS period,
        COUNT(DISTINCT pk.BoxNo)      AS pick_ctn
    FROM iscewmsdb.dwd_pick pk
    INNER JOIN (
                  SELECT 'today'      AS period, {{TODAY_DATE}} AS d_start,      {{TODAY_DATE}} AS d_end
        UNION ALL SELECT 'this_week',  {{THIS_WEEK_START}},  {{THIS_WEEK_END}}
        UNION ALL SELECT 'last_week',  {{LAST_WEEK_START}},  {{LAST_WEEK_END}}
        UNION ALL SELECT 'this_month', {{THIS_MONTH_START}}, {{THIS_MONTH_END}}
        UNION ALL SELECT 'last_month', {{LAST_MONTH_START}}, {{LAST_MONTH_END}}
    ) p2
        ON pk.Sheet_Date BETWEEN p2.d_start AND p2.d_end
    WHERE pk.Document_Type IN (9123000)
      AND pk.Sheet_Date >= {{LAST_MONTH_START}}
      AND pk.Sheet_Date <= {{TODAY_DATE}}
    GROUP BY IFNULL(pk.Brand_ID, -1), p2.period
) k
    ON k.brand_code = IFNULL(d.Brand_ID, -1)
   AND k.period     = p.period
WHERE d.Document_Type IN (9123000, 9123008)
  AND d.Allocate_Date >= {{LAST_MONTH_START}}
  AND d.Allocate_Date <= {{TODAY_DATE}}
GROUP BY p.period, d.Brand_ID, d.Brand_Name, k.pick_ctn
ORDER BY p.period, brand_code;

-- @query:monthly_12m
-- 近 12 个月月度汇总（全部品牌合计，不分品牌），按配货月 Allocate_Date 归集
-- 注：店数/订单数按整月去重，不是各品牌相加，避免重复计数
SELECT
    DATE_FORMAT(d.Allocate_Date, '%Y-%m')  AS month,
    COUNT(DISTINCT d.Store_ID)          AS store_cnt,
    COUNT(DISTINCT d.Sheet_ID)          AS order_cnt,
    COUNT(*)                            AS line_cnt,
    SUM(d.Order_Qty)                    AS qty,
    IFNULL(k.pick_ctn, 0)               AS pick_ctn
FROM iscewmsdb.dwd_outbound d
LEFT JOIN (
    -- 拣货箱数：按整月去重（每月仅 1 行）
    SELECT
        DATE_FORMAT(pk.Sheet_Date, '%Y-%m') AS month,
        COUNT(DISTINCT pk.BoxNo)            AS pick_ctn
    FROM iscewmsdb.dwd_pick pk
    WHERE pk.Document_Type IN (9123000)
      AND pk.Sheet_Date >= {{MONTH_12_START}}
      AND pk.Sheet_Date <= {{TODAY_DATE}}
    GROUP BY DATE_FORMAT(pk.Sheet_Date, '%Y-%m')
) k
    ON k.month = DATE_FORMAT(d.Allocate_Date, '%Y-%m')
WHERE d.Document_Type IN (9123000, 9123008)
  AND d.Allocate_Date >= {{MONTH_12_START}}
  AND d.Allocate_Date <= {{TODAY_DATE}}
GROUP BY DATE_FORMAT(d.Allocate_Date, '%Y-%m'), k.pick_ctn
ORDER BY month;

-- @query:monthly_12m_by_brand
-- 近 12 个月「月份 × 品牌」明细，供零售页月度统计区按品牌拆行。
-- 口径与 monthly_12m 保持一致（配货月 Allocate_Date、单据类型 9123000/9123008）。
-- 注意：品牌行的 店数/订单数 是「品牌内去重」，各行相加不等于全品牌小计
--       （同一门店或订单可能跨品牌），因此每月仍单独保留 monthly_12m 小计行。
-- 拣货箱数按「月份 × 品牌」先聚合再 LEFT JOIN，避免 dwd_pick 与主表 JOIN 扇出。
SELECT
    DATE_FORMAT(d.Allocate_Date, '%Y-%m')  AS month,
    IFNULL(d.Brand_ID, -1)                 AS brand_code,
    IFNULL(d.Brand_Name, '未分类')          AS brand_name,
    COUNT(DISTINCT d.Store_ID)             AS store_cnt,
    COUNT(DISTINCT d.Sheet_ID)             AS order_cnt,
    COUNT(*)                               AS line_cnt,
    SUM(d.Order_Qty)                       AS qty,
    IFNULL(k.pick_ctn, 0)                  AS pick_ctn
FROM iscewmsdb.dwd_outbound d
LEFT JOIN (
    SELECT
        DATE_FORMAT(pk.Sheet_Date, '%Y-%m') AS month,
        IFNULL(pk.Brand_ID, -1)             AS brand_code,
        COUNT(DISTINCT pk.BoxNo)            AS pick_ctn
    FROM iscewmsdb.dwd_pick pk
    WHERE pk.Document_Type IN (9123000)
      AND pk.Sheet_Date >= {{MONTH_12_START}}
      AND pk.Sheet_Date <= {{TODAY_DATE}}
    GROUP BY DATE_FORMAT(pk.Sheet_Date, '%Y-%m'), IFNULL(pk.Brand_ID, -1)
) k
    ON k.month = DATE_FORMAT(d.Allocate_Date, '%Y-%m')
   AND k.brand_code = IFNULL(d.Brand_ID, -1)
WHERE d.Document_Type IN (9123000, 9123008)
  AND d.Allocate_Date >= {{MONTH_12_START}}
  AND d.Allocate_Date <= {{TODAY_DATE}}
GROUP BY DATE_FORMAT(d.Allocate_Date, '%Y-%m'),
         IFNULL(d.Brand_ID, -1), IFNULL(d.Brand_Name, '未分类'), k.pick_ctn
ORDER BY brand_code,month;
