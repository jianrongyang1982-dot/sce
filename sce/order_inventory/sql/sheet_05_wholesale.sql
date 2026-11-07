-- ============================================================
-- Sheet: 4 批发客户发货 Wholesale
-- 数据源: iscewmsdb.dwd_outbound（发货单据） + iscewmsdb.dwd_pick（拣货箱号）
-- 单据类型: Document_Type = 9123002
-- 字段映射:
--   Allocate_Date  -> 业务日期 (date) 【口径字段，按配货日归集】
--   Sheet_Date     -> 客户下单日期 (date)，仅作参考，不再作为归集口径
--   Store_ID       -> 客户编码 (批发客户复用 Store_ID 字段)
--   Store_Name     -> 客户名称
--   dwd_pick.BoxNo -> 实际拣货箱数（COUNT DISTINCT BoxNo，仅 9123002 拣货明细）
-- 口径说明（重要）:
--   1) 归集日期统一用 dwd_outbound.Allocate_Date（配货日），不再用 Sheet_Date（客户下单日）。
--   2) dwd_pick 无 Allocate_Date 字段，其 Sheet_Date 即拣货/配货日，与主表同口径。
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
    COUNT(DISTINCT d.Store_ID)        AS customer_cnt,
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
    WHERE pk.Document_Type IN (9123002)
      AND pk.Sheet_Date >= {{LAST_MONTH_START}}
      AND pk.Sheet_Date <= {{TODAY_DATE}}
    GROUP BY IFNULL(pk.Brand_ID, -1), p2.period
) k
    ON k.brand_code = IFNULL(d.Brand_ID, -1)
   AND k.period     = p.period
WHERE d.Document_Type = 9123002
  AND d.Allocate_Date >= {{LAST_MONTH_START}}
  AND d.Allocate_Date <= {{TODAY_DATE}}
GROUP BY p.period, d.Brand_ID, d.Brand_Name, k.pick_ctn
ORDER BY p.period, brand_code;

-- @query:monthly_12m
-- 近 12 个月月度汇总（全部品牌合计，不分品牌），按配货月 Allocate_Date 归集
-- 注：去重类指标按整月去重，不是各品牌相加，避免重复计数
SELECT
    DATE_FORMAT(d.Allocate_Date, '%Y-%m')  AS month,
    COUNT(DISTINCT d.Store_ID)        AS customer_cnt,
    COUNT(DISTINCT d.Sheet_ID)        AS order_cnt,
    COUNT(*)                          AS line_cnt,
    SUM(d.Order_Qty)                  AS qty,
    IFNULL(k.pick_ctn, 0)             AS pick_ctn
FROM iscewmsdb.dwd_outbound d
LEFT JOIN (
    -- 拣货箱数：按整月去重（每月仅 1 行）
    SELECT
        DATE_FORMAT(pk.Sheet_Date, '%Y-%m') AS month,
        COUNT(DISTINCT pk.BoxNo)            AS pick_ctn
    FROM iscewmsdb.dwd_pick pk
    WHERE pk.Document_Type IN (9123002)
      AND pk.Sheet_Date >= {{MONTH_12_START}}
      AND pk.Sheet_Date <= {{TODAY_DATE}}
    GROUP BY DATE_FORMAT(pk.Sheet_Date, '%Y-%m')
) k
    ON k.month = DATE_FORMAT(d.Allocate_Date, '%Y-%m')
WHERE d.Document_Type = 9123002
  AND d.Allocate_Date >= {{MONTH_12_START}}
  AND d.Allocate_Date <= {{TODAY_DATE}}
GROUP BY DATE_FORMAT(d.Allocate_Date, '%Y-%m'), k.pick_ctn
ORDER BY month;

-- @query:monthly_12m_by_brand
-- 近 12 个月「月份 × 品牌」明细，供本页月度统计区按品牌分块转置。
-- 口径与 monthly_12m 一致（配货月 Allocate_Date、单据类型 9123002）。
-- 注意：品牌行的 customer_cnt / 订单数 是品牌内去重，各行相加不等于全品牌小计；
--       末块「全品牌小计」固定取 monthly_12m 口径。
-- 拣货箱数按「月份 × 品牌」先聚合再 LEFT JOIN，避免 dwd_pick 与主表 JOIN 扇出。
SELECT
    DATE_FORMAT(d.Allocate_Date, '%Y-%m')  AS month,
    IFNULL(d.Brand_ID, -1)                 AS brand_code,
    IFNULL(d.Brand_Name, '未分类')          AS brand_name,
    COUNT(DISTINCT d.Store_ID)             AS customer_cnt,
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
    WHERE pk.Document_Type IN (9123002)
      AND pk.Sheet_Date >= {{MONTH_12_START}}
      AND pk.Sheet_Date <= {{TODAY_DATE}}
    GROUP BY DATE_FORMAT(pk.Sheet_Date, '%Y-%m'), IFNULL(pk.Brand_ID, -1)
) k
    ON k.month = DATE_FORMAT(d.Allocate_Date, '%Y-%m')
   AND k.brand_code = IFNULL(d.Brand_ID, -1)
WHERE d.Document_Type = 9123002
  AND d.Allocate_Date >= {{MONTH_12_START}}
  AND d.Allocate_Date <= {{TODAY_DATE}}
GROUP BY DATE_FORMAT(d.Allocate_Date, '%Y-%m'),
         IFNULL(d.Brand_ID, -1), IFNULL(d.Brand_Name, '未分类'), k.pick_ctn
ORDER BY month, brand_code;
