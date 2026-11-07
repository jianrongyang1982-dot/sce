-- ============================================================
-- Sheet: 2 收货 Receiving
-- 数据源: iscewmsdb.imchecksum (验收主表) + imchecksumitem (验收明细)
--         + iscemdmdb.bmgoodsowner (货主商品/品牌) + bmbrand (品牌)
-- 五时段归集: 按验收明细 t2.operatedate (timestamp)。
--   operatedate 含时分秒，故统一用 [d_start, d_end + 1 天) 半开区间，
--   避免「今天」只取到 00:00:00 而漏掉当天 13:42 之类的数据。
--   今日 / 本周 / 本月是重叠时段，同一条明细可同时落进多个 period，各自独立统计。
-- 指标口径（沿用用户给定写法，JOIN 与聚合方式原样保留）:
--   Order_Cnt   = COUNT(DISTINCT Sheet_ID)        订单数（importsumno 去重）
--   Sku_Count   = COUNT(gdid)                     SKU数（订单×SKU 行数，非跨单去重）
--   Po_Qty      = SUM(Po_Qty)                     订单数量（明细 qty 按 单+SKU 取 MAX）
--   Receive_Qty = SUM(Receive_Qty)                验收数量（明细 checkqty 累加）
--   Dif_Qty     = SUM(Po_Qty) - SUM(Receive_Qty)  差异数量
-- 注:
--   1) t1.flag <> 99 排除作废单据。
--   2) bmgoodsowner 存在重复 (entid, gdid)，按用户确认「完全照抄原 JOIN」不做去重，
--      因此 Receive_Qty 含重复累加；bmbrand 的 t4.entid=t4.entid 也按原样保留。
--   3) 派生表别名 x 为 MySQL/OceanBase 语法要求，不属于口径改动。
--   4) 列名（中英文）见 report_generator.py::add_container_sheet()
-- ============================================================

-- @query:brand_period
-- 五时段品牌维度长表：每行 = 一个时段 × 一个品牌
-- period 取值: today / this_week / last_week / this_month / last_month
SELECT
    x.period                            AS period,
    IFNULL(x.Brand_ID, -1)              AS brand_code,
    IFNULL(MAX(x.Brand_Name), '未分类')  AS brand_name,
    COUNT(DISTINCT x.Sheet_ID)          AS Order_Cnt,
    COUNT(x.gdid)                       AS Sku_Count,
    SUM(x.Po_Qty)                       AS Po_Qty,
    SUM(x.Receive_Qty)                  AS Receive_Qty,
    SUM(x.Po_Qty) - SUM(x.Receive_Qty) AS Dif_Qty
FROM (
    SELECT
        p.period                AS period,
        t1.importsumno         AS Sheet_ID,
        MAX(t4.brandid)        AS Brand_ID,
        MAX(t4.brandname)      AS Brand_Name,
        t2.gdid,
        MAX(t2.qty)            AS Po_Qty,
        SUM(t2.checkqty)       AS Receive_Qty
    FROM iscewmsdb.imchecksum t1
    INNER JOIN iscewmsdb.imchecksumitem t2
        ON t1.entid = t2.entid AND t1.sheetid = t2.sheetid
    INNER JOIN iscemdmdb.bmgoodsowner t3
        ON t2.entid = t3.entid AND t2.ownerid = t3.ownerid  AND t2.gdid = t3.gdid
    LEFT JOIN iscemdmdb.bmbrand t4
        ON t4.entid = t4.entid AND t3.brandid = t4.brandid
    INNER JOIN (
                  SELECT 'today'      AS period, {{TODAY_DATE}} AS d_start,      {{TODAY_DATE}} AS d_end
        UNION ALL SELECT 'this_week',  {{THIS_WEEK_START}},  {{THIS_WEEK_END}}
        UNION ALL SELECT 'last_week',  {{LAST_WEEK_START}},  {{LAST_WEEK_END}}
        UNION ALL SELECT 'this_month', {{THIS_MONTH_START}}, {{THIS_MONTH_END}}
        UNION ALL SELECT 'last_month', {{LAST_MONTH_START}}, {{LAST_MONTH_END}}
    ) p
        ON t2.operatedate >= p.d_start
       AND t2.operatedate <  DATE_ADD(p.d_end, INTERVAL 1 DAY)
    WHERE t1.flag <> 99
      AND t2.operatedate >= {{LAST_MONTH_START}}
      AND t2.operatedate <  DATE_ADD({{TODAY_DATE}}, INTERVAL 1 DAY)
    GROUP BY p.period, t1.importsumno, t2.gdid
) x
GROUP BY x.period, x.Brand_ID
ORDER BY x.period, brand_code;

-- @query:monthly_12m
-- 近 12 个月月度汇总（全部品牌合计，不分品牌）。
-- 与五时段保持同一验收口径：JOIN 原样保留（含 bmgoodsowner 重复），
-- 只是把「时段」换成「月份」，否则同一指标上下半页数值会不一致。
SELECT
    x.ym                                AS month,
    COUNT(DISTINCT x.Sheet_ID)          AS Order_Cnt,
    COUNT(x.gdid)                       AS Sku_Count,
    SUM(x.Po_Qty)                       AS Po_Qty,
    SUM(x.Receive_Qty)                  AS Receive_Qty,
    SUM(x.Po_Qty) - SUM(x.Receive_Qty) AS Dif_Qty
FROM (
    SELECT
        DATE_FORMAT(t2.operatedate, '%Y-%m') AS ym,
        t1.importsumno         AS Sheet_ID,
        t2.gdid,
        MAX(t2.qty)            AS Po_Qty,
        SUM(t2.checkqty)       AS Receive_Qty
    FROM iscewmsdb.imchecksum t1
    INNER JOIN iscewmsdb.imchecksumitem t2
        ON t1.entid = t2.entid AND t1.sheetid = t2.sheetid
    INNER JOIN iscemdmdb.bmgoodsowner t3
        ON t2.entid = t3.entid AND t2.ownerid = t3.ownerid AND t2.gdid = t3.gdid
    LEFT JOIN iscemdmdb.bmbrand t4
        ON t4.entid = t4.entid AND t3.brandid = t4.brandid
    WHERE t1.flag <> 99
      AND t2.operatedate >= {{MONTH_12_START}}
      AND t2.operatedate <  DATE_ADD({{TODAY_DATE}}, INTERVAL 1 DAY)
    GROUP BY DATE_FORMAT(t2.operatedate, '%Y-%m'), t1.importsumno, t2.gdid
) x
GROUP BY x.ym
ORDER BY month;

-- @query:monthly_12m_by_brand
-- 近 12 个月「月份 × 品牌」明细，供月度统计区按品牌分块转置（同 ③~⑧ 页版式）。
-- 口径与 monthly_12m 一致：验收明细 operatedate 归月、t1.flag<>99、JOIN 原样保留。
-- 注意：品牌行的 Order_Cnt 是品牌内去重，跨品牌相加不等于全品牌小计；
--       末块「全品牌小计」固定取 monthly_12m。
SELECT
    x.ym                                AS month,
    IFNULL(x.Brand_ID, -1)              AS brand_code,
    IFNULL(MAX(x.Brand_Name), '未分类')  AS brand_name,
    COUNT(DISTINCT x.Sheet_ID)          AS Order_Cnt,
    COUNT(x.gdid)                       AS Sku_Count,
    SUM(x.Po_Qty)                       AS Po_Qty,
    SUM(x.Receive_Qty)                  AS Receive_Qty,
    SUM(x.Po_Qty) - SUM(x.Receive_Qty) AS Dif_Qty
FROM (
    SELECT
        DATE_FORMAT(t2.operatedate, '%Y-%m') AS ym,
        t1.importsumno         AS Sheet_ID,
        MAX(t4.brandid)        AS Brand_ID,
        MAX(t4.brandname)      AS Brand_Name,
        t2.gdid,
        MAX(t2.qty)            AS Po_Qty,
        SUM(t2.checkqty)       AS Receive_Qty
    FROM iscewmsdb.imchecksum t1
    INNER JOIN iscewmsdb.imchecksumitem t2
        ON t1.entid = t2.entid AND t1.sheetid = t2.sheetid
    INNER JOIN iscemdmdb.bmgoodsowner t3
        ON t2.entid = t3.entid AND t2.gdid = t3.gdid
    LEFT JOIN iscemdmdb.bmbrand t4
        ON t4.entid = t4.entid AND t3.brandid = t4.brandid
    WHERE t1.flag <> 99
      AND t2.operatedate >= {{MONTH_12_START}}
      AND t2.operatedate <  DATE_ADD({{TODAY_DATE}}, INTERVAL 1 DAY)
    GROUP BY DATE_FORMAT(t2.operatedate, '%Y-%m'), t1.importsumno, t2.gdid
) x
GROUP BY x.ym, x.Brand_ID
ORDER BY month, brand_code;
