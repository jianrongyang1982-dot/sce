-- ============================================================
-- Sheet: 11 配送差异 Delivery Discrepancy
-- 数据源: iscewmsdb.dwd_discrepancy
-- 字段映射:
--   Sheet_Date    -> 配送日期 (date)
--   Ration_Dif    -> 差异类型 (1=短发 Short / 2=超发 Over)
--   Brand_ID      -> 品牌编码
--   Brand_Name    -> 品牌名称
--   Store_ID      -> 门店编码
--   Sheet_ID      -> 返配单号（单据编码）
--   Order_Qty     -> 订单数量（差异数量）
-- 口径说明（重要）:
--   1) 三个查询统一 CROSS JOIN 驱动表输出 ration_group 三组:
--        1 = 短发 Short     (Ration_Dif = 1, 同步服务 DWD_Discrepancy / umuntread)
--        2 = 超发 Over      (Ration_Dif = 2, 同步服务 DWD_Discrepancy_Outbound / omexp)
--        0 = 全部差异 All   (Ration_Dif = 1 + 2, 末尾对照合计套, 与改造前口径一致)
--      条件 (g.ration_group = 0 OR d.Ration_Dif = g.ration_group) 使 0 组匹配全部行
--      且每行只出现一次, 不会重复计数。
--   2) 「全部差异」组必须在 SQL 层单独聚合: store_cnt / order_cnt 是
--      COUNT(DISTINCT ...), 短发与超发的结果行相加会重复计数, 不能由生成器累加。
--   3) 月度统计区按品牌分块转置（同「3 零售发货 Retail」）:
--      monthly_12m          -> 转置末块「全品牌小计」(去重口径正确)
--      monthly_12m_by_brand -> 各品牌明细块
--   4) 差异记录本身即代表差异, 每行一条差异记录。
-- ============================================================

-- @query:brand_period
-- 五时段 × 差异类型 × 品牌 长表: 每行 = 一个时段 × 一个 ration_group × 一个品牌
SELECT
    p.period                          AS period,
    g.ration_group                    AS ration_group,
    IFNULL(d.Brand_ID, -1)            AS brand_code,
    IFNULL(d.Brand_Name, '未分类')     AS brand_name,
    COUNT(DISTINCT d.Store_ID)        AS store_cnt,
    COUNT(DISTINCT d.Sheet_ID)        AS order_cnt,
    COUNT(*)                          AS line_cnt,
    SUM(d.Order_Qty)                  AS qty
FROM iscewmsdb.dwd_discrepancy d
INNER JOIN (
              SELECT 'today'      AS period, {{TODAY_DATE}} AS d_start,      {{TODAY_DATE}} AS d_end
    UNION ALL SELECT 'this_week',  {{THIS_WEEK_START}},  {{THIS_WEEK_END}}
    UNION ALL SELECT 'last_week',  {{LAST_WEEK_START}},  {{LAST_WEEK_END}}
    UNION ALL SELECT 'this_month', {{THIS_MONTH_START}}, {{THIS_MONTH_END}}
    UNION ALL SELECT 'last_month', {{LAST_MONTH_START}}, {{LAST_MONTH_END}}
) p
    ON d.Sheet_Date BETWEEN p.d_start AND p.d_end
CROSS JOIN (
              SELECT 1 AS ration_group
    UNION ALL SELECT 2
    UNION ALL SELECT 0
) g
WHERE 1 = 1
  AND (g.ration_group = 0 OR d.Ration_Dif = g.ration_group)
  AND d.Sheet_Date >= {{LAST_MONTH_START}}
  AND d.Sheet_Date <= {{TODAY_DATE}}
GROUP BY p.period, g.ration_group, d.Brand_ID, d.Brand_Name
ORDER BY g.ration_group, p.period, brand_code;

-- @query:monthly_12m
-- 近 12 个月 × 差异类型 月度汇总（全部品牌合计, 供转置末块「全品牌小计」）
-- 注: 去重类指标按整月去重, 不是各品牌相加, 避免重复计数
SELECT
    g.ration_group                      AS ration_group,
    DATE_FORMAT(d.Sheet_Date, '%Y-%m')  AS month,
    COUNT(DISTINCT d.Store_ID)          AS store_cnt,
    COUNT(DISTINCT d.Sheet_ID)          AS order_cnt,
    COUNT(*)                            AS line_cnt,
    SUM(d.Order_Qty)                    AS qty
FROM iscewmsdb.dwd_discrepancy d
CROSS JOIN (
              SELECT 1 AS ration_group
    UNION ALL SELECT 2
    UNION ALL SELECT 0
) g
WHERE 1 = 1
  AND (g.ration_group = 0 OR d.Ration_Dif = g.ration_group)
  AND d.Sheet_Date >= {{MONTH_12_START}}
  AND d.Sheet_Date <= {{TODAY_DATE}}
GROUP BY g.ration_group, DATE_FORMAT(d.Sheet_Date, '%Y-%m')
ORDER BY g.ration_group, month;

-- @query:monthly_12m_by_brand
-- 近 12 个月 × 差异类型 × 品牌 明细, 供月度统计区按品牌分块转置
-- 注意: 品牌行的 差异门店数 / 差异订单数 是「品牌内去重」, 各行相加不等于全品牌小计,
--       因此每月仍单独保留 monthly_12m 小计行。
SELECT
    g.ration_group                      AS ration_group,
    DATE_FORMAT(d.Sheet_Date, '%Y-%m')  AS month,
    IFNULL(d.Brand_ID, -1)              AS brand_code,
    IFNULL(d.Brand_Name, '未分类')       AS brand_name,
    COUNT(DISTINCT d.Store_ID)          AS store_cnt,
    COUNT(DISTINCT d.Sheet_ID)          AS order_cnt,
    COUNT(*)                            AS line_cnt,
    SUM(d.Order_Qty)                    AS qty
FROM iscewmsdb.dwd_discrepancy d
CROSS JOIN (
              SELECT 1 AS ration_group
    UNION ALL SELECT 2
    UNION ALL SELECT 0
) g
WHERE 1 = 1
  AND (g.ration_group = 0 OR d.Ration_Dif = g.ration_group)
  AND d.Sheet_Date >= {{MONTH_12_START}}
  AND d.Sheet_Date <= {{TODAY_DATE}}
GROUP BY g.ration_group, DATE_FORMAT(d.Sheet_Date, '%Y-%m'),
         IFNULL(d.Brand_ID, -1), IFNULL(d.Brand_Name, '未分类')
ORDER BY g.ration_group, brand_code, month;
