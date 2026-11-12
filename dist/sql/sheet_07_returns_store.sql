-- ============================================================
-- Sheet: 6 退货(门店) Store Return
-- 数据源: iscewmsdb.dwd_return
-- 单据类型: Document_Type = 9112000
-- 字段映射:
--   Sheet_Date     -> 业务日期 (date)
--   Brand_ID       -> 品牌编码
--   Brand_Name     -> 品牌名称
--   Sheet_ID       -> 单据编码
--   Store_ID       -> 门店编码
--   Store_Name     -> 门店名称
--   Order_Qty      -> 退货数量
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
    SUM(d.Order_Qty)                  AS qty
FROM iscewmsdb.dwd_return d
INNER JOIN (
              SELECT 'today'      AS period, {{TODAY_DATE}} AS d_start,      {{TODAY_DATE}} AS d_end
    UNION ALL SELECT 'this_week',  {{THIS_WEEK_START}},  {{THIS_WEEK_END}}
    UNION ALL SELECT 'last_week',  {{LAST_WEEK_START}},  {{LAST_WEEK_END}}
    UNION ALL SELECT 'this_month', {{THIS_MONTH_START}}, {{THIS_MONTH_END}}
    UNION ALL SELECT 'last_month', {{LAST_MONTH_START}}, {{LAST_MONTH_END}}
) p
    ON d.Sheet_Date BETWEEN p.d_start AND p.d_end
WHERE d.Document_Type = 9112000
  AND d.Sheet_Date >= {{LAST_MONTH_START}}
  AND d.Sheet_Date <= {{TODAY_DATE}}
GROUP BY p.period, d.Brand_ID, d.Brand_Name
ORDER BY p.period, brand_code;

-- @query:monthly_12m
-- 近 12 个月月度汇总（全部品牌合计，不分品牌）
-- 注：去重类指标按整月去重，不是各品牌相加，避免重复计数
SELECT
    DATE_FORMAT(d.Sheet_Date, '%Y-%m')  AS month,
    COUNT(DISTINCT d.Store_ID)        AS store_cnt,
    COUNT(DISTINCT d.Sheet_ID)        AS order_cnt,
    COUNT(*)                          AS line_cnt,
    SUM(d.Order_Qty)                  AS qty
FROM iscewmsdb.dwd_return d
WHERE d.Document_Type = 9112000
  AND d.Sheet_Date >= {{MONTH_12_START}}
  AND d.Sheet_Date <= {{TODAY_DATE}}
GROUP BY DATE_FORMAT(d.Sheet_Date, '%Y-%m')
ORDER BY month;

-- @query:monthly_12m_by_brand
-- 近 12 个月「月份 × 品牌」明细，供本页月度统计区按品牌分块转置。
-- 口径与 monthly_12m 一致（退货单日期 Sheet_Date、单据类型 9112000）。
-- 注意：品牌行的 store_cnt / 订单数 是品牌内去重，各行相加不等于全品牌小计；
--       末块「全品牌小计」固定取 monthly_12m 口径。
SELECT
    DATE_FORMAT(d.Sheet_Date, '%Y-%m')  AS month,
    IFNULL(d.Brand_ID, -1)              AS brand_code,
    IFNULL(d.Brand_Name, '未分类')       AS brand_name,
    COUNT(DISTINCT d.Store_ID)          AS store_cnt,
    COUNT(DISTINCT d.Sheet_ID)          AS order_cnt,
    COUNT(*)                            AS line_cnt,
    SUM(d.Order_Qty)                    AS qty
FROM iscewmsdb.dwd_return d
WHERE d.Document_Type = 9112000
  AND d.Sheet_Date >= {{MONTH_12_START}}
  AND d.Sheet_Date <= {{TODAY_DATE}}
GROUP BY DATE_FORMAT(d.Sheet_Date, '%Y-%m'),
         IFNULL(d.Brand_ID, -1), IFNULL(d.Brand_Name, '未分类')
ORDER BY month, brand_code;
