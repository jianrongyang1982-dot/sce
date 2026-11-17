-- ============================================================
-- Sheet: 15 品牌配送满足率分析 Brand Fill Rate Analysis
-- 数据源: iscewmsdb.dwd_outbound
-- 单据类型: Document_Type IN ('9123000','9123008')
-- 说明: 只按「品牌 × 月份」聚合（不拆门店），行口径：
--         order_line_count        订单行数
--         delivered_line_count    配送满足行数（Delivery_Qty >= Order_Qty 的明细行）
--         delivery_line_fill_rate 配送行数满足率 = 满足行数 ÷ 订单行数
--       页面分两块：① 按品牌分块转置的数据表；② 全品牌同一张折线图（X=月份，Y=满足率%）
-- 排除品类（与 Sheet 12 / 13 保持一致）:
--   Category_No NOT IN ('201','202','103','118','120','507')
--   即 Product Accessories / NON STOCK / GWP / Material / Accessories / N2
--   Category_No 为 NULL 的行会被 NOT IN 一并排除
-- 单据状态过滤（与 Sheet 12 / 13 保持一致）:
--   Flag = 100 正式生效单据；Flag = 1 为未配送挂单，满足率极低，排除
-- 命名: 文件名沿用 sheet_17_* 序号，避免与既有 sheet_14_fill_rate_analysis.sql 冲突
-- ============================================================

-- @query:brand_fill_rate
-- 品牌配送满足率（品牌 × 月份，行口径）
SELECT
    T1.Brand_ID AS brand_code,
    MAX(T1.Brand_Name) AS brand_name,
    DATE_FORMAT(Sheet_Date, '%Y-%m') AS month,
    COUNT(*) AS order_line_count,
    SUM(CASE WHEN T1.Delivery_Qty >= T1.Order_Qty THEN 1 ELSE 0 END) AS delivered_line_count,
    ROUND(SUM(CASE WHEN T1.Delivery_Qty >= T1.Order_Qty THEN 1 ELSE 0 END) / COUNT(*), 4)
        AS delivery_line_fill_rate
FROM iscewmsdb.dwd_outbound T1
WHERE Document_Type IN ('9123000', '9123008')
  AND T1.Category_No NOT IN ('201', '202', '103', '118', '120', '507')
  AND T1.Flag = 100
GROUP BY T1.Brand_ID, DATE_FORMAT(Sheet_Date, '%Y-%m')
ORDER BY T1.Brand_ID, DATE_FORMAT(Sheet_Date, '%Y-%m');
