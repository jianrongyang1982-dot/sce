-- ============================================================
-- Sheet: 14 配送满足率分析 Fill Rate Analysis
-- 数据源: iscewmsdb.dwd_outbound
-- 单据类型: Document_Type IN ('9123000','9123008')
-- 说明: 门店 × 品牌 × 月份交叉矩阵（交叉表）
--       基础数据与 Sheet 12 同源，程序端将做交叉表透视
--       行: 门店·品牌, 列: 月份, 值: 配送行数满足率%
--       行口径: 满足行 = Delivery_Qty >= Order_Qty 的明细行
-- 排除品类（与 Sheet 13 保持一致）:
--   Category_No NOT IN ('201','202','103','118','120','507')
--   即 Product Accessories / NON STOCK / GWP / Material / Accessories / N2
--   Category_No 为 NULL 的行会被 NOT IN 一并排除
-- 单据状态过滤（与 Sheet 13 保持一致）:
--   Flag = 100 正式生效单据；Flag = 1 为未配送挂单，配送满足率仅 9.18%，排除
-- ============================================================

-- @query:fill_rate_analysis
-- 配送满足率分析基础数据（程序端透视为交叉表）
-- 注: 2026-11-11 起本页改为**行口径**：订单行数 / 配送满足行数 / 配送行数满足率。
--     件数口径（ordered / allocated / delivered / alloc_fill_rate / deliv_fill_rate）
--     只在 Sheet 12（配送满足率明细）展示，本页不再返回。
--     满足行 = Delivery_Qty >= Order_Qty 的明细行（整行足量配送）。
SELECT
    T1.Store_ID AS store_code,
    MAX(T1.Store_Name) AS store_name,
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
GROUP BY T1.Brand_ID, T1.Store_ID, DATE_FORMAT(Sheet_Date, '%Y-%m')
ORDER BY T1.Store_ID, T1.Brand_ID, DATE_FORMAT(Sheet_Date, '%Y-%m');
