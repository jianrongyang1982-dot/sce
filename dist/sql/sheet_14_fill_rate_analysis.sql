-- ============================================================
-- Sheet: 13 配送满足率分析 Fill Rate Analysis
-- 数据源: iscewmsdb.dwd_outbound
-- 单据类型: Document_Type IN ('9123000','9123008')
-- 说明: 门店 × 品牌 × 月份交叉矩阵（交叉表）
--       基础数据与 Sheet 13 相同，程序端将做交叉表透视
--       行: 门店·品牌, 列: 月份, 值: 配送满足率%
-- 排除品类（与 Sheet 13 保持一致）:
--   Category_No NOT IN ('201','202','103','118','120','507')
--   即 Product Accessories / NON STOCK / GWP / Material / Accessories / N2
--   Category_No 为 NULL 的行会被 NOT IN 一并排除
-- 单据状态过滤（与 Sheet 13 保持一致）:
--   Flag = 100 正式生效单据；Flag = 1 为未配送挂单，配送满足率仅 9.18%，排除
-- ============================================================

-- @query:fill_rate_analysis
-- 配送满足率分析基础数据（程序端透视为交叉表）
-- 注: 本页只展示「配送满足率」，故只返回 deliv_fill_rate；
--     分配满足率 alloc_fill_rate 仅在 Sheet 12（配送满足率明细）展示，本页不再计算
SELECT
    T1.Store_ID AS store_code,
    MAX(T1.Store_Name) AS store_name,
    T1.Brand_ID AS brand_code,
    MAX(T1.Brand_Name) AS brand_name,
    DATE_FORMAT(Sheet_Date, '%Y-%m') AS month,
    SUM(Order_Qty) AS ordered,
    SUM(Allocate_Qty) AS allocated,
    SUM(T1.Delivery_Qty) AS delivered,
    -- 满足率保留 4 位小数：Excel 按 0.00% 格式显示即为 2 位小数百分比
    -- （若只保留 2 位，0.9992 会被 ROUND 成 1.00，显示成 100.00% 失真）
    ROUND(SUM(Delivery_Qty) / SUM(Order_Qty), 4) AS deliv_fill_rate
FROM iscewmsdb.dwd_outbound T1
WHERE Document_Type IN ('9123000', '9123008')
  AND T1.Category_No NOT IN ('201', '202', '103', '118', '120', '507')
  AND T1.Flag = 100
GROUP BY T1.Brand_ID, T1.Store_ID, DATE_FORMAT(Sheet_Date, '%Y-%m')
ORDER BY T1.Store_ID, T1.Brand_ID, DATE_FORMAT(Sheet_Date, '%Y-%m');
