-- ============================================================
-- Sheet: 12 配送满足率 Fill Rate
-- 数据源: iscewmsdb.dwd_outbound
-- 单据类型: Document_Type IN ('9123000','9123008')
-- 字段映射:
--   Store_ID       -> 门店编码
--   Store_Name     -> 门店名称
--   Brand_ID       -> 品牌编码
--   Brand_Name     -> 品牌名称
--   Sheet_Date     -> 业务日期 (varchar(26)，SQL中用DATE()转换)
--   Order_Qty      -> 订单数量
--   Allocate_Qty   -> 分配数量
--   Delivery_Qty   -> 配送数量
-- 说明: 按门店·品牌·月份汇总，计算分配满足率、配送满足率，
--       以及按「行」口径的 订单行数 / 配送满足行数 / 配送行数满足率
--   - 件数口径: alloc_fill_rate = 分配数量 ÷ 订单数量, deliv_fill_rate = 配送数量 ÷ 订单数量
--   - 行口径  : delivery_line_fill_rate = 满足行数 ÷ 订单行数
--               满足行 = Delivery_Qty >= Order_Qty 的明细行（整行足量配送）
-- 排除品类（非售卖物料类，不计入满足率）:
--   Category_No 为 3 位品类编码，直接排除以下 6 类：
--     103 = Product Accessories（门店用品/收银纸/陈列，件数最大）
--     507 = NON STOCK（购物袋/赠品/样品/试用装/纸袋）
--     120 = GWP（赠品，Category_Name 有少量脏数据写作 KID'S APPAREL）
--     202 = Material（DZL 购物袋/物料）
--     201 = Accessories（鞋垫/袜子/家居/鞋面装饰）
--     118 = N2（其他）
--   注: Category_No 为 NULL 的行会被 NOT IN 一并排除（共 1,582 行）
-- 单据状态过滤:
--   Flag = 100 为正式生效单据；Flag = 1 为未配送挂单（如 HOOGA CW / HG02），
--   其 Delivery_Qty 全为 0（配送满足率仅 9.18%），计入会严重拉低整体满足率，故排除
-- ============================================================

-- @query:fill_rate
-- 配送满足率明细（按门店·品牌·月份）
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
    ROUND(SUM(Allocate_Qty) / SUM(Order_Qty), 4) AS alloc_fill_rate,
    ROUND(SUM(Delivery_Qty) / SUM(Order_Qty), 4) AS deliv_fill_rate,
    -- 行口径（2026-11-11 新增）：订单行数 / 配送满足行数 / 配送行数满足率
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
