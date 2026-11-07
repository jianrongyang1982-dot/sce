-- ============================================================
-- Sheet: 10 呆滞库存 Slow-moving
-- 数据源: iscewmsdb.invcellqty + iscewmsdb.cmcell + iscemdmdb.bmgoodsdc + iscemdmdb.bmgoodsowner + iscemdmdb.bmbrand
-- 说明: 按品牌 · 库龄天数分档统计 SKU 数量
--   - Sku_Count            : 该品牌商品品项总数（内层按 shopid+ownerid+gdid 分组后的行数）
--   - Aging_30_Bucket      : 0-30 天
--   - Aging_90_Bucket      : 31-90 天
--   - Aging_180_Bucket     : 91-180 天
--   - More_Than_Aging_Bucket : >180 天
-- 注意: 统计的是各库龄段内的 SKU 数量（非库存数量）
--       每个 SKU 恰好落入一个库龄档，因此 Sku_Count = 四档之和 = 合计
--       默认日期 '2025-10-31' 为兜底值
-- ============================================================

-- @query:slow_moving
-- 呆滞库存按品牌汇总
SELECT
    Brand_ID,
    MAX(Brand_Name) AS Brand_Name,
    COUNT(Item_No) AS Sku_Count,
    SUM(Aging_30_Bucket) AS Aging_30_Bucket,
    SUM(Aging_90_Bucket) AS Aging_90_Bucket,
    SUM(Aging_180_Bucket) AS Aging_180_Bucket,
    SUM(More_Than_Aging_Bucket) AS More_Than_Aging_Bucket
FROM (
    SELECT
        SHOPID,
        Owner_ID,
        Owner_Name,
        Brand_ID,
        Brand_Name,
        Item_No,
        CASE WHEN Aging_Bucket = 1 THEN 1 ELSE 0 END AS Aging_30_Bucket,
        CASE WHEN Aging_Bucket = 2 THEN 1 ELSE 0 END AS Aging_90_Bucket,
        CASE WHEN Aging_Bucket = 3 THEN 1 ELSE 0 END AS Aging_180_Bucket,
        CASE WHEN Aging_Bucket = 4 THEN 1 ELSE 0 END AS More_Than_Aging_Bucket
    FROM (
        SELECT
            T1.SHOPID,
            T1.ownerid AS Owner_ID,
            MAX(t1.ownername) AS Owner_Name,
            t4.Brandid AS Brand_ID,
            MAX(t5.brandname) AS Brand_Name,
            t1.gdid AS Item_No,
            MAX(t1.gdname) AS Item_Name,
            MAX(t1.barcode) AS Barcode,
            MAX(t1.skuunit) AS Unit,
            SUM(t1.qty) AS Inventory_Qty,
            MAX(t3.lastindate) AS Last_In_Date,
            MAX(t3.lastoutdate) AS Last_Out_Date,
            DATEDIFF(CURDATE(), COALESCE(MAX(t3.lastoutdate), MAX(t3.lastindate), '2025-10-31')) AS Aging_Over_Days,
            CASE
                WHEN DATEDIFF(CURDATE(), COALESCE(MAX(t3.lastoutdate), MAX(t3.lastindate), '2025-10-31')) BETWEEN 0 AND 30 THEN 1
                WHEN DATEDIFF(CURDATE(), COALESCE(MAX(t3.lastoutdate), MAX(t3.lastindate), '2025-10-31')) BETWEEN 31 AND 90 THEN 2
                WHEN DATEDIFF(CURDATE(), COALESCE(MAX(t3.lastoutdate), MAX(t3.lastindate), '2025-10-31')) BETWEEN 91 AND 180 THEN 3
                ELSE 4
            END AS Aging_Bucket
        FROM iscewmsdb.invcellqty t1
        INNER JOIN iscewmsdb.cmcell t2
            ON t1.shopid = t2.shopid
            AND t1.cellno = t2.cellno
            AND t2.buffertype IN ('0')
            AND t2.cellhabitude IN ('1', '5')
        LEFT JOIN iscemdmdb.bmgoodsdc t3
            ON t1.shopid = t3.shopid
            AND t1.ownerid = t3.ownerid
            AND t1.gdid = t3.gdid
        LEFT JOIN iscemdmdb.bmgoodsowner t4
            ON t1.ownerid = t4.ownerid
            AND t1.gdid = t4.gdid
        INNER JOIN iscemdmdb.bmbrand t5
            ON t4.brandid = t5.brandid
        WHERE 1 = 1
            AND t1.deptid IN ('000000')
        GROUP BY T1.shopid, t1.ownerid, t1.gdid
    ) t1
    WHERE 1 = 1
) T1
GROUP BY Brand_ID
ORDER BY Brand_ID;
