-- ============================================================
-- Sheet: 10 呆滞库存 Slow-moving
-- 数据源: iscewmsdb.invcellqty + iscewmsdb.cmcell + iscemdmdb.bmgoodsdc
--         + iscemdmdb.bmgoodsowner + iscemdmdb.bmbrand + iscewmsdb.v_goods
-- 说明: 按品牌 · 库龄天数分档统计 SKU 数量 + 库存金额
--   - Sku_Count              : 该品牌商品品项总数（内层按 shopid+ownerid+gdid 分组后的行数）
--   - Aging_30_Bucket        : 0-30 天 SKU 数      / Inv_amt_30d        : 0-30 天库存金额
--   - Aging_90_Bucket        : 31-90 天 SKU 数     / Inv_amt_90d        : 31-90 天库存金额
--   - Aging_180_Bucket       : 91-180 天 SKU 数    / Inv_amt_180d       : 91-180 天库存金额
--   - More_Than_Aging_Bucket : >180 天 SKU 数      / Inv_amt_Other      : >180 天库存金额
--   金额 = 该品项库存数量 × 建议零售价（v_goods.adviceprice）
-- 注意: 统计的是各库龄段内的 SKU 数量（非库存数量）
--       每个 SKU 恰好落入一个库龄档，因此 Sku_Count = 四档之和 = 合计
--       默认日期 '2025-10-31' 为兜底值
--       v_goods 每个 GDID 有 2 行（entid 1 / 2 各一条），必须先按 GDID 聚合再 JOIN，
--       否则 invcellqty 的行被放大 2 倍，库存数量与金额都会翻倍；
--       Hooga(1999) 的商品不在 v_goods 中（属另一 entid），故用 LEFT JOIN 保留其
--       SKU 数，金额落 0（报表金额列显示 -，不参与合计）
-- ============================================================

-- @query:slow_moving
-- 呆滞库存按品牌汇总（SKU 数 + 库存金额）
SELECT
    Brand_ID,
    MAX(Brand_Name) AS Brand_Name,
    COUNT(Item_No) AS Sku_Count,
    SUM(Aging_30_Bucket) AS Aging_30_Bucket,
    SUM(Inv_amt_30d) AS Inv_amt_30d,
    SUM(Aging_90_Bucket) AS Aging_90_Bucket,
    SUM(Inv_amt_90d) AS Inv_amt_90d,
    SUM(Aging_180_Bucket) AS Aging_180_Bucket,
    SUM(Inv_amt_180d) AS Inv_amt_180d,
    SUM(More_Than_Aging_Bucket) AS More_Than_Aging_Bucket,
    SUM(Inv_amt_Other) AS Inv_amt_Other
FROM (
    SELECT
        SHOPID,
        Owner_ID,
        Owner_Name,
        Brand_ID,
        Brand_Name,
        Item_No,
        CASE WHEN Aging_Bucket = 1 THEN 1 ELSE 0 END AS Aging_30_Bucket,
        CASE WHEN Aging_Bucket = 1 THEN t1.Inventory_Qty * adviceprice ELSE 0 END AS Inv_amt_30d,
        CASE WHEN Aging_Bucket = 2 THEN 1 ELSE 0 END AS Aging_90_Bucket,
        CASE WHEN Aging_Bucket = 2 THEN t1.Inventory_Qty * adviceprice ELSE 0 END AS Inv_amt_90d,
        CASE WHEN Aging_Bucket = 3 THEN 1 ELSE 0 END AS Aging_180_Bucket,
        CASE WHEN Aging_Bucket = 3 THEN t1.Inventory_Qty * adviceprice ELSE 0 END AS Inv_amt_180d,
        CASE WHEN Aging_Bucket = 4 THEN 1 ELSE 0 END AS More_Than_Aging_Bucket,
        CASE WHEN Aging_Bucket = 4 THEN t1.Inventory_Qty * adviceprice ELSE 0 END AS Inv_amt_Other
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
            END AS Aging_Bucket,
            NVL(MAX(t6.adviceprice), 0) AS adviceprice
        FROM iscewmsdb.invcellqty t1
        INNER JOIN iscewmsdb.cmcell t2
            ON t1.shopid = t2.shopid
            AND t1.cellno = t2.cellno
            AND t2.buffertype IN ('0')
        LEFT JOIN iscemdmdb.bmgoodsdc t3
            ON t1.shopid = t3.shopid
            AND t1.ownerid = t3.ownerid
            AND t1.gdid = t3.gdid
        LEFT JOIN iscemdmdb.bmgoodsowner t4
            ON t1.ownerid = t4.ownerid
            AND t1.gdid = t4.gdid
        INNER JOIN iscemdmdb.bmbrand t5
            ON t4.brandid = t5.brandid
        -- 建议零售价：先按 GDID 聚合去重（v_goods 每 GDID 两行 entid 1/2），再关联
        LEFT JOIN (
            SELECT GDID, MAX(adviceprice) AS adviceprice
            FROM iscewmsdb.v_goods
            GROUP BY GDID
        ) t6
            ON T1.GDID = t6.GDID
        WHERE 1 = 1
            AND t1.deptid IN ('000000')
        GROUP BY T1.shopid, t1.ownerid, t1.gdid
    ) t1
    WHERE 1 = 1
) T1
GROUP BY Brand_ID
ORDER BY Brand_ID;

-- @query:slow_moving_detail
-- 呆滞商品明细 —— 只列 31 天以上（0-30 天不显示）
--   Aging_Bucket: 2 = 31-90天 / 3 = 91-180天 / 4 = >180天
--   一行 = 一个存货地(SHOPID) × 货主 × 商品(GDID)，内层与 @query:slow_moving 完全同源，
--   因此按档汇总的 SKU 数与库存金额与主表逐档一致（差异仅来自四舍五入）
--   Inventory_Amount = 库存数量 × 建议零售价（adviceprice）；无建议零售价时为 0
--   排序：库龄档 → 品牌 → 库龄天数倒序（最老的在前）→ 商品编码
SELECT
    x.Aging_Bucket      AS Aging_Bucket,
    x.Brand_ID          AS Brand_ID,
    x.Brand_Name        AS Brand_Name,
    x.SHOPID            AS SHOPID,
    x.Item_No           AS Item_No,
    x.Item_Name         AS Item_Name,
    x.Barcode           AS Barcode,
    x.Unit              AS Unit,
    x.Inventory_Qty     AS Inventory_Qty,
    x.Aging_Over_Days   AS Aging_Over_Days,
    x.Last_In_Date      AS Last_In_Date,
    x.Last_Out_Date     AS Last_Out_Date,
    x.adviceprice       AS adviceprice,
    ROUND(x.Inventory_Qty * x.adviceprice, 2) AS Inventory_Amount
FROM (
    SELECT
        T1.SHOPID,
        T1.ownerid AS Owner_ID,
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
        END AS Aging_Bucket,
        NVL(MAX(t6.adviceprice), 0) AS adviceprice
    FROM iscewmsdb.invcellqty t1
    INNER JOIN iscewmsdb.cmcell t2
        ON t1.shopid = t2.shopid
        AND t1.cellno = t2.cellno
        AND t2.buffertype IN ('0')
    LEFT JOIN iscemdmdb.bmgoodsdc t3
        ON t1.shopid = t3.shopid
        AND t1.ownerid = t3.ownerid
        AND t1.gdid = t3.gdid
    LEFT JOIN iscemdmdb.bmgoodsowner t4
        ON t1.ownerid = t4.ownerid
        AND t1.gdid = t4.gdid
    INNER JOIN iscemdmdb.bmbrand t5
        ON t4.brandid = t5.brandid
    LEFT JOIN (
        SELECT GDID, MAX(adviceprice) AS adviceprice
        FROM iscewmsdb.v_goods
        GROUP BY GDID
    ) t6
        ON T1.GDID = t6.GDID
    WHERE 1 = 1
        AND t1.deptid IN ('000000')
    GROUP BY T1.shopid, t1.ownerid, t1.gdid
) x
WHERE x.Aging_Bucket >= 2
ORDER BY x.Aging_Bucket, x.Brand_ID, x.Aging_Over_Days DESC, x.Item_No;
