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

-- ============================================================
-- 以下查询（2026-11-27 新增）供页 11「呆滞库存明细」在「最近出库」之后
-- 补两列：30 天内下单量 / 30 天内分配量（omExp 单据口径）。
--   2026-11-27 第三批再补 Order_Date = MAX(t1.sheetdate)（最近一次下单日）。
--
-- 口径说明:
--   1) 单据类型 9123000 / 9123008（零售）、9123002（批发）、9123003（领用）；
--      排除 9123005，与周报 Outbound 段一致。
--   2) 日期窗口 {{LAST_30_START}} ~ {{TODAY_DATE}}，滚动 30 天含当天，
--      按单据日 omexp.sheetdate 归集（与库龄的 lastoutdate 不同源）。
--   3) 粒度 = 品牌 × 商品(GDID)；orderqty -> Order_Qty_30d，
--      locateqty -> Allocate_Qty_30d。
--      注意：业务方初版 SQL 写的是 SUM(realqty) AS Delivery_Qty，但页面要的是
--      「分配量」；实测呆滞商品 30 天 realqty 全为 0（下单 2,916 / 分配 282 / 配送 0），
--      2026-11-27 经确认改用 locateqty 作第二列，不用 realqty。
--   4) 页面按 (Brand_ID, Item_No) 关联明细行；同一商品分布在多个存货地时
--      各明细行显示同一数量，合计行按 (品牌, 商品) 去重后求和，避免重复计件。
--   5) Order_Date = MAX(t1.sheetdate)，即该品牌 × 商品在窗口内最近一次下单日。
--   6) 品牌未匹配（bmgoodsowner 无记录）的明细不在本查询内，页面对应数值列显示 0、日期留空。
-- ============================================================

-- @query:slow_moving_30d_outbound
-- 30 天内有单商品的下单量 / 分配量（按品牌 × 商品）
SELECT
    t4.brandid              AS Brand_ID,
    t2.gdid                 AS Item_No,
    SUM(t2.orderqty)        AS Order_Qty_30d,
    SUM(t2.locateqty)       AS Allocate_Qty_30d,
    MAX(t1.sheetdate)       AS Order_Date
FROM iscewmsdb.omexp t1
INNER JOIN iscewmsdb.omexpitem t2
    ON t1.sheetid = t2.sheetid
LEFT JOIN iscemdmdb.bmgoodsowner t4
    ON t2.ownerid = t4.ownerid
    AND t2.gdid = t4.gdid
INNER JOIN iscemdmdb.bmbrand t5
    ON t4.brandid = t5.brandid
WHERE t1.sheettype IN ('9123000', '9123008', '9123002', '9123003')
  AND t1.sheetdate >= {{LAST_30_START}}
  AND t1.sheetdate <= {{TODAY_DATE}}
GROUP BY t4.brandid, t2.gdid;

-- ============================================================
-- 以下查询（2026-11-27 第二批新增）供页 11「呆滞库存明细」再补一列
-- 「30 天内验收数量 Receiving Qty (30d)」（imchecksum 验收单口径）。
--   2026-11-27 第三批再补 Receiving_Date = MAX(t1.sheetdate)（最近一次验收日）。
--   1) 单据: imchecksum + imchecksumitem，排除 flag = 99 作废单；
--      按单据日 imchecksum.sheetdate 归集，日期窗口与出段两列相同
--      （{{LAST_30_START}} ~ {{TODAY_DATE}}，滚动 30 天含当天）。
--   2) 数量: SUM(t2.checkqty)；Receiving_Date = MAX(t1.sheetdate)，
--      即该品牌 × 商品在窗口内最近一次验收日；粒度 = 品牌 × 商品(GDID)。
--      页面按 (Brand_ID, Item_No) 关联明细行，合计按品牌 × 商品去重。
-- ============================================================

-- @query:slow_moving_30d_receiving
-- 30 天内验收数量（按品牌 × 商品）
SELECT
    t4.brandid              AS Brand_ID,
    t2.gdid                 AS Item_No,
    SUM(t2.checkqty)        AS Receiving_Qty_30d,
    MAX(t1.sheetdate)       AS Receiving_Date
FROM iscewmsdb.imchecksum t1
INNER JOIN iscewmsdb.imchecksumitem t2
    ON t1.sheetid = t2.sheetid
LEFT JOIN iscemdmdb.bmgoodsowner t4
    ON t2.ownerid = t4.ownerid
    AND t2.gdid = t4.gdid
INNER JOIN iscemdmdb.bmbrand t5
    ON t4.brandid = t5.brandid
WHERE t1.flag <> 99
  AND t1.sheetdate >= {{LAST_30_START}}
  AND t1.sheetdate <= {{TODAY_DATE}}
GROUP BY t4.brandid, t2.gdid;
