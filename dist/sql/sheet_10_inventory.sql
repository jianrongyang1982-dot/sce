-- ============================================================
-- Sheet: 9 库存 Inventory
-- 数据源: iscewmsdb.invcellqty + iscewmsdb.cmcell + iscemdmdb.bmgoodsowner + iscemdmdb.bmbrand
-- 说明: 按品牌 · 存货地拆分库存快照（数量 + 金额）
--       本文件含两个互不影响、各自独立执行的查询:
--         @query:inventory          原库存明细（按品牌 · 存货地），保持不变
--         @query:inventory_sku_count 库存页 C 列 Sku_Count，仅按品牌去重
-- 注意: 库存金额为固定 0（待接入财务数据）
-- ============================================================

-- @query:inventory
-- 库存快照查询（实时，无需日期过滤）
-- Sku_Count: 该品牌在该存货地内的 SKU 品项数（COUNT(DISTINCT gdid)），
--            供库存页每个存货地下方的「SKU数」子列使用。
SELECT
    T4.brandid AS Brand_ID,
    MAX(T4.brandname) AS Brand_Name,
    T1.deptid AS Department_ID,
    MAX(T1.deptname) AS Department_Name,
    COUNT(DISTINCT T1.gdid) AS Sku_Count,
    SUM(T1.qty) AS Inventory_Qty,
    SUM(T1.QTY*T5.adviceprice) as Inventory_Amount
FROM iscewmsdb.invcellqty T1
INNER JOIN iscewmsdb.cmcell T2
    ON T1.SHOPID = T2.SHOPID
    AND T1.CELLNO = T2.CELLNO
    AND T2.buffertype = '0'
LEFT JOIN iscemdmdb.bmgoodsowner T3
    ON T1.ownerid = T3.ownerid
    AND T1.gdid = T3.GDID
INNER JOIN iscemdmdb.bmbrand T4
    ON T3.brandid = T4.brandid
INNER JOIN iscewmsdb.v_goods T5 ON T1.GDID=T5.GDID AND T5.dbsplitcode='1'
GROUP BY T4.brandid, T1.deptid
ORDER BY T4.brandid, T1.deptid;


-- @query:inventory_sku_count
-- 库存页 C 列 Sku_Count 的独立取数（与上方库存快照查询互不影响）。
-- 口径: 按用户确认去掉 deptid，只 GROUP BY T4.brandid；
--       COUNT(DISTINCT T1.gdid) 跨全部存货地对 SKU 去重，每品牌一行。
-- 表连接与过滤条件与上方查询保持一致（buffertype='0'）。
SELECT
    T4.brandid AS Brand_ID,
    MAX(T4.brandname) AS Brand_Name,
    COUNT(DISTINCT T1.gdid) AS Sku_Count
FROM iscewmsdb.invcellqty T1
INNER JOIN iscewmsdb.cmcell T2
    ON T1.SHOPID = T2.SHOPID
    AND T1.CELLNO = T2.CELLNO
    AND T2.buffertype = '0'
LEFT JOIN iscemdmdb.bmgoodsowner T3
    ON T1.ownerid = T3.ownerid
    AND T1.gdid = T3.GDID
INNER JOIN iscemdmdb.bmbrand T4
    ON T3.brandid = T4.brandid
GROUP BY T4.brandid
ORDER BY T4.brandid;
