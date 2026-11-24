-- ============================================================
-- Sheet: 12 配送差异率 Delivery Discrepancy Rate
-- 数据源: iscewmsdb.omdeliver / omdeliveritem（配送）
--         iscewmsdb.umuntread / umuntreaditem（短发差异单 sheettype=9112004）
--         iscewmsdb.omexp / omexpitem（超发差异单 sheettype=9123005）
--         iscemdmdb.bmgoodsowner + iscemdmdb.bmbrand（品牌）
-- 维度: 品牌 × 月份（源数据按 Brand_ID + '%Y-%m' 分组；页面按「品牌为行、月份为列」排布，取近 12 个自然月）
-- 指标（均为千分比，×1000）:
--   QTY_RATE  配送数量差异率 = Σ差异数量 ÷ Σ配送数量 × 1000
--   sku_rate  SKU 差异率     = Σ差异行数 ÷ Σ明细行数 × 1000
-- 同时返回四个原始量（Diff_Qty / Del_Qty / Dif_Rows / All_Rows），
--   供页面按「整体重算」口径计算合计行与合计列（不是各月/各品牌简单平均）
-- 差异关联: 差异单 note 去掉「差异单」前缀后 = 配送单 sheetid，
--           再按 货主 + GDID 关联，取该配送单在该 GDID 上的差异数量
-- 排除: GDID 797733（双方约定的不计差异商品）
-- 时间范围: SQL 返回全历史（源系统最早单据 2025-09 起）；
--           页面只展示近 12 个自然月，早于窗口的月份不列出
-- ============================================================

-- @query:delivery_diff_rate
-- 配送差异率（品牌 × 月份，数量口径 + 行口径，均为千分比）
SELECT
    Brand_ID,
    MAX(Brand_Name) AS Brand_Name,
    DATE_FORMAT(t1.SHEETDATE, '%Y-%m') AS Month,
    ROUND(SUM(Diffence_Qty) / SUM(Delivery_Qty), 5) * 1000 AS QTY_RATE,
    ROUND(SUM(dif_count) / COUNT(gdid), 5) * 1000 AS sku_rate,
    SUM(Diffence_Qty) AS Diff_Qty,
    SUM(Delivery_Qty) AS Del_Qty,
    SUM(dif_count)    AS Dif_Rows,
    COUNT(gdid)       AS All_Rows
FROM (
    SELECT
        T1.SHEETDATE,
        T1.Owner_Id,
        T1.OWNER_Name,
        T1.sheetid,
        T1.gdid,
        T4.brandid   AS Brand_ID,
        T4.brandName AS Brand_Name,
        T1.articleqty AS Delivery_Qty,
        NVL(Diffence_Qty, 0) AS Diffence_Qty,
        CASE WHEN NVL(Diffence_Qty, 0) <> 0 THEN 1 ELSE 0 END AS Dif_count
    FROM (
        -- 配送明细：按 单据 × 货主 × 客户 × 商品 汇总配送数量
        SELECT
            T1.SHEETDATE,
            T1.OWNERID AS Owner_Id,
            MAX(T1.OWNERNAME) AS OWNER_Name,
            T1.sheetid,
            T2.gdid,
            SUM(T2.articleqty) AS articleqty
        FROM omdeliver T1
        INNER JOIN omdeliveritem T2
            ON T1.entid = T2.entid
            AND T1.SHOPID = T2.SHOPID
            AND T1.SHEETID = T2.sheetid
        WHERE 1 = 1
        GROUP BY T1.SHEETDATE, T1.sheetid, T1.OWNERID, T1.custid, T2.gdid
    ) T1
    LEFT JOIN (
        -- 差异数量：短发(1) + 超发(2) 两个来源按 客户 × 货主 × 商品 汇总
        SELECT
            T1.Delivery_No,
            T1.Ration_Dif,
            T1.ownerid AS OwnerId,
            MAX(T1.ownername) AS OwnerName,
            T1.GDID,
            SUM(T1.orderqty) AS Diffence_Qty
        FROM (
            SELECT
                REPLACE(T1.note, '差异单', '') AS Delivery_No,
                1 AS Ration_Dif,
                T1.sheetid,
                sourceno AS refsheetid,
                T1.flag,
                T1.SHEETDATE,
                T1.editdate,
                T1.ownerid,
                T1.ownername,
                T1.custid,
                T1.custname,
                T2.GDID,
                T2.GDNAME,
                T2.skuunit,
                T2.barcode,
                T2.qty AS orderqty
            FROM umuntread T1
            INNER JOIN umuntreaditem T2                 ON T1.entid = T2.entid   AND T1.sheetid = T2.sheetid
            inner join iscemdmdb.bmgoodsowner t3 on t2.ownerid=t3.ownerid and t2.gdid=t3.gdid
            left join iscemdmdb.bmclassowner t5 on t3.ownerid=t5.ownerid and   substr(t3.groupno,1,3)=t5.ownercateid
            WHERE  T1.sheettype = '9112004'
                AND T1.flag <> 99
               AND   T5.ownercateid NOT IN ('201', '202', '103', '118', '120', '507')
            UNION ALL
            SELECT
                REPLACE(T1.note, '差异单', '') AS Delivery_No,
                2 AS Ration_Dif,
                importno AS refsheetid,
                T1.sheetid,
                T1.flag,
                T1.SHEETDATE,
                T1.editdate,
                T1.ownerid,
                T1.ownername,
                T1.custid,
                T1.custname,
                T2.GDID,
                T2.GDNAME,
                T2.skuunit,
                T2.barcode,
                T2.orderqty AS orderqty
            FROM omexp T1
            INNER JOIN omexpitem T2      ON T1.entid = T2.entid    AND T1.sheetid = T2.sheetid
            inner join iscemdmdb.bmgoodsowner t3 on t2.ownerid=t3.ownerid and t2.gdid=t3.gdid
            left join iscemdmdb.bmclassowner t5 on t3.ownerid=t5.ownerid and   substr(t3.groupno,1,3)=t5.ownercateid
            WHERE  T1.sheettype = '9123005'   AND   T5.ownercateid NOT IN ('201', '202', '103', '118', '120', '507')

        ) T1
        WHERE 1 = 1


        GROUP BY T1.CUSTID, T1.ownerid, T1.GDID, T1.Ration_Dif
    ) T2
        ON T1.sheetid = T2.Delivery_No
        AND T1.Owner_Id = T2.OwnerId
        AND T1.gdid = T2.gdid
    LEFT JOIN iscemdmdb.bmgoodsowner T3
        ON T1.Owner_Id = T3.ownerid
        AND T1.gdid = T3.GDID
    INNER JOIN iscemdmdb.bmbrand T4
        ON T3.brandid = T4.brandid
) T1
GROUP BY Brand_ID, DATE_FORMAT(T1.SHEETDATE, '%Y-%m')
ORDER BY Brand_ID, DATE_FORMAT(T1.SHEETDATE, '%Y-%m')