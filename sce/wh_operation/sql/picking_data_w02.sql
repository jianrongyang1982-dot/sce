-- W02（DZL）专用：按门店 × 品类（ownercateid 前三码）拆分。
-- 用途：Daily Picking 页 W02 区块，把 Group_No 透视成
--       SHOES(200) / ACCESSORIES-GWP(201) / SHOPPING BAGS(202) 三列。
-- 其余货主（W01/W03）仍走 picking_data.sql 的按门店聚合口径，互不影响。
SELECT
    t1.ownerid AS Owner_ID,
    MAX(t1.OWNERNAME) AS Owner_Name,
    t1.custid AS Store_ID,
    MAX(t1.custname) AS Store_Name,
    t5.ownercateid AS Group_No,
    MAX(t5.ownercatename) AS Group_Name,
    COUNT(t2.GDID) AS Total_Skus,
    SUM(t2.orderqty) AS Order_Qty_With_Shopping_Bag,
    SUM(CASE WHEN t5.ownercateid IN ('201','202','103','118','120','507') THEN 0 ELSE t2.orderqty END) AS Order_Qty
FROM Omexp t1
INNER JOIN omexpitem t2
    ON t1.entid = t2.entid AND t1.sheetid = t2.sheetid
INNER JOIN iscemdmdb.bmgoodsowner t3
    ON t2.ownerid = t3.ownerid AND t2.gdid = t3.gdid
LEFT JOIN iscemdmdb.bmbrand t4
    ON t3.brandid = t4.brandid
LEFT JOIN iscemdmdb.bmclassowner t5
    ON t3.ownerid = t5.ownerid AND SUBSTR(t3.groupno,1,3) = t5.ownercateid
LEFT JOIN iscemdmdb.bmclassowner t6
    ON t3.ownerid = t6.ownerid AND SUBSTR(t3.groupno,1,5) = t6.ownercateid
LEFT JOIN iscemdmdb.bmclassowner t7
    ON t3.ownerid = t7.ownerid AND SUBSTR(t3.groupno,1,7) = t7.ownercateid
LEFT JOIN iscemdmdb.bmclassowner t8
    ON t3.ownerid = t8.ownerid AND SUBSTR(t3.groupno,1,9) = t8.ownercateid
WHERE t1.sheettype IN (9123000)
    AND DATE_FORMAT(STR_TO_DATE(SUBSTR(t1.LOCATENO,3,6),'%y%m%d'),'%Y-%m-%d') = :pickDate
    AND t1.importtype = 'IS'
GROUP BY t1.ownerid, t1.custid, t5.ownercateid
ORDER BY t1.ownerid, t1.custid, t5.ownercateid
