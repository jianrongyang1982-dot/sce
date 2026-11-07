SELECT DISTINCT
       t1.cellno AS Location,
       t1.ownerid AS Owner_ID,
       t1.ownername AS Owner_Name,
       t1.gdid AS Inv_Item_No,
       t1.gdname AS InvItem_Name,
       t2.gdid AS Pick_Item_No,
       t2.gdname AS Pick_Item_Name
FROM invcellqty t1
INNER JOIN cmcellgoods t2
    ON t1.shopid = t2.shopid AND t1.cellno = t2.cellno AND t1.gdid <> t2.gdid
INNER JOIN cmcell t3
    ON t1.shopid = t3.shopid AND t1.cellno = t3.cellno
   AND t3.buffertype = '0' AND t3.cellhabitude = '1'
WHERE t1.ownerid = 'W01'
ORDER BY t1.ownerid, t1.cellno
