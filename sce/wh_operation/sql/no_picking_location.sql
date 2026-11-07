SELECT Owner_ID, Owner_Name, Area_No, AisleNo, Location,
       GDID AS Item_No, Item_Name, Barcode, Packing_Qty, Inventory_Qty, Avaiable_Qty
FROM (
    SELECT OWNERID AS Owner_ID, OWNERNAME AS Owner_Name,
           AREANO AS Area_No, STOCKNO AS AisleNo, CELLNO AS Location,
           GDID, GDNAME AS Item_Name, BARCODE AS Barcode,
           PACKINGQTY AS Packing_Qty, QTY AS Inventory_Qty, Avaiable_Qty
    FROM (
        SELECT T1.SHOPID, T1.OWNERID, MAX(T1.OWNERNAME) AS OWNERNAME,
               SUBSTR(t1.cellno,1,1) AS areano, SUBSTR(t1.cellno,1,3) AS stockno,
               T1.CELLNO, T1.GDID, T1.PACKINGQTY,
               MAX(T1.gdname) AS gdname, MAX(t1.barcode) AS barcode,
               SUM(t1.qty) AS qty, SUM(t1.qty - T1.outstockqty) AS avaiable_qty
        FROM invcellqty t1
        INNER JOIN cmcell t2
            ON t1.entid = t2.entid AND t1.shopid = t2.shopid AND t1.cellno = t2.cellno
           AND T2.buffertype = '0' AND T2.cellhabitude = '1'
        WHERE NOT EXISTS (
            SELECT 1 FROM cmcellgoods t3
            WHERE t1.entid = t3.entid AND t1.shopid = t3.shopid AND t1.gdid = t3.gdid
        )
        GROUP BY T1.SHOPID, T1.CELLNO, T1.GDID, T1.PACKINGQTY,
                 SUBSTR(t1.cellno,1,1), SUBSTR(t1.cellno,1,3)
    ) t1
) t2
ORDER BY Owner_ID, Location
