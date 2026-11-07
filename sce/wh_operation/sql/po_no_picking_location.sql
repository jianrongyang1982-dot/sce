SELECT t1.sheetid AS PO_No, t1.sheetdate AS PO_Date, t1.ownerid AS Owner_ID, t1.ownername AS Owner_Name,
       t1.venderid AS Vender_ID, t1.vendername AS Vender_Name,
       t1.containerno AS Container_No, t5.cateid AS Category_No, t5.catename AS Category_Name,
       t6.cateid AS Group_No, t6.catename AS Group_Name,
       t7.cateid AS Sub_Group_No, t7.catename AS Sub_Group_Name,
       t2.gdid AS Item_No, t2.gdname AS Item_Name,
       t2.barcode AS Barcode, t2.skuunit AS Unit, t2.packingqty AS Packing_Qty, t2.qty AS PO_Qty
FROM imimport t1
INNER JOIN imimportitem t2
    ON t1.entid = t2.entid AND t1.shopid = t2.shopid AND t1.sheetid = t2.sheetid
INNER JOIN iscemdmdb.bmgoodsowner t4
    ON t2.entid = t4.entid AND t2.ownerid = t4.ownerid AND t2.gdid = t4.gdid
LEFT JOIN iscemdmdb.bmclassowner t5
    ON t4.OWNERID = t5.ownerid AND SUBSTR(t4.groupno,1,3) = t5.ownercateid
LEFT JOIN iscemdmdb.bmclassowner t6
    ON t4.OWNERID = t6.ownerid AND SUBSTR(t4.groupno,1,5) = t6.ownercateid
LEFT JOIN iscemdmdb.bmclassowner t7
    ON t4.OWNERID = t7.ownerid AND SUBSTR(t4.groupno,1,7) = t7.ownercateid
WHERE t1.importtype = 'IS'
  AND NOT EXISTS (
      SELECT 1 FROM cmcellgoods t3
      WHERE t2.entid = t3.entid AND t2.ownerid = t3.OWNERID AND t2.gdid = t3.gdid
  )
  AND t1.flag = 0
ORDER BY t1.ownerid, t1.sheetid
