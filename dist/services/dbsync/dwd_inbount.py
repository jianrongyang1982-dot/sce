# -*- coding: utf-8 -*-
"""DWD_Inbount -- 同步服务 (由 converge.csv 自动生成)
业务单元: 入库
目标表: DWD_Inbount
"""

SERVICE = {
    "name": "DWD_Inbount",
    "business_unit": "集装箱到货 Container",
    "enabled": True,

    "target_table": "DWD_Inbount",

    "pre_sql": """
update  imimport t1 set printcount=1  where (t1.printcount =0 or t1.printcount is null)  and  t1.sheettype in (9101000,9101001) and (entid,sheetid)
in (select entid,importsumno from imchecksum where flag<>99)
 ORDER BY SHEETID LIMIT 1000;
""",

    "extract_sql": """
SELECT  DATE_FORMAT(STR_TO_DATE(SUBSTR(t9.sheetid,3,6), '%y%m%d'), '%Y-%m-%d') as Sheet_Date,
CURRENT_TIMESTAMP as Create_Time,t1.containerno as Container_No, t1.ownerid as Owner_ID, t4.brandid as Brand_ID,t4.brandname as Brand_Name,
  t1.venderid as Supplier_No,t1.vendername as Supplier_Name, t1.sheettype as Sheet_Type, t1.sheetid as Sheet_ID, t2.rowno as Seq_ID, 
  t5.ownercateid as Category_No,t5.ownercatename as Category_Name, 
  t6.ownercateid as Group_No,t6.ownercatename as Group_Name, 
  t7.ownercateid as SubGroup_No,t7.ownercatename as SubGroup_Name, 
  t8.ownercateid as SubSubGroup_No,t8.ownercatename as SubSubGroup_Name, 
   t2.gdid as Item_No,t2.GDNAME as Item_Name,t2.skuunit as Unit,t2.Barcode,
 t2.PACKINGQTY as Packing_Qty, t2.orderqty as Order_Qty
FROM imimport t1 inner join imimportitem t2 on t1.entid=t2.entid and t1.sheetid=t2.sheetid
inner join iscemdmdb.bmgoodsowner t3 on t2.ownerid=t3.ownerid and t2.gdid=t3.gdid
left join iscemdmdb.bmbrand t4 on t3.brandid=t4.brandid
left join iscemdmdb.bmclassowner t5 on t3.ownerid=t5.ownerid and   substr(t3.groupno,1,3)=t5.ownercateid
left join iscemdmdb.bmclassowner t6 on t3.ownerid=t6.ownerid and substr(t3.groupno,1,5)=t6.ownercateid
left join iscemdmdb.bmclassowner t7 on t3.ownerid=t7.ownerid and substr(t3.groupno,1,7)=t7.ownercateid
left join iscemdmdb.bmclassowner t8 on t3.ownerid=t8.ownerid and substr(t3.groupno,1,9)=t8.ownercateid
inner join imchecksum t9 on t1.entid=t9.entid and t1.sheetid=t9.importsumno and t9.flag<>99
where    t1.sheettype in (9101000,9101001) and t1.printcount=1
order by t1.sheetid,t2.rowno
""",

    "field_map":     {
        "Sheet_Date": "Sheet_Date",
        "Create_Time": "Create_Time",
        "Container_No": "Container_No",
        "Owner_ID": "Owner_ID",
        "Brand_ID": "Brand_ID",
        "Brand_Name": "Brand_Name",
        "Supplier_No": "Supplier_No",
        "Supplier_Name": "Supplier_Name",
        "Sheet_Type": "Sheet_Type",
        "Sheet_ID": "Sheet_ID",
        "Seq_ID": "Seq_ID",
        "Category_No": "Category_No",
        "Category_Name": "Category_Name",
        "Group_No": "Group_No",
        "Group_Name": "Group_Name",
        "SubGroup_No": "SubGroup_No",
        "SubGroup_Name": "SubGroup_Name",
        "SubSubGroup_No": "SubSubGroup_No",
        "SubSubGroup_Name": "SubSubGroup_Name",
        "Item_No": "Item_No",
        "Item_Name": "Item_Name",
        "Unit": "Unit",
        "Barcode": "Barcode",
        "Packing_Qty": "Packing_Qty",
        "Order_Qty": "Order_Qty"
    },

    "mark_sql": """
update  imimport t1 set printcount=2,t1.prtmemo=CURRENT_TIMESTAMP where t1.printcount=1  and  t1.sheettype in (9101000,9101001);
""",

    "post_sql": "",
}
