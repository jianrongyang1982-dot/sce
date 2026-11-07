# -*- coding: utf-8 -*-
"""DWD_Discrepancy_Outbound -- 同步服务 (由 converge.csv 自动生成)
业务单元: 差异
目标表: dwd_discrepancy
"""

SERVICE = {
    "name": "DWD_Discrepancy_Outbound",
    "business_unit": "配送差异  Delivery Variance Over",
    "enabled": True,

    "target_table": "dwd_discrepancy",

    "pre_sql": """
update  omexp t1 set printcount=1  where   t1.sheettype in (9123005) and t1.printcount=0  ORDER BY SHEETID LIMIT 5000
""",

    "extract_sql": """
SELECT substr(t1.note,1,16) as Delivery_No,2 as Ration_Dif,
t1.sheetid as Sheet_ID,t2.rowno as Seq_ID, 
t1.sourceno as Refsheet_ID,t1.sheetdate as Sheet_Date, 
CURRENT_TIMESTAMP as Create_Time,t1.ownerid as Owner_ID, 
t4.brandid as Brand_ID,t4.brandname as Brand_Name,
 T1.custid AS Store_ID,t1.custname as Store_Name,
  t5.ownercateid as Category_No,t5.ownercatename as Category_Name, 
  t6.ownercateid as Group_No,t6.ownercatename as Group_Name, 
  t7.ownercateid as SubGroup_No,t7.ownercatename as SubGroup_Name, 
  t8.ownercateid as SubSubGroup_No,t8.ownercatename as SubSubGroup_Name, 
   t2.gdid as Item_No,t2.GDNAME as Item_Name,t2.skuunit as Unit,t2.Barcode,
  t2.orderqty as Order_Qty
FROM omexp t1 inner join omexpitem t2 on t1.entid=t2.entid and t1.sheetid=t2.sheetid
inner join iscemdmdb.bmgoodsowner t3 on t2.ownerid=t3.ownerid and t2.gdid=t3.gdid
left join iscemdmdb.bmbrand t4 on t3.brandid=t4.brandid
left join iscemdmdb.bmclassowner t5 on t3.ownerid=t5.ownerid and   substr(t3.groupno,1,3)=t5.ownercateid
left join iscemdmdb.bmclassowner t6 on t3.ownerid=t6.ownerid and substr(t3.groupno,1,5)=t6.ownercateid
left join iscemdmdb.bmclassowner t7 on t3.ownerid=t7.ownerid and substr(t3.groupno,1,7)=t7.ownercateid
left join iscemdmdb.bmclassowner t8 on t3.ownerid=t8.ownerid and substr(t3.groupno,1,9)=t8.ownercateid
where    t1.sheettype in (9123005)  and printcount=1
order by t1.sheetid,t2.rowno
""",

    "field_map":     {
        "Delivery_No": "Delivery_No",
        "Ration_Dif": "Ration_Dif",
        "Sheet_ID": "Sheet_ID",
        "Seq_ID": "Seq_ID",
        "Refsheet_ID": "Refsheet_ID",
        "Sheet_Date": "Sheet_Date",
        "Create_Time": "Create_Time",
        "Owner_ID": "Owner_ID",
        "Brand_ID": "Brand_ID",
        "Brand_Name": "Brand_Name",
        "Store_ID": "Store_ID",
        "Store_Name": "Store_Name",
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
        "Order_Qty": "Order_Qty"
    },

    "mark_sql": """
update  omexp t1 set printcount=2  where   t1.sheettype in (9123005) and t1.printcount=1
""",

    "post_sql": "",
}
