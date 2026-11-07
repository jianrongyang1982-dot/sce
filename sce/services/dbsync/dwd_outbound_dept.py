# -*- coding: utf-8 -*-
"""DWD_Outbound_Dept -- 同步服务 (由 converge.csv 自动生成)
业务单元: WMS出库
目标表: DWD_Outbound
"""

SERVICE = {
    "name": "DWD_Outbound_Dept",
    "business_unit": "领用部门 Requisition",
    "enabled": True,

    "target_table": "DWD_Outbound",

    "pre_sql": """
delete from dwd_outbound t1 where sheet_id in  (select sheetid from omexp t1 where flag=100 and t1.sheettype in (9123003) and printcount=10 );
UPDATE  omexp t1 Set printcount=0  where flag=100 and t1.sheettype in (9123003) and printcount=10 ;
update  omexp t1 set printcount=1  where t1.printcount =0  and t1.flag=100 and  t1.sheettype in (9123003) ORDER BY SHEETID LIMIT 100
""",

    "extract_sql": """
SELECT t1.ownerid as Owner_ID, t4.brandid as Brand_ID,t4.brandname as Brand_Name,t1.sheetdate as Sheet_Date,
CURRENT_TIMESTAMP as Create_Time, 
 DATE_FORMAT(STR_TO_DATE(SUBSTR(t1.LOCATENO,3,6), '%y%m%d'), '%Y-%m-%d') as Allocate_Date,t1.sheetid as Sheet_ID,t2.rowno as Seq_ID, 
  t1.sheettype as Document_Type, T1.custid AS Store_ID,t1.custname as Store_Name,
  t5.ownercateid as Category_No,t5.ownercatename as Category_Name, 
  t6.ownercateid as Group_No,t6.ownercatename as Group_Name, 
  t7.ownercateid as SubGroup_No,t7.ownercatename as SubGroup_Name, 
  t8.ownercateid as SubSubGroup_No,t8.ownercatename as SubSubGroup_Name, 
   t2.gdid as Item_No,t2.GDNAME as Item_Name,t2.skuunit as Unit,t2.Barcode,
  t2.orderqty as Order_Qty,t2.locateqty as Allocate_Qty,t2.Realqty as Delivery_Qty
,t2.sellprice as Sell_Price,t1.flag
FROM Omexp t1 inner join omexpitem t2 on t1.entid=t2.entid and t1.sheetid=t2.sheetid
inner join iscemdmdb.bmgoodsowner t3 on t2.ownerid=t3.ownerid and t2.gdid=t3.gdid
left join iscemdmdb.bmbrand t4 on t3.brandid=t4.brandid
left join iscemdmdb.bmclassowner t5 on t3.ownerid=t5.ownerid and   substr(t3.groupno,1,3)=t5.ownercateid
left join iscemdmdb.bmclassowner t6 on t3.ownerid=t6.ownerid and substr(t3.groupno,1,5)=t6.ownercateid
left join iscemdmdb.bmclassowner t7 on t3.ownerid=t7.ownerid and substr(t3.groupno,1,7)=t7.ownercateid
left join iscemdmdb.bmclassowner t8 on t3.ownerid=t8.ownerid and substr(t3.groupno,1,9)=t8.ownercateid
where t1.flag=100 and  t1.sheettype in (9123003) and t1.printcount=1
order by t1.sheetid,t2.rowno
""",

    "field_map":     {
        "Owner_ID": "Owner_ID",
        "Brand_ID": "Brand_ID",
        "Brand_Name": "Brand_Name",
        "Sheet_Date": "Sheet_Date",
        "Create_Time": "Create_Time",
        "Allocate_Date": "Allocate_Date",
        "Sheet_ID": "Sheet_ID",
        "Seq_ID": "Seq_ID",
        "Document_Type": "Document_Type",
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
        "Order_Qty": "Order_Qty",
        "Allocate_Qty": "Allocate_Qty",
        "Delivery_Qty": "Delivery_Qty",
        "Sell_Price": "Sell_Price",
        "Flag": "Flag"
    },

    "mark_sql": """
update  omexp t1 set printcount=2  where t1.printcount=1  and t1.flag=100 and  t1.sheettype in (9123003)
""",

    "post_sql": "",
}
