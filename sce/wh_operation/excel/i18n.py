"""列名中英对照。

约定：`Column.header` 存中文，英文由这里的 `en_of(key)` 提供；
效率报表的 `EColumn.header` 存英文，中文由 `cn_of(key)` 提供。
两边最终都走 `styles.bilingual(cn, en)`，由全局 LANG 决定上下顺序。

未登记的词条按 key 机械转换（下划线转空格、首字母大写），
因此新增列即使忘了登记也不会出现空白表头，但可读性会差一些。
"""
from __future__ import annotations

# 日报 6 张 Sheet 的列（key → 英文）
EN_BY_KEY: dict[str, str] = {
    # 通用
    "Owner_ID": "Owner ID",
    "Owner_Name": "Owner Name",
    "PO_No": "PO No",
    "PO_Date": "PO Date",
    "PO_Qty": "PO Qty",
    "Item_No": "Item No",
    "Item_Name": "Item Name",
    "Barcode": "Barcode",
    "Unit": "Unit",
    "Packing_Qty": "Packing Qty",
    "Container_No": "Container No",
    "Location": "Location",
    "Remarks": "Remarks",
    # 集装箱收货
    "Receiving_Date": "Receiving Date",
    "Logistics_Mode": "Logistics Mode",
    "Sheet_ID": "Sheet ID",
    "Receiving_SNo": "Receiving Summary No",
    "Receiving_No": "Receiving No",
    "Receiving_Status": "Receiving Status",
    "Putaway_Status": "Putaway Status",
    "Vender_ID": "Vendor ID",
    "Vender_Name": "Vendor Name",
    "Receive_Qty": "Receive Qty",
    "Diff_Qty": "Diff Qty",
    "Receive_Box": "Receive Box",
    "Putaway_Qty": "Putaway Qty",
    "Not_Putaway_Qty": "Not Putaway Qty",
    "Not_Putaway_Box": "Not Putaway Box",
    "Putway_Line": "Putaway Lines",
    "Not_Putway_Line": "Not Putaway Lines",
    "Max_Putaway_Date": "Max Putaway Date",
    "Min_Putaway_Date": "Min Putaway Date",
    # 门店退货验收
    "Document_Type": "Document Type",
    "Receive_Date": "Receive Date",
    "Store_ID": "Store Code",
    "Store_Name": "Store Name",
    "Department": "Department",
    "Store_Return_No": "Store Return No",
    "Return_Type": "Return Type",
    "Store_Receive_No": "Store Receive No",
    "Receive_No": "Receive No",
    "Note": "Note",
    "Receive_Flag": "Receive Flag",
    "Putaway_Flag": "Putaway Flag",
    "Back_Qty": "Return Qty",
    "Not_Receive_Qty": "Not Receive Qty",
    "Receive_Worker": "Receive Worker",
    "Begin_Receive_Date": "Begin Receive Time",
    "End_Receive_Date": "End Receive Time",
    # 每日拣货数据
    "No.": "No.",
    "Feedback_Time": "Feedback Time",
    "Total_Skus": "Total SKUs",
    "Order_Qty": "Order Qty (Items)",
    "Order_Qty_With_Shopping_Bag": "Order Qty With Shopping Bag",
    # 有库存无拣货位
    "Area_No": "Area No",
    "AisleNo": "Aisle No",
    "Inventory_Qty": "Inventory Qty",
    "Avaiable_Qty": "Available Qty",
    # 有订单无拣货位
    "Category_No": "Category No",
    "Category_Name": "Category Name",
    "Group_No": "Group No",
    "Group_Name": "Group Name",
    "Sub_Group_No": "Sub Group No",
    "Sub_Group_Name": "Sub Group Name",
    # 库存商品不在拣货位
    "Inv_Item_No": "Stock Item No",
    "InvItem_Name": "Stock Item Name",
    "Pick_Item_No": "Pick Item No",
    "Pick_Item_Name": "Pick Item Name",
    # 配送数据（效率报表第 8 页）
    "Dispatch_No": "Dispatch No",
    "Car_No": "Car No",
    "Car_Name": "Car Name",
    "Driver_No": "Driver No",
    "Driver_Name": "Driver Name",
    "Plan_Date": "Plan Date",
    "Dispatch_Status": "Status",
    "Box_Count": "Box Count",
}

# 效率报表的列（key → 中文），header 本身已是英文
CN_BY_KEY: dict[str, str] = {
    "brand": "品牌",
    "date": "日期",
    "operator_count": "作业人数",
    "line": "行数",
    "qty": "件数",
    "minutes": "工时（分钟）",
    "hours": "工时（小时）",
    "avg_rows_per_minute": "每分钟行数",
    "avg_pcs_per_minute": "每分钟件数",
    "avg_rows_per_hour": "每小时行数",
    "avg_pcs_per_hour": "每小时件数",
}


def _humanize(key: str) -> str:
    return key.replace("_", " ").strip()


def en_of(key: str) -> str:
    return EN_BY_KEY.get(key) or _humanize(key)


def cn_of(key: str) -> str:
    return CN_BY_KEY.get(key, "")
