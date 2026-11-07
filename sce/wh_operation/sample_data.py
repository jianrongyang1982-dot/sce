"""离线样例数据：供 --dry-run 使用，不连数据库即可验证渲染与配色。

注意：效率报表样例的键名必须与各 handler 的 ALIASES 值（SQL 别名）一致，
因为归一化发生在 handler.normalize() 中。
"""
from __future__ import annotations

from datetime import date, datetime, timedelta
from typing import Any

BIZ = date(2026, 10, 28)
ORDER = BIZ - timedelta(days=1)


def _d(day: int) -> date:
    return date(2026, 10, day)


CONTAINER_RECEIVING: list[dict[str, Any]] = [
    {"Owner_ID": "W01", "Owner_Name": "MMS", "Receiving_Date": BIZ, "Container_No": "MSKU1234567",
     "Logistics_Mode": "IS", "Sheet_ID": "RCV-20261028-001", "PO_No": "PO-2026-1028-01",
     "Receiving_SNo": "RSN-0001", "Receiving_No": "RCV-20261028-001", "Receiving_Status": "0",
     "Putaway_Status": 100, "Vender_ID": "V001", "Vender_Name": "GULF TRADING LLC",
     "PO_Qty": 1200, "Receive_Qty": 1200, "Diff_Qty": 0, "Receive_Box": 100,
     "Putaway_Qty": 1200, "Not_Putaway_Qty": 0, "Not_Putaway_Box": 0,
     "Putway_Line": 48, "Not_Putway_Line": 0,
     "Max_Putaway_Date": datetime(2026, 10, 28, 16, 45, 53),
     "Min_Putaway_Date": datetime(2026, 10, 28, 9, 17, 27)},
    {"Owner_ID": "W01", "Owner_Name": "MMS", "Receiving_Date": BIZ, "Container_No": "MSKU7654321",
     "Logistics_Mode": "IS", "Sheet_ID": "RCV-20261028-002", "PO_No": "PO-2026-1028-02",
     "Receiving_SNo": "RSN-0002", "Receiving_No": "RCV-20261028-002", "Receiving_Status": "0",
     "Putaway_Status": 0, "Vender_ID": "V002", "Vender_Name": "AL NOOR IMPEX",
     "PO_Qty": 860, "Receive_Qty": 854, "Diff_Qty": -6, "Receive_Box": 72,
     "Putaway_Qty": 600, "Not_Putaway_Qty": 254, "Not_Putaway_Box": 22,
     "Putway_Line": 31, "Not_Putway_Line": 9,
     "Max_Putaway_Date": datetime(2026, 10, 27, 14, 20, 11),
     "Min_Putaway_Date": datetime(2026, 10, 26, 13, 27, 8)},
    {"Owner_ID": "W01", "Owner_Name": "MMS", "Receiving_Date": BIZ, "Container_No": "TCLU9988776",
     "Logistics_Mode": "ID", "Sheet_ID": "RCV-20261028-003", "PO_No": "PO-2026-1028-03",
     "Receiving_SNo": "RSN-0003", "Receiving_No": "RCV-20261028-003", "Receiving_Status": "0",
     "Putaway_Status": 100, "Vender_ID": "V003", "Vender_Name": "DESERT LINK FZE",
     "PO_Qty": 2400, "Receive_Qty": 2400, "Diff_Qty": 0, "Receive_Box": 200,
     "Putaway_Qty": 2400, "Not_Putaway_Qty": 0, "Not_Putaway_Box": 0,
     "Putway_Line": 96, "Not_Putway_Line": 0,
     "Max_Putaway_Date": datetime(2026, 10, 28, 11, 40, 57),
     "Min_Putaway_Date": datetime(2026, 10, 28, 11, 40, 57)},
]

STORE_RETURN: list[dict[str, Any]] = [
    {"Document_Type": "门店退货", "Receive_Date": BIZ, "Owner_ID": "W01", "Owner_Name": "MMS",
     "Store_ID": "S0012", "Store_Name": "Carrefour City Centre", "Department": "干货",
     "Store_Return_No": "RT-20261028-001", "Return_Type": "常规退货", "Store_Receive_No": "SR-0001",
     "Receive_No": "RC-0001", "Note": "", "Receive_Flag": 100, "Putaway_Flag": 100,
     "Back_Qty": 120, "Receive_Qty": 120, "Not_Receive_Qty": 0, "Putaway_Qty": 120,
     "Not_Putaway_Qty": 0, "Receive_Worker": "Ali", "Begin_Receive_Date": BIZ, "End_Receive_Date": BIZ},
    {"Document_Type": "门店退货", "Receive_Date": BIZ, "Owner_ID": "W01", "Owner_Name": "MMS",
     "Store_ID": "S0034", "Store_Name": "Lulu Hypermarket Ruwi", "Department": "冷藏",
     "Store_Return_No": "RT-20261028-002", "Return_Type": "常规退货", "Store_Receive_No": "SR-0002",
     "Receive_No": "RC-0002", "Note": "部分破损", "Receive_Flag": 100, "Putaway_Flag": 0,
     "Back_Qty": 86, "Receive_Qty": 80, "Not_Receive_Qty": 6, "Putaway_Qty": 40,
     "Not_Putaway_Qty": 40, "Receive_Worker": "Rashid", "Begin_Receive_Date": BIZ, "End_Receive_Date": BIZ},
]

PICKING: list[dict[str, Any]] = [
    {"Owner_ID": "W01", "Owner_Name": "MMS", "Store_ID": "S0012", "Store_Name": "Carrefour City Centre",
     "Total_Skus": 186, "Order_Qty": 1240, "Order_Qty_With_Shopping_Bag": 1310},
    {"Owner_ID": "W01", "Owner_Name": "MMS", "Store_ID": "S0034", "Store_Name": "Lulu Hypermarket Ruwi",
     "Total_Skus": 241, "Order_Qty": 1680, "Order_Qty_With_Shopping_Bag": 1755},
    {"Owner_ID": "W01", "Owner_Name": "MMS", "Store_ID": "S0057", "Store_Name": "Sultan Center Al Khuwair",
     "Total_Skus": 132, "Order_Qty": 0, "Order_Qty_With_Shopping_Bag": 0},
    {"Owner_ID": "W02", "Owner_Name": "DZL", "Store_ID": "D0003", "Store_Name": "DZL Store Muscat",
     "Total_Skus": 74, "Order_Qty": 410, "Order_Qty_With_Shopping_Bag": 438},
    {"Owner_ID": "W02", "Owner_Name": "DZL", "Store_ID": "D0008", "Store_Name": "DZL Store Sohar",
     "Total_Skus": 61, "Order_Qty": 336, "Order_Qty_With_Shopping_Bag": 351},
]

NO_PICK_LOC: list[dict[str, Any]] = [
    {"Owner_ID": "W01", "Owner_Name": "MMS", "Area_No": "A", "AisleNo": "A01", "Location": "A01-02-03",
     "Item_No": "GD100234", "Item_Name": "Almarai Milk 1L", "Barcode": "6281003123456",
     "Packing_Qty": 12, "Inventory_Qty": 480, "Avaiable_Qty": 480},
    {"Owner_ID": "W01", "Owner_Name": "MMS", "Area_No": "A", "AisleNo": "A01", "Location": "A01-04-01",
     "Item_No": "GD100987", "Item_Name": "Nescafe Gold 200g", "Barcode": "6281003998877",
     "Packing_Qty": 6, "Inventory_Qty": 216, "Avaiable_Qty": 0},
    {"Owner_ID": "W01", "Owner_Name": "MMS", "Area_No": "C", "AisleNo": "C02", "Location": "C02-06-02",
     "Item_No": "GD102110", "Item_Name": "Pampers M 68pcs", "Barcode": "6281003221100",
     "Packing_Qty": 4, "Inventory_Qty": 96, "Avaiable_Qty": 0},
]

PO_NO_PICK_LOC: list[dict[str, Any]] = [
    {"PO_No": "PO-2026-1028-11", "PO_Date": BIZ, "Owner_ID": "W01", "Owner_Name": "MMS",
     "Vender_ID": "V011", "Vender_Name": "GULF TRADING LLC", "Container_No": "MSKU2233445",
     "Category_No": "201", "Category_Name": "食品", "Group_No": "20101", "Group_Name": "乳品",
     "Sub_Group_No": "2010101", "Sub_Group_Name": "常温奶", "Item_No": "GD105511",
     "Item_Name": "Al Rawabi Milk 1L", "Barcode": "6281003551100", "Unit": "CTN",
     "Packing_Qty": 12, "PO_Qty": 600},
    {"PO_No": "PO-2026-1028-12", "PO_Date": BIZ, "Owner_ID": "W01", "Owner_Name": "MMS",
     "Vender_ID": "V012", "Vender_Name": "Sahara Foods", "Container_No": "OOLU6677889",
     "Category_No": "202", "Category_Name": "日化", "Group_No": "20203", "Group_Name": "洗护",
     "Sub_Group_No": "2020302", "Sub_Group_Name": "洗衣液", "Item_No": "GD106622",
     "Item_Name": "Persil 3kg", "Barcode": "6281003662200", "Unit": "CTN",
     "Packing_Qty": 8, "PO_Qty": 320},
]

INV_NOT_IN_PICK_LOC: list[dict[str, Any]] = [
    {"Location": "A01-02-03", "Owner_ID": "W01", "Owner_Name": "MMS", "Inv_Item_No": "GD100234",
     "InvItem_Name": "Almarai Milk 1L", "Pick_Item_No": "GD100235", "Pick_Item_Name": "Almarai Milk 500ml"},
    {"Location": "B03-01-05", "Owner_ID": "W01", "Owner_Name": "MMS", "Inv_Item_No": "GD101455",
     "InvItem_Name": "Lipton Tea 100s", "Pick_Item_No": "GD101456", "Pick_Item_Name": "Lipton Tea 50s"},
]

_EFF_DAYS = [_d(24), _d(25), _d(26), _d(27), _d(28)]


def _eff_rows(prefix: str, date_alias: str, seed: list[tuple[int, int, int, float]]) -> list[dict[str, Any]]:
    rows: list[dict[str, Any]] = []
    for day, (ops, line, qty, hours) in zip(_EFF_DAYS, seed):
        minutes = round(hours * 60)
        rows.append({
            "Brand": "MMS",
            date_alias: day,
            "Operator_Count": ops,
            f"{prefix}_Line": line,
            f"{prefix}_Qty": qty,
            "Work_Minutes": minutes,
            "Work_Hours": hours,
            "Avg_Rows_Per_Minute": round(line / minutes, 2) if minutes else None,
            "Avg_Pcs_Per_Minute": round(qty / minutes, 2) if minutes else None,
            "Avg_Rows_Per_Hour": round(line / hours, 2) if hours else None,
            "Avg_Pcs_Per_Hour": round(qty / hours, 2) if hours else None,
        })
    # 最后一天制造 0 工时异常，验证条件格式
    rows[-1]["Work_Minutes"] = 0
    rows[-1]["Work_Hours"] = 0.0
    rows[-1]["Avg_Rows_Per_Minute"] = None
    rows[-1]["Avg_Pcs_Per_Minute"] = None
    rows[-1]["Avg_Rows_Per_Hour"] = None
    rows[-1]["Avg_Pcs_Per_Hour"] = None
    return rows


SAMPLE: dict[str, list[dict[str, Any]]] = {
    "container_receiving": CONTAINER_RECEIVING,
    "store_return": STORE_RETURN,
    "picking_data": PICKING,
    "no_picking_location": NO_PICK_LOC,
    "po_no_picking_location": PO_NO_PICK_LOC,
    "inv_item_not_in_pick_loc": INV_NOT_IN_PICK_LOC,
    "receive_efficiency": _eff_rows("Receive", "Receive_Date",
                                    [(6, 148, 9260, 7.02), (5, 122, 7840, 5.93),
                                     (8, 964, 312251, 4.15), (7, 205, 12880, 8.47),
                                     (1, 1, 17350, 0.0)]),
    "putaway_efficiency": _eff_rows("Putaway", "Putaway_Date",
                                    [(4, 96, 5240, 5.11), (4, 88, 4720, 4.86),
                                     (6, 312, 312795, 8.23), (5, 140, 8360, 7.02),
                                     (5, 152, 9100, 7.61)]),
    "pick_efficiency": _eff_rows("Pick", "Pick_Date",
                                 [(9, 1420, 18640, 7.35), (8, 1310, 17220, 6.88),
                                  (10, 1680, 21540, 8.12), (9, 1505, 19880, 7.64),
                                  (8, 1362, 17960, 7.05)]),
    "replenishment_efficiency": _eff_rows("Pick", "Pick_Date",
                                          [(3, 210, 3120, 3.92), (3, 188, 2860, 3.55),
                                           (4, 244, 3640, 4.38), (3, 196, 2940, 3.71),
                                           (3, 205, 3080, 3.84)]),
}
