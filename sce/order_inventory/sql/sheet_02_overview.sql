-- ============================================================
-- Sheet: 汇总总览 Overview
-- 说明: 退货本月汇总数据（5 项指标）
-- ============================================================

-- @query:store_return
-- 本月退货门店数 MTD Return Stores (Document_Type = 9112000)
SELECT COUNT(DISTINCT Store_ID) AS store_return_cnt
FROM iscewmsdb.dwd_return
WHERE Document_Type = 9112000
  AND Sheet_Date >= {{THIS_MONTH_START}}
  AND Sheet_Date <= {{THIS_MONTH_END}};

-- @query:wholesale_return
-- 本月退货批发客户数 MTD Return Wholesale Cust (Document_Type = 9112001)
SELECT COUNT(DISTINCT Store_ID) AS wholesale_return_cnt
FROM iscewmsdb.dwd_return
WHERE Document_Type = 9112001
  AND Sheet_Date >= {{THIS_MONTH_START}}
  AND Sheet_Date <= {{THIS_MONTH_END}};

-- @query:dept_return
-- 本月领回部门数 MTD Return Depts (Document_Type = 9112003)
SELECT COUNT(DISTINCT Store_ID) AS dept_return_cnt
FROM iscewmsdb.dwd_return
WHERE Document_Type = 9112003
  AND Sheet_Date >= {{THIS_MONTH_START}}
  AND Sheet_Date <= {{THIS_MONTH_END}};

-- @query:return_orders
-- 本月退货订单 MTD Return Orders (无单据类型过滤)
SELECT COUNT(DISTINCT Sheet_ID) AS return_order_cnt
FROM iscewmsdb.dwd_return
WHERE Sheet_Date >= {{THIS_MONTH_START}}
  AND Sheet_Date <= {{THIS_MONTH_END}};

-- @query:return_qty
-- 本月退货数量 MTD Return Qty (无单据类型过滤)
SELECT SUM(Order_Qty) AS return_qty
FROM iscewmsdb.dwd_return
WHERE Sheet_Date >= {{THIS_MONTH_START}}
  AND Sheet_Date <= {{THIS_MONTH_END}};
