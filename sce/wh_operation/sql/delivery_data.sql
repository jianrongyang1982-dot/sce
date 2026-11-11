-- 配送数据 Delivery Data
-- 一行 = 一张派车单(omdispatch) × 一个车牌；箱数 = 该派车单下装载 LPN 明细(omloadlpnitem.lpnname) 条数
-- 期间由 :startDate / :endDate 控制（含边界，按计划日期 plandate 归集）
-- 状态: flag = 0 -> dispatched（已派车）; flag = 100 -> loaded（已装车）
-- 说明: 门店/车型/司机按派车单唯一，取 MAX() 仅为满足 ONLY_FULL_GROUP_BY；
--       ORDER BY 用 SELECT 别名（Plan_Date / Car_No），避免引用未聚合列报错。
SELECT t1.sheetid AS Dispatch_No,
       t1.carno AS Car_No,
       MAX(t1.carname) AS Car_Name,
       MAX(t1.driverno) AS Driver_No,
       MAX(t1.drivername) AS Driver_Name,
       MAX(t1.blancearea) AS Store_Name,
       MAX(t1.plandate) AS Plan_Date,
       CASE WHEN MAX(t1.flag) = 0 THEN 'dispatched' ELSE 'loaded' END AS Dispatch_Status,
       COUNT(t3.lpnname) AS Box_Count
FROM omdispatch t1
LEFT JOIN omloadlpn t2
       ON t1.sheetid = t2.refsheetid
LEFT JOIN omloadlpnitem t3
       ON t2.sheetid = t3.sheetid
WHERE 1 = 1
  AND t1.flag IN (0, 100)
  AND date(t1.plandate) >= :startDate
  AND date(t1.plandate) <= :endDate
GROUP BY t1.sheetid, t1.carno
ORDER BY Plan_Date, Car_No
