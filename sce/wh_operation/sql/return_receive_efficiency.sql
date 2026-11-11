-- 退货收货效率 Return Receive Efficiency
-- 数据源: umchecksumitem / umchecksum（**退货**验收单，sheettype 9112000/9112001/9112003）
-- 与 receive_efficiency.sql 的区别: 那边是入库验收 imchecksum，这边是退货验收 umchecksum
-- 口径: 一行 = 一个货主(Brand) × 一个验收日期；
--       work_minutes / work_hours = 该作业员在该单上的 首末验收时间跨度，按 (operator, 日, 单据, str1) 分组后求和
--       速率 = 总量 ÷ 总工时（不是各单据速率的平均）
SELECT CASE
         WHEN ownerid = 'W01' THEN 'MMS'
         WHEN ownerid = 'W02' THEN 'DZL'
         WHEN ownerid = 'W03' THEN 'XB'
         WHEN ownerid = 'W04' THEN 'Seria'
         WHEN ownerid = 'W90' THEN 'Hooga'
       END AS Brand,
       sheetdate AS Receive_Date,
       COUNT(DISTINCT operator) AS Operator_Count,
       SUM(CNT) AS Receive_Line,
       SUM(CNT1) AS Receive_Qty,
       SUM(work_minutes) AS Work_Minutes,
       SUM(work_hours) AS Work_Hours,
       ROUND(SUM(CNT) / NULLIF(SUM(Work_Minutes), 0), 2) AS Avg_Rows_Per_Minute,
       ROUND(SUM(CNT1) / NULLIF(SUM(Work_Minutes), 0), 2) AS Avg_Pcs_Per_Minute,
       ROUND(SUM(CNT) / NULLIF(SUM(work_hours), 0), 2) AS Avg_Rows_Per_Hour,
       ROUND(SUM(CNT1) / NULLIF(SUM(work_hours), 0), 2) AS Avg_Pcs_Per_Hour
FROM (
    SELECT DATE_FORMAT(t1.editdate, '%p') AS SheetDate_Morning_Flag, t1.operator, t2.ownerid,
           DATE_FORMAT(t1.editdate, '%Y-%m-%d') AS sheetdate, t1.sheetid,
           COUNT(1) AS CNT, SUM(T1.checkqty) AS CNT1,
           MIN(t1.editdate) AS Receive_Start_Date, MAX(t1.editdate) AS Receive_Finish_Date,
           TIMESTAMPDIFF(MINUTE, MIN(t1.editdate), MAX(t1.editdate)) AS work_minutes,
           ROUND(TIMESTAMPDIFF(SECOND, MIN(t1.editdate), MAX(t1.editdate)) / 3600, 2) AS work_hours
    FROM umchecksumitem T1
    JOIN umchecksum T2
      ON T1.ENTID = T2.ENTID AND T1.SHEETID = T2.SHEETID
    WHERE T1.entid = '0'
      AND T1.FLAG <> 99
      AND T1.checkqty > 0
      AND t2.sheettype IN ('9112000', '9112001', '9112003')
      AND date(t1.editdate) >= :startDate
      AND date(t1.editdate) <= :endDate
    GROUP BY T1.operator, DATE_FORMAT(t1.editdate, '%Y-%m-%d'),
             DATE_FORMAT(t1.editdate, '%p'), t1.sheetid, NVL(T1.str1, 0)
) t
GROUP BY ownerid, sheetdate
ORDER BY ownerid, sheetdate
