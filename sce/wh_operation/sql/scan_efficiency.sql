-- 扫描打包效率 Scan Efficiency
-- 数据源: omscanpackitem / omscanpack（出库扫描打包作业）
-- 口径: 一行 = 一个货主(Brand) × 一个作业日期；
--       work_minutes / work_hours = 该作业员在该打包单上的 首末扫描时间跨度，按 (operator, 日, 单据) 分组后求和
--       速率 = 总量 ÷ 总工时（不是各单据速率的平均）
SELECT CASE
         WHEN ownerid = 'W01' THEN 'MMS'
         WHEN ownerid = 'W02' THEN 'DZL'
         WHEN ownerid = 'W03' THEN 'XB'
         WHEN ownerid = 'W04' THEN 'Seria'
         WHEN ownerid = 'W90' THEN 'Hooga'
       END AS Brand,
       sheetdate AS Scan_Date,
       COUNT(DISTINCT operator) AS Operator_Count,
       SUM(CNT) AS Scan_Line,
       SUM(CNT1) AS Scan_Qty,
       SUM(work_minutes) AS Work_Minutes,
       SUM(work_hours) AS Work_Hours,
       ROUND(SUM(CNT) / NULLIF(SUM(Work_Minutes), 0), 2) AS Avg_Rows_Per_Minute,
       ROUND(SUM(CNT1) / NULLIF(SUM(Work_Minutes), 0), 2) AS Avg_Pcs_Per_Minute,
       ROUND(SUM(CNT) / NULLIF(SUM(work_hours), 0), 2) AS Avg_Rows_Per_Hour,
       ROUND(SUM(CNT1) / NULLIF(SUM(work_hours), 0), 2) AS Avg_Pcs_Per_Hour
FROM (
    SELECT DATE_FORMAT(t1.operatedate, '%p') AS SheetDate_Morning_Flag, t1.operator, t2.ownerid,
           DATE_FORMAT(t1.operatedate, '%Y-%m-%d') AS sheetdate, t1.sheetid,
           COUNT(1) AS CNT, SUM(T1.scanqty) AS CNT1,
           MIN(t1.operatedate) AS Scan_Start_Date, MAX(t1.operatedate) AS Scan_Finish_Date,
           TIMESTAMPDIFF(MINUTE, MIN(t1.operatedate), MAX(t1.operatedate)) AS work_minutes,
           ROUND(TIMESTAMPDIFF(SECOND, MIN(t1.operatedate), MAX(t1.operatedate)) / 3600, 2) AS work_hours
    FROM omscanpackitem T1
    JOIN omscanpack T2
      ON T1.ENTID = T2.ENTID AND T1.SHEETID = T2.SHEETID
    WHERE T1.entid = '0'
      AND T1.FLAG <> 99
      AND T1.scanqty > 0
      AND date(t1.operatedate) >= :startDate
      AND date(t1.operatedate) <= :endDate
    GROUP BY T1.operator, DATE_FORMAT(t1.operatedate, '%Y-%m-%d'),
             DATE_FORMAT(t1.operatedate, '%p'), t1.sheetid
) t
GROUP BY ownerid, sheetdate
ORDER BY ownerid, sheetdate
