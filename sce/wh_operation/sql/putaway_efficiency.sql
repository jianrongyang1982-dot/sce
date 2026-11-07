SELECT CASE
         WHEN ownerid = 'W01' THEN 'MMS'
         WHEN ownerid = 'W02' THEN 'DZL'
         WHEN ownerid = 'W03' THEN 'XB'
         WHEN ownerid = 'W04' THEN 'Seria'
         WHEN ownerid = 'W90' THEN 'Hooga'
       END AS Brand,
       sheetdate AS Putaway_Date,
       COUNT(DISTINCT operator) AS Operator_Count,
       SUM(CNT) AS Putaway_Line,
       SUM(CNT1) AS Putaway_Qty,
       SUM(work_minutes) AS Work_Minutes,
       SUM(work_hours) AS Work_Hours,
       ROUND(SUM(CNT) / NULLIF(SUM(Work_Minutes), 0), 2) AS Avg_Rows_Per_Minute,
       ROUND(SUM(CNT1) / NULLIF(SUM(Work_Minutes), 0), 2) AS Avg_Pcs_Per_Minute,
       ROUND(SUM(CNT) / NULLIF(SUM(work_hours), 0), 2) AS Avg_Rows_Per_Hour,
       ROUND(SUM(CNT1) / NULLIF(SUM(work_hours), 0), 2) AS Avg_Pcs_Per_Hour
FROM (
    SELECT DATE_FORMAT(t1.operatedate, '%p') AS SheetDate_Morning_Flag, t1.operator, t2.ownerid,
           DATE_FORMAT(t1.operatedate, '%Y-%m-%d') AS sheetdate, t2.importsumno AS Sheetid,
           COUNT(1) AS CNT, SUM(T1.realqty) AS CNT1,
           MIN(t1.operatedate) AS Putaway_Start_Date, MAX(t1.operatedate) AS Putaway_Finish_Date,
           TIMESTAMPDIFF(MINUTE, MIN(t1.operatedate), MAX(t1.operatedate)) AS work_minutes,
           ROUND(TIMESTAMPDIFF(SECOND, MIN(t1.operatedate), MAX(t1.operatedate)) / 3600, 2) AS work_hours
    FROM iminstockitem T1
    JOIN iminstock T2
      ON T1.ENTID = T2.ENTID AND T1.SHEETID = T2.SHEETID
    WHERE T1.entid = '0'
      AND T1.FLAG = '13'
      AND T1.realqty > 0
      AND date(t1.operatedate) >= :startDate
      AND date(t1.operatedate) <= :endDate
    GROUP BY T1.operator, DATE_FORMAT(t1.operatedate, '%Y-%m-%d'),
             DATE_FORMAT(t1.operatedate, '%p'), t2.importsumno, NVL(T1.str1, 0)
) t
GROUP BY ownerid, sheetdate
ORDER BY ownerid, sheetdate
