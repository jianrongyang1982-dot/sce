SELECT CASE
         WHEN ownerid = 'W01' THEN 'MMS'
         WHEN ownerid = 'W02' THEN 'DZL'
         WHEN ownerid = 'W03' THEN 'XB'
         WHEN ownerid = 'W04' THEN 'Seria'
         WHEN ownerid = 'W90' THEN 'Hooga'
       END AS Brand,
       sheetdate AS Pick_Date,
       COUNT(DISTINCT operator) AS Operator_Count,
       SUM(CNT) AS Pick_Line,
       SUM(CNT1) AS Pick_Qty,
       SUM(work_minutes) AS Work_Minutes,
       SUM(work_hours) AS Work_Hours,
       ROUND(SUM(CNT) / NULLIF(SUM(Work_Minutes), 0), 2) AS Avg_Rows_Per_Minute,
       ROUND(SUM(CNT1) / NULLIF(SUM(Work_Minutes), 0), 2) AS Avg_Pcs_Per_Minute,
       ROUND(SUM(CNT) / NULLIF(SUM(work_hours), 0), 2) AS Avg_Rows_Per_Hour,
       ROUND(SUM(CNT1) / NULLIF(SUM(work_hours), 0), 2) AS Avg_Pcs_Per_Hour
FROM (
    SELECT DATE_FORMAT(t1.pickdate, '%p') AS SheetDate_Morning_Flag, t1.pickworker AS operator, t2.ownerid,
           DATE_FORMAT(t1.pickdate, '%Y-%m-%d') AS sheetdate, t1.sheetid,
           COUNT(1) AS CNT, SUM(T1.checkqty) AS CNT1,
           MIN(t1.pickdate) AS Pick_Start_Date, MAX(t1.pickdate) AS Pick_Finish_Date,
           TIMESTAMPDIFF(MINUTE, MIN(t1.pickdate), MAX(t1.pickdate)) AS work_minutes,
           ROUND(TIMESTAMPDIFF(SECOND, MIN(t1.pickdate), MAX(t1.pickdate)) / 3600, 2) AS work_hours
    FROM hmoutstocksitem T1
    JOIN hmoutstock T2
      ON T1.ENTID = T2.ENTID AND T1.SHEETID = T2.SHEETID
    WHERE T1.entid = '0'
      AND T1.FLAG = '13'
      AND T1.checkqty > 0
      AND t2.sheettype IN ('9147002', '9147001')
      AND date(t1.pickdate) >= :startDate
      AND date(t1.pickdate) <= :endDate
    GROUP BY T1.pickworker, DATE_FORMAT(t1.pickdate, '%Y-%m-%d'),
             DATE_FORMAT(t1.pickdate, '%p'), t1.sheetid, NVL(T1.str1, 0)
) t
GROUP BY ownerid, sheetdate
ORDER BY ownerid, sheetdate
