SELECT t1.Document_Type, t1.sheetdate AS Receive_Date, t1.Owner_ID, t1.Owner_Name, t1.Store_ID
, t1.Store_Name, Department, t1.UntreadsumNo AS Store_Return_No, Return_Type, t1.Store_Receive_No
, t1.Receive_No, t1.Note
, CASE WHEN t1.Receive_Flag = 0 THEN 'initial'  WHEN Receive_Flag = 1 then 'processing'  ELSE 'finish' END AS Receive_Flag
, CASE WHEN t1.Putaway_Flag = 0 THEN 'initial'  WHEN Receive_Flag = 1 then 'processing'ELSE 'finish' END AS Receive_Flag
, t1.Back_Qty , t1.Receive_Qty, t1.Not_Receive_Qty, t1.Putaway_Qty, t1.Not_Putaway_Qty, Receive_Worker
, Begin_Receive_Date, End_Receive_Date
FROM (
SELECT t1.Document_Type
, CASE
WHEN t2.Receive_Date IS NOT NULL THEN t2.Receive_Date
ELSE t1.Receive_Date
END AS sheetdate, t1.Document_Flag AS Receive_Flag
, CASE
WHEN (nvl(Not_Putaway_Qty, 0) = 0
AND nvl(Putaway_Qty, 0) = 0)
OR nvl(Not_Putaway_Qty, 0) > 0 THEN 0
ELSE 100
END AS Putaway_Flag, t1.ownerid AS Owner_ID, t1.Owner_Name, t1.Store_ID, t1.Store_Name
, t1.sheetid AS UntreadsumNo, t2.Store_Receive_No, t4.Receive_No, t1.Back_Qty
, nvl(Receive_Qty, 0) AS Receive_Qty
, t1.Back_Qty - nvl(Receive_Qty, 0) AS Not_Receive_Qty
, nvl(Putaway_Qty, 0) AS Putaway_Qty
, nvl(Not_Putaway_Qty, 0) AS Not_Putaway_Qty, t1.Note
, Receive_Worker, concat(t1.deptid, ' ', t1.deptname) AS Department
, t5.str2 AS Return_Type, Begin_Receive_Date, End_Receive_Date
FROM (
SELECT MAX(t1.sheetdate) AS Receive_Date, MAX(t1.sheettype) AS Document_Type, t1.flag AS Document_Flag
, t1.ownerid, MAX(t1.ownername) AS Owner_Name, MAX(t1.custid) AS Store_ID
, MAX(t1.custname) AS Store_Name, t1.sheetid
, SUM(t2.qty) AS Back_Qty, MAX(t1.note) AS Note
, MAX(t1.deptid) AS deptid, MAX(t1.deptname) AS deptname
FROM UMUNTREADSUM T1
INNER JOIN UMUNTREADSUMITEM T2
ON T1.entid = T2.entid
AND T1.sheetid = T2.sheetid
WHERE 1 = 1
AND t1.sheettype NOT IN ('9112004')
AND t1.flag = '1'
GROUP BY t1.ownerid, t1.sheetid
) t1
LEFT JOIN (
SELECT MAX(t1.sheetdate) AS Receive_Date, MAX(t1.sheettype) AS Document_Type, t1.flag AS Document_Flag
, t1.ownerid, t1.sheetid AS Store_Receive_No, t1.untreadsumno, SUM(t2.checkqty) AS Receive_Qty
, concat(MAX(t1.editor), ' ', MAX(T5.userName)) AS Receive_Worker
, MIN(t2.editdate) AS Begin_Receive_Date, MAX(t2.editdate) AS End_Receive_Date
FROM UMCHECKSUM T1
INNER JOIN UMCHECKSUMITEM T2
ON T1.entid = T2.entid
AND T1.sheetid = T2.sheetid
LEFT JOIN user.account t5 ON t1.editor = t5.userCode
WHERE 1 = 1
GROUP BY t1.ownerid, t1.sheetid, t1.untreadsumno
) t2
ON t1.ownerid = t2.ownerid
AND t1.sheetid = t2.untreadsumno
LEFT JOIN (
SELECT MAX(t1.sheetid) AS Receive_No, t1.UntreadsumNo, t1.ownerid
FROM UMCHECK T1
INNER JOIN UMCHECKITEM T2
ON T1.entid = T2.entid
AND T1.sheetid = T2.sheetid
WHERE 1 = 1
GROUP BY t1.UntreadsumNo, t1.ownerid
) t4
ON t1.ownerid = t4.ownerid
AND t1.sheetid = t4.UntreadsumNo
LEFT JOIN (
SELECT t1.ownerid, t1.untreadsumno, SUM(CASE
WHEN t2.flag = 10 THEN t2.realqty
ELSE 0
END) AS Not_Putaway_Qty
, SUM(CASE
WHEN t2.flag = 13 THEN t2.realqty
ELSE 0
END) AS Putaway_Qty
FROM uminstock T1
INNER JOIN uminstockitem T2
ON T1.entid = T2.entid
AND T1.sheetid = T2.sheetid
WHERE 1 = 1
GROUP BY t1.ownerid, t1.untreadsumno
) t3
ON t1.ownerid = t3.ownerid
AND t1.sheetid = t3.untreadsumno
LEFT JOIN umuntread t5
ON t1.ownerid = t5.ownerid
AND t1.sheetid = t5.sheetid
WHERE 1 = 1
AND 1 = 1
ORDER BY t1.ownerid, t1.sheetid
) t1
-- 业务口径：不按日期过滤，凡已完成的退货验收单全量输出（2026-10-29 调整）
