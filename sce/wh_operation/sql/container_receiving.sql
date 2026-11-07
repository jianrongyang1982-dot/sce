SELECT Owner_ID, Owner_Name, Receiving_Date, Container_No, importtype AS Logistics_Mode
    , Sheet_ID, PO_No, Receiving_SNo, Receiving_No
    -- OceanBase(MySQL 模式) 只支持 CASE WHEN <条件> THEN ...，不能省略 WHEN；
    -- 少了 WHEN 会在第 3 行报 1064（曾用 `Case 列=0 then` 导致整页取数失败）。
    , CASE WHEN Receiving_Status = 0 THEN 'initial' ELSE 'finish' END AS Receiving_Status
    , CASE WHEN Putaway_Status = 0 THEN 'initial' ELSE 'finish' END AS Putaway_Status
    , Vender_ID, Vender_Name, PO_Qty, Receive_Qty
    , Diff_Qty, Receive_Box, Putaway_Qty, Not_Putaway_Qty, Not_Putaway_Box
    , Putway_Line, Not_Putway_Line, Max_Putaway_Date, Min_Putaway_Date
FROM (
    SELECT ownerid AS Owner_ID, ownername AS Owner_Name, sheetdate AS Receiving_Date, containerno AS Container_No, sheetid AS Sheet_ID
        , pono AS PO_No, importtype, checksumno AS Receiving_SNo, checkno AS Receiving_No, Receiving_Status AS Receiving_Status
        , Putaway_Status AS Putaway_Status, venderid AS Vender_Id, vendername AS Vender_Name, PO_Qty, Receive_Qty
        , difqty AS Diff_Qty, Receive_Box, Putaway_Qty, Not_Putaway_Qty, Max_Putaway_date
        , Min_Putaway_date, Putway_Line, Not_Putway_Line, not_putaway_box
    FROM (
        SELECT t3.ownerid, t3.ownername, t3.sheetdate, t3.containerno, t3.sheetid
            , t3.pono, t3.importtype, t3.checksumno, t3.checkno, t3.str1
            , t3.flag AS Receiving_Status
            , CASE
                WHEN t3.importtype = 'ID' THEN 100
                WHEN NVL(t2.not_putway_qty, 0) = 0
                AND NVL(t2.putway_qty, 0) = 0 THEN 0
                WHEN NVL(t2.not_putway_qty, 0) > 0 THEN 0
                ELSE 100
            END AS Putaway_Status, t3.venderid, t3.vendername, t3.po_qty, t3.receive_qty
            , t3.difqty, t3.receive_box, NVL(t2.putway_qty, 0) AS putaway_qty
            , NVL(t2.not_putway_qty, 0) AS not_putaway_qty, Max_Putaway_date
            , Min_Putaway_date, Putway_Line, Not_Putway_Line, not_putaway_box
        FROM (
            SELECT ownerid, MAX(ownername) AS ownername, MAX(sheetdate) AS sheetdate
                , containerno, MAX(importtype) AS importtype, sheetid
                , MAX(pono) AS pono, checksumno
                , MAX(checkno) AS checkno, MAX(flag) AS flag
                , MAX(str1) AS str1, MAX(venderid) AS venderid
                , MAX(vendername) AS vendername, SUM(po_qty) AS po_qty
                , SUM(receive_qty) AS receive_qty, SUM(difqty) AS difqty
                , SUM(receive_box) AS receive_box
            FROM (
                SELECT T1.ownerid, T1.ownername, t3.sheetdate, t4.containerno, t1.sheetid
                    , t3.sheetid AS checksumno, t3.flag, t4.pono, t4.checkno, t1.str1
                    , t1.importtype, t1.venderid, t1.vendername, t2.orderqty AS po_qty, t2.checkqty AS receive_qty
                    , t2.orderqty - t2.checkqty AS difqty
                    , FLOOR(t2.checkqty / t2.packingqty) AS receive_box
                FROM imimportsum t1
                    INNER JOIN imimportsumitem t2
                    ON t1.entid = t2.entid
                        AND t1.sheetid = t2.sheetid
                    INNER JOIN imchecksum t3
                    ON t1.entid = t3.entid
                        AND t1.sheetid = t3.importsumno
                        AND t3.flag <> 99
                    INNER JOIN (
                        SELECT t2.entid, t1.shopid, t2.importsumno, MAX(t1.containerno) AS containerno
                            , MAX(t1.pono) AS pono, MAX(t2.checkno) AS checkno
                        FROM imimport t1
                            INNER JOIN imimportmerge t2
                            ON t1.entid = t2.entid
                                AND t1.shopid = t2.shopid
                                AND t1.sheetid = t2.importno
                        WHERE 1 = 1

                        GROUP BY t2.entid, t1.shopid, t2.importsumno
                    ) t4
                    ON t1.entid = t4.entid
                        AND t1.shopid = t4.shopid
                        AND t1.sheetid = t4.importsumno
                    LEFT JOIN cmcellgoods t5
                    ON t2.entid = t5.entid
                        AND T2.OWNERID = T5.OWNERID
                        AND t2.gdid = t5.gdid
                WHERE T1.FLAG >= 1
                    -- 业务口径：不按日期过滤，凡已完成的收货单全量输出（2026-10-29 调整）
            ) t1
            GROUP BY ownerid, containerno, sheetid, checksumno
        ) t3
            LEFT JOIN (
                SELECT t1.importsumno, SUM(CASE
                        WHEN t2.flag = 13 THEN t2.realqty
                        ELSE 0
                    END) AS putway_qty, SUM(CASE
                        WHEN t2.flag = 10 THEN t2.realqty
                        ELSE 0
                    END) AS not_putway_qty
                    , SUM(CASE
                        WHEN t2.flag = 13 THEN 1
                        ELSE 0
                    END) AS putway_Line, SUM(CASE
                        WHEN t2.flag = 10 THEN 1
                        ELSE 0
                    END) AS not_putway_Line
                    , SUM(CASE
                        WHEN t2.flag = 10 THEN FLOOR(t2.realqty / t2.packingqty)
                        ELSE 0
                    END) AS not_putaway_box, MAX(t2.operatedate) AS Max_Putaway_date
                    , MIN(t2.operatedate) AS Min_Putaway_date
                FROM iminstock t1
                    INNER JOIN iminstockitem t2
                    ON t1.entid = t2.entid
                        AND t1.shopid = t2.shopid
                        AND t1.sheetid = t2.sheetid
                WHERE t2.flag IN (10, 13)
                GROUP BY t1.importsumno
            ) t2
            ON t3.sheetid = t2.importsumno
        WHERE 1 = 1
        ORDER BY t3.ownerid, t3.sheetid, t3.containerno
    )
    WHERE 1 = 1
        AND Receiving_Status = '0'
)
ORDER BY OWNER_ID, Receiving_Date, SHEET_ID
