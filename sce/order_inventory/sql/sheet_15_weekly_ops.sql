-- ============================================================
-- Sheet: 14-x 每周作业监控 Weekly Operations Monitoring（按货主分页）
-- 数据范围: 上周一 ~ 上周日（{{LAST_WEEK_START}} ~ {{LAST_WEEK_END}}）
-- 版式: 行 = 周一~周日 + Total，列 = 入库收货 / 入库上架 / 拣货(行/件) / 出库 / 考勤
-- ------------------------------------------------------------
-- 【重要】不再固定 ownerid = 'W01'
--   4 条查询都按 Owner_ID 分组返回，程序端按 Owner_ID 拆成独立 sheet 页
--   （当前实际存在 W01 MMS / W02 TS / W03 BF / W04 Seira / W90 Hoga 五个货主）。
--   以前写死 t1.ownerid='W01' 会把其他货主的量整体漏掉。
-- ------------------------------------------------------------
-- 指标口径（与业务方周报模板逐格核对过）:
--   [Inbound Receiving]  按收货日 imchecksum.sheetdate
--     Inbound (Pcs)                 = SUM(PO_Qty)            订单件数
--     Actual received (Pcs)         = SUM(Receive_Qty)       实收件数
--     Difference                    = Actual received - Inbound（后减前，负数=短收）
--     Inbound Status-Receiving rate = Actual received / Inbound
--   [Inbound Putaway]    按上架作业日 iminstockitem.operatedate
--     Inbound Received (Pcs)        = 同 Receiving 段的实收件数（按收货日）
--     Putaway (Pcs)                 = SUM(realqty, flag=13)
--     Difference                    = Putaway - Inbound Received（后减前）
--     Inbound Status-putaway rate   = Putaway / Inbound Received
--     注1: 上架作业日常晚于收货日，故单日会出现大额负数或 >100%（如周六 3310%），
--          只有周合计才具可比性。
--     注2: 必须按 ownerid 分组 —— 漏掉会把其他货主的上架量混在一起（W01 会多算 10%）。
--   [Picking]            按单据日 omexpsum.sheetdate
--     WH Order Picking (Lines)        = COUNT(商品行)
--     WH Actual Picking (Lines)       = SUM(realqty>0 且 flag=13 的行数)
--     Difference / Completion Rate    = Actual - Order / Actual ÷ Order
--     WH Order Picking (Pcs)          = SUM(goodsqty)
--     WH Actual Picking (Pcs)         = SUM(realqty, flag=13)
--     注: 件数完成率可能 >100%（realqty 超过 goodsqty 属超拣），不封顶。
--     注: 不做 sheettype 过滤 —— 业务模板统计全部出库作业单（含 9123005 等）。
--   [Outbound]           按单据日 omdeliver.sheetdate
--     Outbound - Boxes         = COUNT(DISTINCT lpnname)
--     Store (Count)            = COUNT(DISTINCT custid)  按日去重，周合计为各日相加
--     Delivery Complaint Count = 无 WMS 数据源（属客服/CRM），程序端固定 0
--     注: 只排除 9123008（配送单，与 9123000 出库单会重复计箱），9123005 必须计入。
--   [Attendance Report] Head Count / Working Hours / OT Hours
--     无 WMS 数据源（属 HR/考勤系统），程序端留空并加备注。
-- ============================================================

-- @query:receiving_daily
-- 入库收货：按 货主 + 收货日 汇总订单件数与实收件数
SELECT
    Owner_ID,
    MAX(Owner_Name) AS Owner_Name,
    Receiving_Date,
    SUM(PO_Qty)      AS po_qty,
    SUM(Receive_Qty) AS receive_qty
FROM (
    SELECT ownerid AS Owner_ID, MAX(ownername) AS Owner_Name, MAX(sheetdate) AS Receiving_Date
        , containerno, MAX(importtype) AS importtype, sheetid
        , MAX(pono) AS pono, checksumno, MAX(checkno) AS checkno
        , SUM(po_qty) AS PO_Qty, SUM(receive_qty) AS Receive_Qty
    FROM (
        SELECT T1.ownerid, T1.ownername, t3.sheetdate, t4.containerno, t1.sheetid
            , t3.sheetid AS checksumno, t4.pono, t4.checkno
            , t1.importtype, t2.orderqty AS po_qty, t2.checkqty AS receive_qty
        FROM imimportsum t1
        INNER JOIN imimportsumitem t2
            ON t1.entid = t2.entid AND t1.sheetid = t2.sheetid
        INNER JOIN imchecksum t3
            ON t1.entid = t3.entid AND t1.sheetid = t3.importsumno AND t3.flag <> 99
        INNER JOIN (
            -- 原写法在这里写死 t1.ownerid = 'W01'，现改为不限货主，
            -- 货主由 imimportsum.ownerid 带出，避免漏掉其他货主的到货
            SELECT t2.entid, t1.shopid, t2.importsumno
                , MAX(t1.containerno) AS containerno
                , MAX(t1.pono) AS pono, MAX(t2.checkno) AS checkno
            FROM imimport t1
            INNER JOIN imimportmerge t2
                ON t1.entid = t2.entid AND t1.shopid = t2.shopid AND t1.sheetid = t2.importno
            GROUP BY t2.entid, t1.shopid, t2.importsumno
        ) t4
            ON t1.entid = t4.entid AND t1.shopid = t4.shopid AND t1.sheetid = t4.importsumno
        WHERE T1.FLAG >= 1
            AND DATE(t3.sheetdate) >= {{LAST_WEEK_START}}
            AND DATE(t3.sheetdate) <= {{LAST_WEEK_END}}
    ) t
    GROUP BY ownerid, containerno, sheetid, checksumno
) x
GROUP BY Owner_ID, Receiving_Date
ORDER BY Owner_ID, Receiving_Date;

-- @query:putaway_daily
-- 入库上架：按 货主 + 上架作业日 operatedate 汇总实际上架件数（含上周之前的收货单）
SELECT
    t2.ownerid AS Owner_ID,
    MAX(t2.ownername) AS Owner_Name,
    DATE(t2.operatedate) AS Putaway_Date,
    SUM(CASE WHEN t2.flag = 13 THEN t2.realqty ELSE 0 END) AS putaway_qty
FROM iminstock t1
INNER JOIN iminstockitem t2
    ON t1.entid = t2.entid AND t1.shopid = t2.shopid AND t1.sheetid = t2.sheetid
WHERE t2.flag = 13
  AND DATE(t2.operatedate) >= {{LAST_WEEK_START}}
  AND DATE(t2.operatedate) <= {{LAST_WEEK_END}}
GROUP BY t2.ownerid, DATE(t2.operatedate)
ORDER BY Owner_ID, Putaway_Date;

-- @query:picking_daily
-- 拣货：按 货主 + 单据日 汇总行数与件数（不过滤 sheettype，见头部说明）
SELECT
    t2.ownerid AS Owner_ID,
    MAX(t2.ownername) AS Owner_Name,
    t1.sheetdate AS Document_Date,
    COUNT(t2.gdid) AS order_pick_line,
    SUM(CASE WHEN t2.realqty > 0 AND t2.flag = 13 THEN 1 ELSE 0 END) AS actual_pick_line,
    SUM(t2.goodsqty) AS order_pick_qty,
    SUM(CASE WHEN t2.flag = 13 THEN t2.realqty ELSE 0 END) AS actual_pick_qty
FROM omexpsum t1
INNER JOIN omoutstocksitem t2
    ON t1.entid = t2.entid AND t1.sheetid = t2.locateno
WHERE t1.flag = 100
  AND t1.sheetdate >= {{LAST_WEEK_START}}
  AND t1.sheetdate <= {{LAST_WEEK_END}}
GROUP BY t2.ownerid, t1.sheetdate
ORDER BY Owner_ID, Document_Date;

-- @query:outbound_daily
-- 出库：按 货主 + 单据日 汇总箱数与门店数（只排除 9123008 配送单）
SELECT
    t1.ownerid AS Owner_ID,
    MAX(t1.ownername) AS Owner_Name,
    t1.sheetdate AS Document_Date,
    COUNT(DISTINCT t1.custid)  AS store_count,
    COUNT(DISTINCT t2.lpnname) AS box_count
FROM omdeliver t1
INNER JOIN omdeliveritem t2
    ON t1.entid = t2.entid AND t1.sheetid = t2.sheetid
WHERE t1.sheetdate >= {{LAST_WEEK_START}}
  AND t1.sheetdate <= {{LAST_WEEK_END}}
  AND t1.sheettype NOT IN ('9123008')
GROUP BY t1.ownerid, t1.sheetdate
ORDER BY Owner_ID, Document_Date;

-- ============================================================
-- 以下 4 个查询（2026-11-12 新增）**只服务周报邮件正文**，不参与 Excel 渲染。
-- 目的：按「仓库（Owner_ID）」给出一周的单据数 / 总量 / 满足率，
--       避免在 Python 端把「按日的 COUNT(DISTINCT)」相加造成重复计数
--       （同一张单据跨两天时，逐日去重相加会多算）。
-- Excel 页仍只吃上面 4 个 *_daily 查询，口径与历史完全一致。
-- ============================================================

-- @query:inbound_weekly
-- 入库：按仓库汇总一周的收货单数、订单件数、实收件数（单据级去重）
SELECT
    x.Owner_ID,
    MAX(x.Owner_Name) AS Owner_Name,
    COUNT(DISTINCT x.sheetid) AS receive_doc_cnt,
    SUM(x.po_qty)             AS po_qty,
    SUM(x.receive_qty)        AS receive_qty
FROM (
    SELECT t1.ownerid AS Owner_ID, MAX(t1.ownername) AS Owner_Name, t1.sheetid
        , SUM(t2.orderqty) AS po_qty, SUM(t2.checkqty) AS receive_qty
    FROM imimportsum t1
    INNER JOIN imimportsumitem t2
        ON t1.entid = t2.entid AND t1.sheetid = t2.sheetid
    INNER JOIN imchecksum t3
        ON t1.entid = t3.entid AND t1.sheetid = t3.importsumno AND t3.flag <> 99
    INNER JOIN (
        SELECT t2.entid, t1.shopid, t2.importsumno
        FROM imimport t1
        INNER JOIN imimportmerge t2
            ON t1.entid = t2.entid AND t1.shopid = t2.shopid AND t1.sheetid = t2.importno
        GROUP BY t2.entid, t1.shopid, t2.importsumno
    ) t4
        ON t1.entid = t4.entid AND t1.shopid = t4.shopid AND t1.sheetid = t4.importsumno
    WHERE t1.flag >= 1
      AND DATE(t3.sheetdate) >= {{LAST_WEEK_START}}
      AND DATE(t3.sheetdate) <= {{LAST_WEEK_END}}
    GROUP BY t1.ownerid, t1.sheetid
) x
GROUP BY x.Owner_ID
ORDER BY x.Owner_ID;

-- @query:putaway_weekly
-- 上架：按仓库汇总一周的上架单数、上架件数（按上架作业日 operatedate）
SELECT
    t2.ownerid AS Owner_ID,
    MAX(t2.ownername) AS Owner_Name,
    COUNT(DISTINCT t1.sheetid) AS putaway_doc_cnt,
    SUM(CASE WHEN t2.flag = 13 THEN t2.realqty ELSE 0 END) AS putaway_qty
FROM iminstock t1
INNER JOIN iminstockitem t2
    ON t1.entid = t2.entid AND t1.shopid = t2.shopid AND t1.sheetid = t2.sheetid
WHERE t2.flag = 13
  AND DATE(t2.operatedate) >= {{LAST_WEEK_START}}
  AND DATE(t2.operatedate) <= {{LAST_WEEK_END}}
GROUP BY t2.ownerid
ORDER BY t2.ownerid;

-- @query:outbound_weekly
-- 出库：按仓库汇总一周的出库单数、门店数、箱数（只排除 9123008 配送单）
SELECT
    t1.ownerid AS Owner_ID,
    MAX(t1.ownername) AS Owner_Name,
    COUNT(DISTINCT t1.sheetid)  AS outbound_doc_cnt,
    COUNT(DISTINCT t1.custid)   AS store_count,
    COUNT(DISTINCT t2.lpnname)  AS box_count
FROM omdeliver t1
INNER JOIN omdeliveritem t2
    ON t1.entid = t2.entid AND t1.sheetid = t2.sheetid
WHERE t1.sheetdate >= {{LAST_WEEK_START}}
  AND t1.sheetdate <= {{LAST_WEEK_END}}
  AND t1.sheettype NOT IN ('9123008')
GROUP BY t1.ownerid
ORDER BY t1.ownerid;

-- @query:delivery_weekly
-- 配送满足率：按仓库汇总一周的配送单数、门店数、订单/配送件数与行满足数
--   口径与「12 配送满足率 Fill Rate」一致：
--     Document_Type IN (9123000, 9123008)、Flag = 100、
--     排除 6 个非售卖品类、满足行 = Delivery_Qty >= Order_Qty
SELECT
    Owner_ID,
    COUNT(DISTINCT Sheet_ID)  AS delivery_doc_cnt,
    COUNT(DISTINCT Store_ID)  AS store_count,
    SUM(Order_Qty)            AS ordered_qty,
    SUM(Delivery_Qty)         AS delivered_qty,
    COUNT(*)                  AS line_cnt,
    SUM(CASE WHEN Delivery_Qty >= Order_Qty THEN 1 ELSE 0 END) AS fulfilled_line_cnt
FROM iscewmsdb.dwd_outbound
WHERE Document_Type IN ('9123000', '9123008')
  AND Flag = 100
  AND Category_No NOT IN ('201', '202', '103', '118', '120', '507')
  AND Owner_ID IS NOT NULL
  AND Sheet_Date >= {{LAST_WEEK_START}}
  AND Sheet_Date <= {{LAST_WEEK_END}}
GROUP BY Owner_ID
ORDER BY Owner_ID;
