-- ============================================================
-- Sheet: 14-x 每周作业监控 Weekly Operations Monitoring（按货主分页）
-- 数据范围: 周报区间（{{WEEKLY_START}} ~ {{WEEKLY_END}}，周一~周日）
--   周日执行 -> 本周一 ~ 本周日；其它日子 -> 上一个完整周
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
            AND DATE(t3.sheetdate) >= {{WEEKLY_START}}
            AND DATE(t3.sheetdate) <= {{WEEKLY_END}}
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
  AND DATE(t2.operatedate) >= {{WEEKLY_START}}
  AND DATE(t2.operatedate) <= {{WEEKLY_END}}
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
  AND t1.sheetdate >= {{WEEKLY_START}}
  AND t1.sheetdate <= {{WEEKLY_END}}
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
WHERE t1.sheetdate >= {{WEEKLY_START}}
  AND t1.sheetdate <= {{WEEKLY_END}}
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
      AND DATE(t3.sheetdate) >= {{WEEKLY_START}}
      AND DATE(t3.sheetdate) <= {{WEEKLY_END}}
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
  AND DATE(t2.operatedate) >= {{WEEKLY_START}}
  AND DATE(t2.operatedate) <= {{WEEKLY_END}}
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
WHERE t1.sheetdate >= {{WEEKLY_START}}
  AND t1.sheetdate <= {{WEEKLY_END}}
  AND t1.sheettype NOT IN ('9123008')
GROUP BY t1.ownerid
ORDER BY t1.ownerid;

-- @query:delivery_weekly
-- 配送满足率：按仓库汇总一周的配送单数、门店数、订单/配送件数与行满足数
--   口径与「13 配送满足率 Fill Rate」一致：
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
  AND Sheet_Date >= {{WEEKLY_START}}
  AND Sheet_Date <= {{WEEKLY_END}}
GROUP BY Owner_ID
ORDER BY Owner_ID;

-- ============================================================
-- 以下 2 个查询（2026-11-18 新增）只服务「周汇总总览 Overview」页
-- （独立周报工作簿的第 1 页，按**品牌**汇总）。
--
-- 与上面的 *_weekly 是同一区间、同一业务口径，只是维度从「仓库 Owner_ID」
-- 换成「品牌 Brand_ID」：货主主数据 bmgoodsowner 按 (ownerid, gdid) 唯一定位，
-- 再关联 bmbrand 取品牌。明细行的 gdid 参与关联，避免同一货主下多个 gdid
-- 被交叉放大（直接只按 ownerid 关联会让数量翻倍）。
--
-- 【2026-11-18 实测】业务方给的原始 SQL 用 INNER JOIN 关联品牌主数据，
--   会把「商品主数据未设品牌」的明细整行剔除：本周 W90 有 6 行 gdid 的
--   bmgoodsowner.brandid 为空，导致品牌合计比各货主合计少 860 件。
--   现改为 LEFT JOIN + COALESCE 兜底，未匹配的归到 Brand_ID='UNMAPPED'
--   （页面显示「未匹配品牌 Unmapped」），保证品牌合计恒等于各货主合计。
--
-- 指标:
--   Inbound Receiving (按收货日 imchecksum.sheetdate)
--     Inbound (Pcs)                 = SUM(orderqty)
--     Actual received (Pcs)         = SUM(checkqty)
--     Difference                    = Actual received - Inbound
--     Inbound Status-Receiving rate = Actual received / Inbound
--   Inbound Putaway (按上架作业日 iminstockitem.operatedate)
--     Putaway (Pcs)                 = SUM(realqty, flag=13)
--     页面的 Inbound Received (Pcs) 复用收货段的实收件数（同一口径，不重复取数）
--     Difference                    = Putaway - Inbound Received
--     Inbound Status-putaway rate   = Putaway / Inbound Received
-- ============================================================

-- @query:brand_receiving_weekly
-- 入库收货：按品牌汇总一周的收货单数、订单件数、实收件数（单据级去重）
SELECT
    x.Brand_ID,
    MAX(x.Brand_Name) AS Brand_Name,
    COUNT(DISTINCT x.sheetid) AS receive_doc_cnt,
    SUM(x.po_qty)             AS po_qty,
    SUM(x.receive_qty)        AS receive_qty
FROM (
    SELECT COALESCE(t5.brandid, 'UNMAPPED') AS Brand_ID
        , MAX(COALESCE(t6.brandname, '(未匹配品牌 Unmapped)')) AS Brand_Name
        , t1.sheetid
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
    LEFT JOIN iscemdmdb.bmgoodsowner t5
        ON t2.ownerid = t5.ownerid AND t2.gdid = t5.gdid
    LEFT JOIN iscemdmdb.bmbrand t6
        ON t5.brandid = t6.brandid
    WHERE t1.flag >= 1
      AND DATE(t3.sheetdate) >= {{WEEKLY_START}}
      AND DATE(t3.sheetdate) <= {{WEEKLY_END}}
    GROUP BY COALESCE(t5.brandid, 'UNMAPPED'), t1.sheetid
) x
GROUP BY x.Brand_ID
ORDER BY x.Brand_ID;

-- @query:brand_putaway_weekly
-- 入库上架：按品牌汇总一周的上架单数、上架件数（按上架作业日 operatedate）
SELECT
    x.Brand_ID,
    MAX(x.Brand_Name) AS Brand_Name,
    COUNT(DISTINCT x.sheetid) AS putaway_doc_cnt,
    SUM(x.putaway_qty)        AS putaway_qty
FROM (
    SELECT COALESCE(t3.brandid, 'UNMAPPED') AS Brand_ID
        , MAX(COALESCE(t4.brandname, '(未匹配品牌 Unmapped)')) AS Brand_Name
        , t1.sheetid
        , SUM(CASE WHEN t2.flag = 13 THEN t2.realqty ELSE 0 END) AS putaway_qty
    FROM iminstock t1
    INNER JOIN iminstockitem t2
        ON t1.entid = t2.entid AND t1.shopid = t2.shopid AND t1.sheetid = t2.sheetid
    LEFT JOIN iscemdmdb.bmgoodsowner t3
        ON t2.ownerid = t3.ownerid AND t2.gdid = t3.gdid
    LEFT JOIN iscemdmdb.bmbrand t4
        ON t3.brandid = t4.brandid
    WHERE t2.flag = 13
      AND DATE(t2.operatedate) >= {{WEEKLY_START}}
      AND DATE(t2.operatedate) <= {{WEEKLY_END}}
    GROUP BY COALESCE(t3.brandid, 'UNMAPPED'), t1.sheetid
) x
GROUP BY x.Brand_ID
ORDER BY x.Brand_ID;

-- ============================================================
-- 以下 2 个查询（2026-11-18 第二批新增）服务「周汇总总览 Overview」页的**出货段**。
-- 区间与入库段完全相同（{{WEEKLY_START}} ~ {{WEEKLY_END}}）。
--
-- 出库 omdeliver（排除 9123005 领用出库，它与 9123003 领用单重复）：
--   9123000 -> 零售数量 Retail Qty（9123008 配送单并入 9123000）
--   9123002 -> 批发数量 Wholesale Qty
--   9123003 -> 领用数量 Requisition Qty
--   数量口径 = SUM(omdeliveritem.articleqty)
-- 退货 umuntread（flag <> 99 已作废排除）：
--   9112000 -> 门店退货数量
--   9112001 -> 批发退货数量
--   9112003 -> 部门领用退回数量
--   数量口径 = SUM(umuntreaditem.qty)
--
-- 页面上再派生：出库合计 = 零售 + 批发 + 领用；退货合计 = 三种退货之和；
--   净出库 = 出库合计 − 退货合计；退货率 = 退货合计 ÷ 出库合计。
-- 品牌关联同样用 LEFT JOIN + 'UNMAPPED' 兜底（见入库段说明）。
-- ============================================================

-- @query:brand_outbound_weekly
-- 出库：按品牌 + 单据类型汇总一周的出库数量，已在此处透视成 3 个数量列
SELECT
    x.Brand_ID,
    MAX(x.Brand_Name) AS Brand_Name,
    SUM(CASE WHEN x.Document_Type = '9123000' THEN x.delivery_qty ELSE 0 END) AS retail_qty,
    SUM(CASE WHEN x.Document_Type = '9123002' THEN x.delivery_qty ELSE 0 END) AS wholesale_qty,
    SUM(CASE WHEN x.Document_Type = '9123003' THEN x.delivery_qty ELSE 0 END) AS requisition_qty
FROM (
    SELECT COALESCE(t3.brandid, 'UNMAPPED') AS Brand_ID
        , MAX(COALESCE(t4.brandname, '(未匹配品牌 Unmapped)')) AS Brand_Name
        , CASE WHEN t1.sheettype IN ('9123000', '9123008') THEN '9123000'
               ELSE t1.sheettype END AS Document_Type
        , COUNT(DISTINCT t1.custid)  AS store_count
        , COUNT(DISTINCT t2.lpnname) AS box_count
        , SUM(t2.articleqty)         AS delivery_qty
    FROM omdeliver t1
    INNER JOIN omdeliveritem t2
        ON t1.entid = t2.entid AND t1.sheetid = t2.sheetid
    LEFT JOIN iscemdmdb.bmgoodsowner t3
        ON t2.ownerid = t3.ownerid AND t2.gdid = t3.gdid
    LEFT JOIN iscemdmdb.bmbrand t4
        ON t3.brandid = t4.brandid
    WHERE t1.sheettype NOT IN ('9123005')
      AND t1.sheetdate >= {{WEEKLY_START}}
      AND t1.sheetdate <= {{WEEKLY_END}}
    GROUP BY COALESCE(t3.brandid, 'UNMAPPED')
        , CASE WHEN t1.sheettype IN ('9123000', '9123008') THEN '9123000'
               ELSE t1.sheettype END
) x
GROUP BY x.Brand_ID
ORDER BY x.Brand_ID;

-- @query:brand_returns_weekly
-- 退货：按品牌 + 退货单类型汇总一周的退货数量，已在此处透视成 3 个数量列
SELECT
    x.Brand_ID,
    MAX(x.Brand_Name) AS Brand_Name,
    SUM(CASE WHEN x.Document_Type = '9112000' THEN x.order_qty ELSE 0 END) AS store_return_qty,
    SUM(CASE WHEN x.Document_Type = '9112001' THEN x.order_qty ELSE 0 END) AS wholesale_return_qty,
    SUM(CASE WHEN x.Document_Type = '9112003' THEN x.order_qty ELSE 0 END) AS dept_return_qty
FROM (
    SELECT COALESCE(t3.brandid, 'UNMAPPED') AS Brand_ID
        , MAX(COALESCE(t4.brandname, '(未匹配品牌 Unmapped)')) AS Brand_Name
        , t1.sheettype AS Document_Type
        , SUM(t2.qty)  AS order_qty
    FROM umuntread t1
    INNER JOIN umuntreaditem t2
        ON t1.entid = t2.entid AND t1.sheetid = t2.sheetid
    LEFT JOIN iscemdmdb.bmgoodsowner t3
        ON t2.ownerid = t3.ownerid AND t2.gdid = t3.gdid
    LEFT JOIN iscemdmdb.bmbrand t4
        ON t3.brandid = t4.brandid
    WHERE t1.sheettype IN ('9112000', '9112001', '9112003')
      AND t1.flag <> 99
      AND t1.sheetdate >= {{WEEKLY_START}}
      AND t1.sheetdate <= {{WEEKLY_END}}
    GROUP BY COALESCE(t3.brandid, 'UNMAPPED'), t1.sheettype
) x
GROUP BY x.Brand_ID
ORDER BY x.Brand_ID;

-- ============================================================
-- 以下 2 个查询（2026-11-18 第三批新增）补齐「周汇总总览 Overview」页
-- 块 2（出库）右端三列：日均差异行数 / 分配满足率% / 配送满足率%。
-- 区间同上（{{WEEKLY_START}} ~ {{WEEKLY_END}}）。
--
-- 分配满足率 / 配送满足率（源 SQL 由业务方提供，取 omexp + omexpitem）：
--   order_qty    = SUM(omexpitem.orderqty)   订单数量（分母）
--   allocate_qty = SUM(omexpitem.locateqty)  分配数量
--   delivery_qty = SUM(omexpitem.realqty)    配送数量
--   分配满足率 = allocate_qty ÷ order_qty
--   配送满足率 = delivery_qty ÷ order_qty
--   排除 6 类非售卖品类（bmclassowner.ownercateid 201/202/103/118/120/507，
--   与页 14 配送满足率同口径）；只取 flag=100 的正式单据；
--   排除 9123005 领用出库（与 9123003 重复）；9123008 配送单并入 9123000。
--   日期口径: 单据 LOCATENO 内嵌的配送作业日（第 3~8 位 YYMMDD），
--   沿用业务方源 SQL 的写法；与左侧出库数量列的 omdeliver.sheetdate 略有差异。
--
-- 日均差异行数（源 SQL 由业务方提供，取 dwd_discrepancy）：
--   本周差异明细行数 COUNT(*) ÷ 7（自然日固定 7 天，不剔除无配送的日期）
-- ============================================================

-- @query:brand_fill_rate_weekly
-- 配送满足率：按品牌汇总一周的订单 / 分配 / 配送数量（件数口径）
SELECT
    COALESCE(t3.brandid, 'UNMAPPED') AS Brand_ID,
    MAX(COALESCE(t4.brandname, '(未匹配品牌 Unmapped)')) AS Brand_Name,
    SUM(CASE WHEN t5.ownercateid IN ('201', '202', '103', '118', '120', '507')
             THEN 0 ELSE t2.orderqty END)  AS order_qty,
    SUM(CASE WHEN t5.ownercateid IN ('201', '202', '103', '118', '120', '507')
             THEN 0 ELSE t2.locateqty END) AS allocate_qty,
    SUM(CASE WHEN t5.ownercateid IN ('201', '202', '103', '118', '120', '507')
             THEN 0 ELSE t2.realqty END)   AS delivery_qty
FROM Omexp t1
INNER JOIN omexpitem t2
    ON t1.entid = t2.entid AND t1.sheetid = t2.sheetid
LEFT JOIN iscemdmdb.bmgoodsowner t3
    ON t2.ownerid = t3.ownerid AND t2.gdid = t3.gdid
LEFT JOIN iscemdmdb.bmbrand t4
    ON t3.brandid = t4.brandid
LEFT JOIN iscemdmdb.bmclassowner t5
    ON t3.ownerid = t5.ownerid AND SUBSTR(t3.groupno, 1, 3) = t5.ownercateid
WHERE t1.sheettype NOT IN (9123005)
  AND t1.flag = 100
  AND DATE(STR_TO_DATE(SUBSTR(t1.locateno, 3, 6), '%y%m%d'))
      BETWEEN {{WEEKLY_START}} AND {{WEEKLY_END}}
GROUP BY COALESCE(t3.brandid, 'UNMAPPED')
ORDER BY Brand_ID;

-- @query:brand_discrepancy_weekly
-- 配送差异：按品牌汇总一周的差异明细行数与差异数量（行数供页面算「日均」）
SELECT
    COALESCE(CAST(t1.Brand_ID AS CHAR), 'UNMAPPED') AS Brand_ID,
    MAX(COALESCE(t1.Brand_Name, '(未匹配品牌 Unmapped)')) AS Brand_Name,
    COUNT(*)          AS diff_line_cnt,
    SUM(t1.Order_Qty) AS diff_qty
FROM dwd_discrepancy t1
WHERE t1.Sheet_Date >= {{WEEKLY_START}}
  AND t1.Sheet_Date <= {{WEEKLY_END}}
GROUP BY COALESCE(CAST(t1.Brand_ID AS CHAR), 'UNMAPPED')
ORDER BY Brand_ID;

-- ============================================================
-- 以下 1 个查询（2026-11-18 第四批新增，第五批改为「一箱一行」）
-- 补齐「周汇总总览 Overview」页块 1（入库）的 C/D 两列：
--   集装箱数（已完成数 / 总数） 与 集装箱号清单（收货完成的箱号标红）。
--
-- 口径与页「1 集装箱跟踪 Container Tracking」的月度箱量完全一致
-- （见 sheet_16_container_tracking.sql::monthly_container），只把时间窗
-- 从「近 12 个自然月」换成「本周 {{WEEKLY_START}} ~ {{WEEKLY_END}}」：
--   1) 单据范围：imchecksum（验收单）+ imchecksumitem，排除 flag = 99 作废单；
--      INNER JOIN imimport（按 importsumno 取柜号 + 收货状态）与 imimportitem
--      （取 PO 数量，只为与集装箱跟踪页保持同一批单据），两处能对上。
--   2) 归集日期：Receive_Date = DATE(MIN(imchecksumitem.editdate))，即该验收单的
--      **首次验收日**（不是 PO 日、也不是关单日）。跨周收货的柜子落在首次验收那一周。
--   3) 箱号口径：只保留**标准箱号**——REGEXP '^[A-Z]{4}[0-9]+$'
--      （4 位大写字母 + 数字，ISO 6346 前缀形制）。非标准箱号（'0'、空值、
--      纯数字、含符号）整行剔除，因此某品牌本周可能为 0。
--   4) 收货状态：imimport.flag = 100 → 收货完成（is_done = 1）；
--      0（收货中）/ 99（作废）→ is_done = 0。同一箱号可能对应多张 imimport，
--      只要有一张为 100 即视为完成（MAX 取 1）。
--   5) 输出粒度 = **品牌 × 箱号（一箱一行）**，由程序端拼「已完成 / 总数」、
--      箱号清单与红黑着色。改成一行一箱是为了让每只柜子的完成状态各自独立：
--      GROUP_CONCAT 拼成一个字符串无法逐箱着色，也避开 group_concat_max_len 截断。
-- ============================================================

-- @query:brand_container_weekly
-- 入库集装箱：本周每个品牌下的每只标准柜一行，带收货完成标记
SELECT
    COALESCE(Brand_ID, 'UNMAPPED') AS Brand_ID,
    COALESCE(MAX(Brand_Name), '(未匹配品牌 Unmapped)') AS Brand_Name,
    Container_No,
    MAX(CASE WHEN Container_Flag = 100 THEN 1 ELSE 0 END) AS is_done
FROM (
    SELECT
        x.Brand_ID, x.Brand_Name, x.Container_No, x.Container_Flag,
        x.Receive_Date, x.Po_Qty, x.Receive_Qty
    FROM (
        SELECT
            t5.brandid                        AS Brand_ID,
            MAX(t5.brandname)                 AS Brand_Name,
            CASE WHEN MAX(t1.flag) = '0' THEN 'INSPECTING' ELSE 'COMPLETED' END AS Flag,
            MAX(t1.importsumno)               AS Dha_No,
            MAX(t1.note)                      AS Po_NO,
            MAX(t3.containerno)               AS Container_No,
            MAX(t3.flag)                      AS Container_Flag,
            DATE(MIN(t2.editdate))            AS Receive_Date,
            MIN(t2.editdate)                  AS Begin_Receiving_Date,
            MAX(t2.editdate)                  AS End_Receiving_Date,
            MAX(t1.checkdate)                 AS Close_Date,
            MAX(t6.Po_Qty)                    AS Po_Qty,
            SUM(t2.checkqty)                  AS Receive_Qty
        FROM iscewmsdb.imchecksum t1
        INNER JOIN iscewmsdb.imchecksumitem t2
            ON t1.entid = t2.entid AND t1.sheetid = t2.sheetid
        LEFT JOIN iscemdmdb.bmgoodsowner t4
            ON t2.entid = t4.entid AND t2.ownerid = t4.ownerid AND t2.gdid = t4.gdid
        LEFT JOIN iscemdmdb.bmbrand t5
            ON t4.entid = t5.entid AND t4.brandid = t5.brandid
        INNER JOIN iscewmsdb.imimport t3
            ON t1.entid = t2.entid AND t1.importsumno = t3.sheetid
        INNER JOIN (
            SELECT entid, sheetid, SUM(qty) AS Po_Qty
            FROM iscewmsdb.imimportitem
            GROUP BY entid, sheetid
        ) t6
            ON t3.entid = t6.entid AND t3.sheetid = t6.sheetid
        WHERE t1.flag <> 99
        GROUP BY t5.brandid, t1.sheetid
    ) x
    WHERE 1 = 1
) y
WHERE Container_No REGEXP '^[A-Z]{4}[0-9]+$'
  AND Receive_Date >= {{WEEKLY_START}}
  AND Receive_Date <= {{WEEKLY_END}}
GROUP BY COALESCE(Brand_ID, 'UNMAPPED'), Container_No
ORDER BY Brand_ID, Container_No;
