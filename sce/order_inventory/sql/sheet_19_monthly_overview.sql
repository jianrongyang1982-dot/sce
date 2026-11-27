-- ============================================================
-- Sheet: 汇总总览 Overview（日报，按品牌 · 完整自然月）
-- 数据范围: {{MONTH_START}} ~ {{MONTH_END}}（本月 1 号 ~ 月末最后一天）
--   MONTH_END 由 QueryBuilder 按 calendar.monthrange 取当月最后一日；
--   与 THIS_MONTH_END（今天 / MTD）刻意分开，不要混用。
--
-- 本文件从 sheet_15_weekly_ops.sql 的 7 个 brand_* 查询派生，口径逐字一致，
-- 只把周窗口换成月窗口。日报总览页复用周报总览的版式生成器，
-- 但【不显示集装箱号列】，并在 Outbound 末尾增加「配送箱数 Delivery Boxes」列。
--
-- 7 个 @query（与周报总览同名，页面按这些 key 取数）:
--   brand_receiving_weekly  -> PO / 实收（按收货日 imchecksum.sheetdate）
--   brand_putaway_weekly    -> 上架（按上架作业日 iminstockitem.operatedate）
--   brand_outbound_weekly   -> 零售 / 批发 / 领用（omdeliver）
--   brand_returns_weekly    -> 门店 / 批发 / 部门退货（umuntread）
--   brand_fill_rate_weekly  -> 订单 / 分配 / 配送数量（omexp，满足率分母分子）
--   brand_discrepancy_weekly -> 差异明细行数（dwd_discrepancy，页面算日均）
--   brand_container_weekly  -> 一箱一行 + 完成标记（页面只取「完成 / 总数」）
-- 配送箱数（Delivery Boxes）：brand_outbound_weekly 外层 SUM(x.box_count)，
--   内层按「品牌 × 单据类型」COUNT(DISTINCT omdeliveritem.lpnname) 后求和；
--   合计行由页面把各品牌箱数相加（不跨品牌去重）。
-- ============================================================

-- @query:brand_receiving_weekly
-- 入库收货：按品牌汇总本月的收货单数、订单件数、实收件数（单据级去重）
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
      AND DATE(t3.sheetdate) >= {{MONTH_START}}
      AND DATE(t3.sheetdate) <= {{MONTH_END}}
    GROUP BY COALESCE(t5.brandid, 'UNMAPPED'), t1.sheetid
) x
GROUP BY x.Brand_ID
ORDER BY x.Brand_ID;

-- @query:brand_putaway_weekly
-- 入库上架：按品牌汇总本月的上架单数、上架件数（按上架作业日 operatedate）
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
      AND DATE(t2.operatedate) >= {{MONTH_START}}
      AND DATE(t2.operatedate) <= {{MONTH_END}}
    GROUP BY COALESCE(t3.brandid, 'UNMAPPED'), t1.sheetid
) x
GROUP BY x.Brand_ID
ORDER BY x.Brand_ID;

-- ============================================================
-- 以下 2 个查询（2026-11-18 第二批新增）服务「周汇总总览 Overview」页的**出货段**。
-- 区间与入库段完全相同（{{MONTH_START}} ~ {{MONTH_END}}）。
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
-- 出库：按品牌 + 单据类型汇总本月的出库数量，已在此处透视成 3 个数量列
SELECT
    x.Brand_ID,
    MAX(x.Brand_Name) AS Brand_Name,
    SUM(CASE WHEN x.Document_Type = '9123000' THEN x.delivery_qty ELSE 0 END) AS retail_qty,
    SUM(CASE WHEN x.Document_Type = '9123002' THEN x.delivery_qty ELSE 0 END) AS wholesale_qty,
    SUM(CASE WHEN x.Document_Type = '9123003' THEN x.delivery_qty ELSE 0 END) AS requisition_qty,
    SUM(x.box_count) AS box_count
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
      AND t1.sheetdate >= {{MONTH_START}}
      AND t1.sheetdate <= {{MONTH_END}}
    GROUP BY COALESCE(t3.brandid, 'UNMAPPED')
        , CASE WHEN t1.sheettype IN ('9123000', '9123008') THEN '9123000'
               ELSE t1.sheettype END
) x
GROUP BY x.Brand_ID
ORDER BY x.Brand_ID;

-- @query:brand_returns_weekly
-- 退货：按品牌 + 退货单类型汇总本月的退货数量，已在此处透视成 3 个数量列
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
      AND t1.sheetdate >= {{MONTH_START}}
      AND t1.sheetdate <= {{MONTH_END}}
    GROUP BY COALESCE(t3.brandid, 'UNMAPPED'), t1.sheettype
) x
GROUP BY x.Brand_ID
ORDER BY x.Brand_ID;

-- ============================================================
-- 以下 2 个查询（2026-11-18 第三批新增）补齐「周汇总总览 Overview」页
-- 块 2（出库）右端三列：日均差异行数 / 分配满足率% / 配送满足率%。
-- 区间同上（{{MONTH_START}} ~ {{MONTH_END}}）。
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
--   本月差异明细行数 COUNT(*) ÷ 本期天数（自然日固定 7 天，不剔除无配送的日期）
-- ============================================================

-- @query:brand_fill_rate_weekly
-- 配送满足率：按品牌汇总本月的订单 / 分配 / 配送数量（件数口径）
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
      BETWEEN {{MONTH_START}} AND {{MONTH_END}}
GROUP BY COALESCE(t3.brandid, 'UNMAPPED')
ORDER BY Brand_ID;

-- @query:brand_discrepancy_weekly
-- 配送差异：按品牌汇总本月的差异明细行数与差异数量（行数供页面算「日均」）
SELECT
    COALESCE(CAST(t1.Brand_ID AS CHAR), 'UNMAPPED') AS Brand_ID,
    MAX(COALESCE(t1.Brand_Name, '(未匹配品牌 Unmapped)')) AS Brand_Name,
    COUNT(*)          AS diff_line_cnt,
    SUM(t1.Order_Qty) AS diff_qty
FROM dwd_discrepancy t1
WHERE t1.Sheet_Date >= {{MONTH_START}}
  AND t1.Sheet_Date <= {{MONTH_END}}
GROUP BY COALESCE(CAST(t1.Brand_ID AS CHAR), 'UNMAPPED')
ORDER BY Brand_ID;

-- ============================================================
-- 以下 1 个查询（2026-11-18 第四批新增，第五批改为「一箱一行」）
-- 补齐「周汇总总览 Overview」页块 1（入库）的 C/D 两列：
--   集装箱数（已完成数 / 总数） 与 集装箱号清单（收货完成的箱号标红）。
--
-- 口径与页「1 集装箱跟踪 Container Tracking」的月度箱量完全一致
-- （见 sheet_16_container_tracking.sql::monthly_container），只把时间窗
-- 从「近 12 个自然月」换成「本月 {{MONTH_START}} ~ {{MONTH_END}}」：
--   1) 单据范围：imchecksum（验收单）+ imchecksumitem，排除 flag = 99 作废单；
--      INNER JOIN imimport（按 importsumno 取柜号 + 收货状态）与 imimportitem
--      （取 PO 数量，只为与集装箱跟踪页保持同一批单据），两处能对上。
--   2) 归集日期：Receive_Date = DATE(MIN(imchecksumitem.editdate))，即该验收单的
--      **首次验收日**（不是 PO 日、也不是关单日）。跨周收货的柜子落在首次验收那一周。
--   3) 箱号口径：只保留**标准箱号**——REGEXP '^[A-Z]{4}[0-9]+$'
--      （4 位大写字母 + 数字，ISO 6346 前缀形制）。非标准箱号（'0'、空值、
--      纯数字、含符号）整行剔除，因此某品牌本月可能为 0。
--   4) 收货状态：imimport.flag = 100 → 收货完成（is_done = 1）；
--      0（收货中）/ 99（作废）→ is_done = 0。同一箱号可能对应多张 imimport，
--      只要有一张为 100 即视为完成（MAX 取 1）。
--   5) 输出粒度 = **品牌 × 箱号（一箱一行）**，由程序端拼「已完成 / 总数」、
--      箱号清单与红黑着色。改成一行一箱是为了让每只柜子的完成状态各自独立：
--      GROUP_CONCAT 拼成一个字符串无法逐箱着色，也避开 group_concat_max_len 截断。
-- ============================================================

-- @query:brand_container_weekly
-- 入库集装箱：本月每个品牌下的每只标准柜一行，带收货完成标记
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
  AND Receive_Date >= {{MONTH_START}}
  AND Receive_Date <= {{MONTH_END}}
GROUP BY COALESCE(Brand_ID, 'UNMAPPED'), Container_No
ORDER BY Brand_ID, Container_No;
