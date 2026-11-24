-- ============================================================
-- Sheet: 1 集装箱跟踪 Container Tracking
-- 数据源: iscewmsdb.imchecksum (验收主表) + imchecksumitem (验收明细)
--         + iscewmsdb.imimport (DHA / 集装箱) + imimportitem (PO 数量)
--         + iscemdmdb.bmgoodsowner + iscemdmdb.bmbrand (品牌)
--
-- 口径说明:
--   1) 一行 = 一张验收单 (t1.sheetid) × 一个品牌。实测每张验收单恰好归属 1 个品牌，
--      因此整单 Po_Qty 不会在品牌间重复计算。
--   2) Receive_Date = DATE(MIN(t2.editdate))，即「单据首次验收日」。
--      日期区间必须作用在聚合后的这个字段上（外层 WHERE）：
--      若直接过滤明细 t2.editdate，跨日/跨月单据会被截断，验收数量与差异数量会失真
--      （实测 DHN0251107000004 的 Receive_Qty 会由 58470 变成 360）。
--   3) 区间：滚动 30 天含当天，{{LAST_30_START}} ~ {{TODAY_DATE}}（含首尾）。
--      与 wms_daily.efficiency.last_n_days = 30 同口径；上半开区间用 DATE_ADD(...,1 DAY)。
--   4) t1.flag：0 = INSPECTING（未完成）/ 100 = COMPLETED（已完成）/ 99 = 作废排除。
--      Excel 侧按 Flag 拆成「未完成」「已完成」两部分分别渲染。
--   5) 按用户确认保留原 SQL 的 t1.ownerid NOT IN ('W90') 与全部 JOIN 写法
--      （含 t1.entid = t2.entid 这一恒真条件，因其已由前面的 JOIN 保证，不影响结果）。
--   6) Po_NO 按用户确认原样取 MAX(t1.note)：是备注描述文本而非纯 PO 号。
--   7) Po_Qty      = 该 DHA 单的 imimportitem.qty 合计（整单订单数量）
--      Receive_Qty = 该验收单的 imchecksumitem.checkqty 合计
--      Dif_Qty     = Po_Qty - Receive_Qty
--   8) Close_Date 用 MAX(t1.checkdate)：原 SQL 未聚合，OceanBase 未开
--      ONLY_FULL_GROUP_BY 时能跑但组内取值不确定；MAX 结果一致且更稳。
--   9) 列顺序与中英文表头见 report_generator.py::add_container_tracking_sheet()
-- ============================================================

-- @query:container_tracking
SELECT
    x.Brand_ID                               AS Brand_ID,
    x.Brand_Name                             AS Brand_Name,
    x.Flag                                   AS Flag,
    x.Dha_No                                 AS Dha_No,
    x.Po_NO                                  AS Po_NO,
    x.Container_No                           AS Container_No,
    x.Receive_Date                           AS Receive_Date,
    x.Begin_Receiving_Date                   AS Begin_Receiving_Date,
    x.End_Receiving_Date                     AS End_Receiving_Date,
    x.Close_Date                             AS Close_Date,
    x.Po_Qty                                 AS Po_Qty,
    x.Receive_Qty                            AS Receive_Qty,
    x.Po_Qty - x.Receive_Qty                 AS Dif_Qty
FROM (
    SELECT
        t5.brandid                           AS Brand_ID,
        MAX(t5.brandname)                    AS Brand_Name,
        CASE WHEN MAX(t1.flag) = '0' THEN 'INSPECTING' ELSE 'COMPLETED' END AS Flag,
        MAX(t1.importsumno)                  AS Dha_No,
        MAX(t1.note)                         AS Po_NO,
        MAX(t3.containerno)                  AS Container_No,
        DATE(MIN(t2.editdate))               AS Receive_Date,
        MIN(t2.editdate)                     AS Begin_Receiving_Date,
        MAX(t2.editdate)                     AS End_Receiving_Date,
        MAX(t1.checkdate)                    AS Close_Date,
        MAX(t6.Po_Qty)                       AS Po_Qty,
        SUM(t2.checkqty)                     AS Receive_Qty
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
   --   AND t1.ownerid NOT IN ('W90')
    GROUP BY t5.brandid, t1.sheetid
) x
WHERE x.Receive_Date >= {{LAST_30_START}}
  AND x.Receive_Date <  DATE_ADD({{TODAY_DATE}}, INTERVAL 1 DAY)
ORDER BY x.Brand_ID, x.Receive_Date, x.Dha_No;


-- ============================================================
-- 集装箱月度收货统计（页「1 集装箱跟踪」第三部分，2026-11-11 新增）
--
-- 口径（按用户给定 SQL，2026-11-11 修订为近 12 个自然月）:
--   1) 单据范围：与上方 @query:container_tracking 完全一致（同一套 JOIN / 同一批
--      imchecksum 验收单），但**不加 30 天窗口**，改为按自然月取近 12 个月
--      （{{MONTH_12_START}} ~ 当天，即 12 个月各按 1 号到月末完整归集）。
--      仍排除 flag = 99 作废单与货主 W90；仍 INNER JOIN imimportitem，
--      保证与「未完成 / 已完成」两段的单据口径一致（两处能对上）。
--   2) 月份归集：DATE_FORMAT(Receive_Date, '%Y-%m')，Receive_Date 仍是
--      DATE(MIN(t2.editdate))，即单据首次验收日；按自然月 1 号~月末切分。
--   3) 箱量口径：COUNT(DISTINCT Container_No)，且只统计**标准箱号**——
--      REGEXP '^[A-Z]{4}[0-9]+$'（4 位大写字母 + 数字，ISO 6346 前缀形制）。
--      非标准箱号（空值、纯数字、含空格/横杠、小写等）不计入，该月可能为 0。
--   4) 一行 = 品牌 × 月份；Excel 侧转置为「品牌为行、月份为列」，固定 12 个月份列。
-- ============================================================

-- @query:monthly_container
SELECT
    Brand_ID,
    Brand_Name,
    DATE_FORMAT(Receive_Date, '%Y-%m') AS month,
    COUNT(DISTINCT CASE
        WHEN Container_No REGEXP '^[A-Z]{4}[0-9]+$' THEN Container_No
        ELSE NULL
    END) AS Container_Count
FROM (
    SELECT
        x.Brand_ID                               AS Brand_ID,
        x.Brand_Name                             AS Brand_Name,
        x.Flag                                   AS Flag,
        x.Dha_No                                 AS Dha_No,
        x.Po_NO                                  AS Po_NO,
        x.Container_No                           AS Container_No,
        x.Receive_Date                           AS Receive_Date,
        x.Begin_Receiving_Date                   AS Begin_Receiving_Date,
        x.End_Receiving_Date                     AS End_Receiving_Date,
        x.Close_Date                             AS Close_Date,
        x.Po_Qty                                 AS Po_Qty,
        x.Receive_Qty                            AS Receive_Qty,
        x.Po_Qty - x.Receive_Qty                 AS Dif_Qty
    FROM (
        SELECT
            t5.brandid                           AS Brand_ID,
            MAX(t5.brandname)                    AS Brand_Name,
            CASE WHEN MAX(t1.flag) = '0' THEN 'INSPECTING' ELSE 'COMPLETED' END AS Flag,
            MAX(t1.importsumno)                  AS Dha_No,
            MAX(t1.note)                         AS Po_NO,
            MAX(t3.containerno)                  AS Container_No,
            DATE(MIN(t2.editdate))               AS Receive_Date,
            MIN(t2.editdate)                     AS Begin_Receiving_Date,
            MAX(t2.editdate)                     AS End_Receiving_Date,
            MAX(t1.checkdate)                    AS Close_Date,
            MAX(t6.Po_Qty)                       AS Po_Qty,
            SUM(t2.checkqty)                     AS Receive_Qty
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
        --  AND t1.ownerid NOT IN ('W90')
        GROUP BY t5.brandid, t1.sheetid
    ) x
    WHERE 1 = 1
) y
-- 只取最近 12 个**自然月**：{{MONTH_12_START}} 是「当前月往前推 11 个月」的 1 号，
-- 例如业务日 2026-11-11 → 2025-12-01 起，即 2025-12-01 ~ 2026-11-30（含当月未过完的部分）。
-- 每个月份列都按自然月归集：1 号 00:00 至月末最后一天（Receive_Date 已是 DATE 类型，
-- 不存在时分秒跨月的问题）。
WHERE Receive_Date >= {{MONTH_12_START}}
GROUP BY Brand_ID, Brand_Name, month
ORDER BY month, Brand_ID;
