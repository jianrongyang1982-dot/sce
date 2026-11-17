-- ============================================================
-- SQL 作业: dwd_category_fill
-- 用途: 回填 DWD 出/入库明细的商品分类字段
--       (Category / Group / SubGroup / SubSubGroup 的 No + Name)
-- 数据源: iscemdmdb.bmgoodsowner (商品-货主-分类路径) + iscemdmdb.bmclassowner (货主分类树)
-- 执行: 统一调度按「每天一次」触发, 见 sce/run.py 的 SCHEDULE_CONFIG
--       手动: python main.py --sql-job dwd_category_fill [--dry-run]
-- 幂等: 每段都用 WHERE <目标列> IS NULL 限定, 只填空值, 不覆盖已有值; 重复执行安全
-- 事务: 全部语句在同一事务内, 任一失败整批回滚
-- ------------------------------------------------------------
-- 【货主 W90 排除】(2026-11-16 按业务方要求)
--   W90(Hooga) 的商品主数据不准: 其分类树层级是 3-6-9 而非 3-5-7-9,
--   且大量商品只登记在 W90 名下、货主字段却为空。
--   因此本作业对 W90 的行一律不处理 (WHERE ... Owner_ID <> 'W90'),
--   也不拿 W90 的登记记录去反推其他货主 (派生表 WHERE ownerid <> 'W90')。
--   若后续 W90 主数据修正, 去掉这 3 处 W90 条件即可恢复覆盖。
-- ------------------------------------------------------------
-- 【货主定位规则】
--   dwd_outbound 里 94% 的行 Owner_ID 为空, 直接 JOIN ownerid 会一行都匹配不上。
--   故货主按以下顺序定位:
--     1) 行上 Owner_ID 有值  -> 用行上的 (最准)
--     2) 行上 Owner_ID 为空  -> 用 bmgoodsowner 中该 gdid 的唯一非 W90 货主
--        若该 gdid 在多个货主下都有登记, 则跳过 (避免张冠李戴)
-- ------------------------------------------------------------
-- 【分类层级】
--   bmgoodsowner.groupno 是分类树完整路径 (如 109004001), 按层级取前缀
--   到 bmclassowner.ownercateid 上找对应节点:
--     前 3 位 = Category (一级)    前 5 位 = Group      (二级)
--     前 7 位 = SubGroup (三级)    前 9 位 = SubSubGroup (四级)
--   注: 该 3/5/7/9 口径对 W01/W02/W03/W04 成立; W90 不成立 (见上, 已排除)。
-- ------------------------------------------------------------
-- 修订记录:
--   2026-11-16 v1 照搬业务方 SQL, 实测 8 段全部影响 0 行
--              (① 首段 WHERE 误写 group_no; ② Owner_ID 大面积为空)
--   2026-11-16 v2 修正首段 WHERE; 增加 gdid 兜底定位货主; 排除 W90
-- ============================================================


-- ---------- dwd_outbound: 出库明细 ----------

-- 1/8 出库 · 一级分类 Category
UPDATE iscewmsdb.dwd_outbound t3
JOIN (
    SELECT gdid,
           MIN(ownerid)             AS uniq_owner,
           COUNT(DISTINCT ownerid)  AS owner_cnt
    FROM iscemdmdb.bmgoodsowner
    WHERE ownerid <> 'W90'
    GROUP BY gdid
) g
  ON g.gdid = t3.Item_No
JOIN iscemdmdb.bmgoodsowner t1
  ON t1.gdid    = g.gdid
 AND t1.ownerid = COALESCE(t3.Owner_ID, g.uniq_owner)
 AND t1.ownerid <> 'W90'
 AND (t3.Owner_ID IS NOT NULL OR g.owner_cnt = 1)
JOIN iscemdmdb.bmclassowner t2
  ON t1.ownerid = t2.ownerid
 AND SUBSTR(t1.groupno, 1, 3) = t2.ownercateid
SET t3.Category_No   = t2.ownercateid,
    t3.Category_Name = t2.ownercatename
WHERE t3.Category_No IS NULL
  AND (t3.Owner_ID IS NULL OR t3.Owner_ID <> 'W90');

-- 2/8 出库 · 二级分类 Group
UPDATE iscewmsdb.dwd_outbound t3
JOIN (
    SELECT gdid,
           MIN(ownerid)             AS uniq_owner,
           COUNT(DISTINCT ownerid)  AS owner_cnt
    FROM iscemdmdb.bmgoodsowner
    WHERE ownerid <> 'W90'
    GROUP BY gdid
) g
  ON g.gdid = t3.Item_No
JOIN iscemdmdb.bmgoodsowner t1
  ON t1.gdid    = g.gdid
 AND t1.ownerid = COALESCE(t3.Owner_ID, g.uniq_owner)
 AND t1.ownerid <> 'W90'
 AND (t3.Owner_ID IS NOT NULL OR g.owner_cnt = 1)
JOIN iscemdmdb.bmclassowner t2
  ON t1.ownerid = t2.ownerid
 AND SUBSTR(t1.groupno, 1, 5) = t2.ownercateid
SET t3.Group_No   = t2.ownercateid,
    t3.Group_Name = t2.ownercatename
WHERE t3.Group_No IS NULL
  AND (t3.Owner_ID IS NULL OR t3.Owner_ID <> 'W90');

-- 3/8 出库 · 三级分类 SubGroup
UPDATE iscewmsdb.dwd_outbound t3
JOIN (
    SELECT gdid,
           MIN(ownerid)             AS uniq_owner,
           COUNT(DISTINCT ownerid)  AS owner_cnt
    FROM iscemdmdb.bmgoodsowner
    WHERE ownerid <> 'W90'
    GROUP BY gdid
) g
  ON g.gdid = t3.Item_No
JOIN iscemdmdb.bmgoodsowner t1
  ON t1.gdid    = g.gdid
 AND t1.ownerid = COALESCE(t3.Owner_ID, g.uniq_owner)
 AND t1.ownerid <> 'W90'
 AND (t3.Owner_ID IS NOT NULL OR g.owner_cnt = 1)
JOIN iscemdmdb.bmclassowner t2
  ON t1.ownerid = t2.ownerid
 AND SUBSTR(t1.groupno, 1, 7) = t2.ownercateid
SET t3.SubGroup_No   = t2.ownercateid,
    t3.SubGroup_Name = t2.ownercatename
WHERE t3.SubGroup_No IS NULL
  AND (t3.Owner_ID IS NULL OR t3.Owner_ID <> 'W90');

-- 4/8 出库 · 四级分类 SubSubGroup
UPDATE iscewmsdb.dwd_outbound t3
JOIN (
    SELECT gdid,
           MIN(ownerid)             AS uniq_owner,
           COUNT(DISTINCT ownerid)  AS owner_cnt
    FROM iscemdmdb.bmgoodsowner
    WHERE ownerid <> 'W90'
    GROUP BY gdid
) g
  ON g.gdid = t3.Item_No
JOIN iscemdmdb.bmgoodsowner t1
  ON t1.gdid    = g.gdid
 AND t1.ownerid = COALESCE(t3.Owner_ID, g.uniq_owner)
 AND t1.ownerid <> 'W90'
 AND (t3.Owner_ID IS NOT NULL OR g.owner_cnt = 1)
JOIN iscemdmdb.bmclassowner t2
  ON t1.ownerid = t2.ownerid
 AND SUBSTR(t1.groupno, 1, 9) = t2.ownercateid
SET t3.SubSubGroup_No   = t2.ownercateid,
    t3.SubSubGroup_Name = t2.ownercatename
WHERE t3.SubSubGroup_No IS NULL
  AND (t3.Owner_ID IS NULL OR t3.Owner_ID <> 'W90');


-- ---------- dwd_inbount: 入库明细 (表名沿用源系统的 inbount 拼写) ----------

-- 5/8 入库 · 一级分类 Category
UPDATE iscewmsdb.dwd_inbount t3
JOIN (
    SELECT gdid,
           MIN(ownerid)             AS uniq_owner,
           COUNT(DISTINCT ownerid)  AS owner_cnt
    FROM iscemdmdb.bmgoodsowner
    WHERE ownerid <> 'W90'
    GROUP BY gdid
) g
  ON g.gdid = t3.Item_No
JOIN iscemdmdb.bmgoodsowner t1
  ON t1.gdid    = g.gdid
 AND t1.ownerid = COALESCE(t3.Owner_ID, g.uniq_owner)
 AND t1.ownerid <> 'W90'
 AND (t3.Owner_ID IS NOT NULL OR g.owner_cnt = 1)
JOIN iscemdmdb.bmclassowner t2
  ON t1.ownerid = t2.ownerid
 AND SUBSTR(t1.groupno, 1, 3) = t2.ownercateid
SET t3.Category_No   = t2.ownercateid,
    t3.Category_Name = t2.ownercatename
WHERE t3.Category_No IS NULL
  AND (t3.Owner_ID IS NULL OR t3.Owner_ID <> 'W90');

-- 6/8 入库 · 二级分类 Group
UPDATE iscewmsdb.dwd_inbount t3
JOIN (
    SELECT gdid,
           MIN(ownerid)             AS uniq_owner,
           COUNT(DISTINCT ownerid)  AS owner_cnt
    FROM iscemdmdb.bmgoodsowner
    WHERE ownerid <> 'W90'
    GROUP BY gdid
) g
  ON g.gdid = t3.Item_No
JOIN iscemdmdb.bmgoodsowner t1
  ON t1.gdid    = g.gdid
 AND t1.ownerid = COALESCE(t3.Owner_ID, g.uniq_owner)
 AND t1.ownerid <> 'W90'
 AND (t3.Owner_ID IS NOT NULL OR g.owner_cnt = 1)
JOIN iscemdmdb.bmclassowner t2
  ON t1.ownerid = t2.ownerid
 AND SUBSTR(t1.groupno, 1, 5) = t2.ownercateid
SET t3.Group_No   = t2.ownercateid,
    t3.Group_Name = t2.ownercatename
WHERE t3.Group_No IS NULL
  AND (t3.Owner_ID IS NULL OR t3.Owner_ID <> 'W90');

-- 7/8 入库 · 三级分类 SubGroup
UPDATE iscewmsdb.dwd_inbount t3
JOIN (
    SELECT gdid,
           MIN(ownerid)             AS uniq_owner,
           COUNT(DISTINCT ownerid)  AS owner_cnt
    FROM iscemdmdb.bmgoodsowner
    WHERE ownerid <> 'W90'
    GROUP BY gdid
) g
  ON g.gdid = t3.Item_No
JOIN iscemdmdb.bmgoodsowner t1
  ON t1.gdid    = g.gdid
 AND t1.ownerid = COALESCE(t3.Owner_ID, g.uniq_owner)
 AND t1.ownerid <> 'W90'
 AND (t3.Owner_ID IS NOT NULL OR g.owner_cnt = 1)
JOIN iscemdmdb.bmclassowner t2
  ON t1.ownerid = t2.ownerid
 AND SUBSTR(t1.groupno, 1, 7) = t2.ownercateid
SET t3.SubGroup_No   = t2.ownercateid,
    t3.SubGroup_Name = t2.ownercatename
WHERE t3.SubGroup_No IS NULL
  AND (t3.Owner_ID IS NULL OR t3.Owner_ID <> 'W90');

-- 8/8 入库 · 四级分类 SubSubGroup
UPDATE iscewmsdb.dwd_inbount t3
JOIN (
    SELECT gdid,
           MIN(ownerid)             AS uniq_owner,
           COUNT(DISTINCT ownerid)  AS owner_cnt
    FROM iscemdmdb.bmgoodsowner
    WHERE ownerid <> 'W90'
    GROUP BY gdid
) g
  ON g.gdid = t3.Item_No
JOIN iscemdmdb.bmgoodsowner t1
  ON t1.gdid    = g.gdid
 AND t1.ownerid = COALESCE(t3.Owner_ID, g.uniq_owner)
 AND t1.ownerid <> 'W90'
 AND (t3.Owner_ID IS NOT NULL OR g.owner_cnt = 1)
JOIN iscemdmdb.bmclassowner t2
  ON t1.ownerid = t2.ownerid
 AND SUBSTR(t1.groupno, 1, 9) = t2.ownercateid
SET t3.SubSubGroup_No   = t2.ownercateid,
    t3.SubSubGroup_Name = t2.ownercatename
WHERE t3.SubSubGroup_No IS NULL
  AND (t3.Owner_ID IS NULL OR t3.Owner_ID <> 'W90');
