# -*- coding: utf-8 -*-
"""
sce.wh_operation -- 由 Desktop/dd 迁入的「仓库运营明细日报 + 作业效率报表」

目录层级: sce/wh_operation/，由原报表包内的 wms_daily 子包提升而来，与 sce/order_inventory 平级，
是 sce 下的独立子包；日志与全部报表 xlsx 统一写 sce/output/ (打包后 exe 同级 output/)，
由 sce.paths.artifacts_dir() 定位，不再落在本包内。

与 sce.order_inventory 现有的 15 页运营日报/周报并存、互不改动：
  - 明细日报 : 6 页（每日拣货数据 / 集装箱收货 / 门店退货验收 /
                有库存无拣货位 / 有订单无拣货位 / 库存商品不在拣货位）
  - 效率报表 : 4 页（Receive / Putaway / Pick / Replenishment，MTD 区间）
两封邮件、两个附件保持独立；SQL 仍是原来 10 个 .sql（含 :named 绑定）。

统一约定（迁移后）:
  - 配置     : 全项目唯一 sce/config.yml（复用顶层 database/timezone/email，
                专有参数在 wms_daily 段）；不再有 config/config.yaml 与 .env
  - 数据库   : 复用 sce.engine.make_connection（pymysql），无 SQLAlchemy
  - 调度     : 统一由 sce/run.py 的 schedule 实例负责（21:00 两条），
                本包不含任何 APScheduler / 独立常驻循环
  - 手工入口 : python -m sce.wh_operation.cli --check / --dry-run / --once
"""
