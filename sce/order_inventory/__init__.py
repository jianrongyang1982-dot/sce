# -*- coding: utf-8 -*-
"""
sce.order_inventory -- 仓库运营日报/周报子系统 (已合并进 sce 单一包)

与 sce 的数据同步引擎同属一个包, 共用 sce.engine.make_connection:
  sce.engine   负责把 WMS 数据同步进 dwd_* 表
  sce.order_inventory   读取 dwd_* 表, 生成 Excel 日报/周报并邮件发送

同级另有 sce.wh_operation (由 Desktop/dd 迁入的 6 页明细日报 + 4 页效率报表),
与现有 15 页日报/周报并存、互不改动工作簿; 同样共用 sce/config.yml 与 sce.run 调度。

全项目只有一份配置: sce/config.yml (打包后为 exe 同级 config.yml)
  - database / timezone        同步引擎与报表共用同一段连接配置
  - email / report / sheets / weekly / schedule / logging   报表侧使用
  - 凭据: config.yml 只写 ${...} 占位符, 真实值由 .env / 系统环境变量注入;
    .env 与 gmail_*.json 均被 .gitignore 忽略, 不入库、不打进 exe
  统一加载入口: sce.config.load_config (同步与报表共用, 不再各自解析 YAML)
  产物 (report.log + sql_error.log + 全部报表 xlsx) 统一写 sce/output/ (打包后 exe 同级 output/)，
  由 sce.paths.artifacts_dir() 定位; 仅 sql/*.sql 仍以本包目录为基准。

统一入口 (项目根目录):
  python main.py                            常驻调度 (同步 + 日报 + 周报)
  python main.py --report daily             手动生成日报
  python main.py --report weekly            手动生成周报

手动调试 (本模块):
  python -m sce.order_inventory.main --help
  python -m sce.order_inventory.main --test-db
  python -m sce.order_inventory.main --run-now --no-email
"""
