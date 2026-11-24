"""
Excel 报表生成模块 — 核心模块
对标 Warehouse_Operations_Dashboard_v83.xlsx 模板结构
"""
import logging
import math
import os
import re
from calendar import monthrange
from datetime import date, datetime, timedelta
from typing import Dict, List, Optional, Any

import openpyxl
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.chart import LineChart, Reference
from openpyxl.chart.data_source import AxDataSource, StrRef
from openpyxl.chart.series import SeriesLabel
from openpyxl.styles import (
    Alignment, Border, Font, PatternFill, Side,
)
from openpyxl.utils import get_column_letter

logger = logging.getLogger(__name__)

# ---------- 常量定义 ----------
# 颜色
COLOR_TITLE_BG = "4472C4"        # 标题蓝
COLOR_HEADER_BG = "B4C7E7"       # 表头浅蓝
COLOR_SUBHEADER_BG = "D9E2F3"    # 子表头更浅蓝
COLOR_TOTAL_BG = "FFF2CC"        # 合计黄
COLOR_GUIDE_BG = "F2F2F2"        # 说明灰
COLOR_TODAY = "DDEBF7"           # 今日
COLOR_THIS_WEEK = "C5E0B4"       # 本周绿
COLOR_LAST_WEEK = "D9D9D9"       # 上周灰
COLOR_THIS_MONTH = "FCE4D6"      # 本月橙
COLOR_LAST_MONTH = "E2EFDA"      # 上月浅绿
COLOR_HIGHLIGHT_BG = "FFFFCC"    # 实际拣货箱数高亮（黄底）
# 集装箱跟踪页：未完成 INSPECTING 且验收日期距基准日 > 5 天的「滞留」行
COLOR_OVERDUE_BG = "FFC7CE"      # 浅红填充（整行）
COLOR_OVERDUE_FG = "9C0006"      # 深红文本

# ---- 说明页 / 总览页配色（对齐 Warehouse_Operations_Dashboard_v89 设计稿）----
COLOR_DARK_BLUE = "1F4E79"       # 深蓝：标题条、分区条
COLOR_LABEL_BG = "EDF3FA"        # 说明页序号/标题列浅蓝
COLOR_OV_LABEL_BG = "DDEBF7"     # 总览页指标名列浅蓝
COLOR_SECTION_HDR = "2E75B6"     # 总览页品牌汇总表头蓝
COLOR_ALT_ROW = "F2F2F2"         # 隔行灰
COLOR_OV_TOTAL_BG = "FCE4D6"     # 总览页合计行浅橙
COLOR_INPUT_BG = "FFF2CC"        # 口径参数输入格黄底

# 字体
FONT_TITLE = Font(name="微软雅黑", size=14, bold=True, color="FFFFFF")
FONT_HEADER = Font(name="微软雅黑", size=10, bold=True, color="000000")
FONT_DATA = Font(name="微软雅黑", size=10, color="000000")
FONT_TOTAL = Font(name="微软雅黑", size=10, bold=True, color="000000")
FONT_SMALL = Font(name="微软雅黑", size=9, color="666666")
FONT_HIGHLIGHT = Font(name="微软雅黑", size=10, bold=True, color="000000")
# 无数据占位符（交叉表中该月无出库记录时显示，区别于「真实 0%」）
NO_DATA = "-"
FONT_NODATA = Font(name="微软雅黑", size=10, color="A6A6A6")
# 集装箱「收货完成」标记色（块 1 D 列）
COLOR_CONTAINER_DONE = "FFFF0000"
FONT_DATA_RED = Font(name="微软雅黑", size=10, color="FF0000")
_INLINE_BLACK = InlineFont(rFont="微软雅黑", sz=10, color="FF000000")
_INLINE_RED = InlineFont(rFont="微软雅黑", sz=10, color=COLOR_CONTAINER_DONE)

# ---- 说明页 / 总览页字体（对齐设计稿）----
FONT_DASH_TITLE = Font(name="Source Han Sans SC", size=14, bold=True, color="FFFFFF")
FONT_DASH_BAND = Font(name="Source Han Sans SC", size=11, bold=True, color="FFFFFF")
FONT_DASH_IDX = Font(name="微软雅黑", size=10, bold=True, color="1F4E79")
FONT_DASH_LABEL = Font(name="Source Han Sans SC", size=10, bold=True, color="1F4E79")
FONT_DASH_TEXT = Font(name="Source Han Sans SC", size=10, color="404040")
FONT_DASH_VAL = Font(name="微软雅黑", size=10, bold=True, color="1F4E79")
FONT_DASH_VAL_TOTAL = Font(name="Source Han Sans SC", size=10, bold=True, color="C55A11")
FONT_DASH_VAL_TOTAL_WIN = Font(name="微软雅黑", size=10, bold=True, color="C55A11")
FONT_DASH_HDR = Font(name="Source Han Sans SC", size=10, bold=True, color="FFFFFF")

FILL_DARK_BLUE = PatternFill(start_color=COLOR_DARK_BLUE, end_color=COLOR_DARK_BLUE, fill_type="solid")
FILL_LABEL = PatternFill(start_color=COLOR_LABEL_BG, end_color=COLOR_LABEL_BG, fill_type="solid")
FILL_OV_LABEL = PatternFill(start_color=COLOR_OV_LABEL_BG, end_color=COLOR_OV_LABEL_BG, fill_type="solid")
FILL_SECTION_HDR = PatternFill(start_color=COLOR_SECTION_HDR, end_color=COLOR_SECTION_HDR, fill_type="solid")
FILL_ALT = PatternFill(start_color=COLOR_ALT_ROW, end_color=COLOR_ALT_ROW, fill_type="solid")
FILL_OV_TOTAL = PatternFill(start_color=COLOR_OV_TOTAL_BG, end_color=COLOR_OV_TOTAL_BG, fill_type="solid")
FILL_INPUT = PatternFill(start_color=COLOR_INPUT_BG, end_color=COLOR_INPUT_BG, fill_type="solid")
FILL_WHITE = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
# 集装箱跟踪页超期未完成行：整行浅红填充 + 深红字（保留边框与数字格式）
FILL_OVERDUE = PatternFill(start_color=COLOR_OVERDUE_BG, end_color=COLOR_OVERDUE_BG,
                           fill_type="solid")
FONT_OVERDUE = Font(name="微软雅黑", size=10, color=COLOR_OVERDUE_FG)

BORDER_BF = Border(
    left=Side(style="thin", color="BFBFBF"),
    right=Side(style="thin", color="BFBFBF"),
    top=Side(style="thin", color="BFBFBF"),
    bottom=Side(style="thin", color="BFBFBF"),
)

# 对齐
ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)

# 边框
THIN_BORDER = Border(
    left=Side(style="thin", color="CCCCCC"),
    right=Side(style="thin", color="CCCCCC"),
    top=Side(style="thin", color="CCCCCC"),
    bottom=Side(style="thin", color="CCCCCC"),
)


def weekly_range(base) -> tuple:
    """
    由基准日推算周报的统计区间「周一 ~ 周日」。

    口径（2026-11-16 按业务方要求调整）：
      - **基准日是周日**：取当天所在的这一周（本周一 ~ 本周日）。
        周报固定在周日 22:00 发送，此时本周正好走完，取本周才是"刚结束的一周"。
      - **其它日子**：取上一个完整周（上周一 ~ 上周日），
        因为本周还没走完，统计出来是残缺的。

    与 QueryBuilder 的 {{WEEKLY_START}} / {{WEEKLY_END}} 必须完全同口径，
    周报 SQL、Excel 标题、邮件主题/正文三处都从这里取，故统一走这个函数。

    注意：不要复用日报的 {{LAST_WEEK_START}} / {{LAST_WEEK_END}} ——
    那是"运行日所在周的上一周"，日报 4~12 页的 WoW「上周」对比列依赖它，
    两者在周日会得出不同结果（LAST_WEEK = 上上周）。

    Args:
        base: date 或 datetime；为 None 时取当天

    Returns:
        (周一, 周日) 均为 date
    """
    if base is None:
        base = datetime.now()
    if isinstance(base, datetime):
        base = base.date()
    if base.weekday() == 6:                      # 周日：本周一 ~ 本周日
        start = base - timedelta(days=6)
        return start, base
    start = base - timedelta(days=base.weekday() + 7)   # 其它日子：上一个完整周
    return start, start + timedelta(days=6)


# 兼容旧名：历史上叫 last_week_range，语义已随上面的口径调整。
last_week_range = weekly_range


class ReportGenerator:
    """仓库运营日报 Excel 生成器"""

    def __init__(self, output_dir: str, config: dict):
        self.output_dir = output_dir
        self.config = config
        self.wb = None
        # 周报统计区间 (date, date)。由 main 从 QueryBuilder 的 WEEKLY_START/END 传入，
        # 保证 Excel 标题与 SQL 过滤条件同源；None 时按 weekly_range(report_date) 兜底。
        self._week_range: Optional[tuple] = None
        # 各明细 Sheet 的布局元数据：sheet_name -> {total_row, brand_rows, period_start, metrics}
        # 供「汇总总览」跨表引用公式使用
        self._sheet_meta: Dict[str, Dict[str, Any]] = {}
        self._ensure_output_dir()

    def _ensure_output_dir(self):
        if not os.path.exists(self.output_dir):
            os.makedirs(self.output_dir)

    @staticmethod
    def _extract_rows(data, preferred_key: Optional[str] = None) -> List[Dict[str, Any]]:
        """
        统一解包 Sheet 数据。

        main.py 的 execute_sheet_sql 返回 {query_name: [rows]} 形式的字典，
        而部分场景（单测/直接调用）可能直接传 [rows] 列表，这里统一成行列表。

        注意：pymysql 的 fetchall() 在有结果时返回 list、0 行时返回 tuple()，
        因此必须同时兼容 list / tuple，否则空结果会被误判并回退到其他查询。
        """
        def _norm(v):
            if isinstance(v, (list, tuple)):
                return [r for r in v if isinstance(r, dict)]
            return None

        if not data:
            return []
        if isinstance(data, (list, tuple)):
            return _norm(data) or []
        if isinstance(data, dict):
            # 指定了 key 且确实存在 → 直接用它（即使为空也不再回退）
            if preferred_key and preferred_key in data:
                return _norm(data[preferred_key]) or []
            # 未指定 key 或 key 不存在 → 取第一个非空结果集
            for v in data.values():
                rows = _norm(v)
                if rows:
                    return rows
        return []

    def create_workbook(self) -> openpyxl.Workbook:
        """创建新工作簿"""
        self.wb = openpyxl.Workbook()
        # 删除默认 Sheet
        if "Sheet" in self.wb.sheetnames:
            self.wb.remove(self.wb["Sheet"])
        # 总览页大量使用跨表公式，强制打开时重算，避免部分查看器显示 0
        self.wb.calculation.fullCalcOnLoad = True
        return self.wb

    def save(self, filename: str) -> str:
        """保存工作簿"""
        filepath = os.path.join(self.output_dir, filename)
        self.wb.save(filepath)
        logger.info(f"Excel saved: {filepath}")
        return filepath

    # ============================================================
    # Sheet 1: 使用说明 Guide (静态页)
    # ============================================================
    def add_guide_sheet(self, include_weekly: bool = True):
        """
        添加使用说明 Sheet（版式对齐 Warehouse_Operations_Dashboard_v89）

        Args:
            include_weekly: 是否包含「⑰ 每周作业监控」这一条说明。
                日报工作簿不含周报页时传 False，避免说明里提到不存在的页；
                过滤后条目编号会自动重排（1..N 连续）。
        """
        ws = self.wb.create_sheet("使用说明 Guide")

        # ================= 行 1: 标题 =================
        ws.merge_cells("A1:E1")
        cell = ws["A1"]
        cell.value = "看板使用说明  Dashboard Guide"
        cell.font = FONT_DASH_TITLE
        cell.fill = FILL_DARK_BLUE
        cell.alignment = ALIGN_CENTER
        ws.row_dimensions[1].height = 33.75

        # ================= 行 2~20: 说明条目 =================
        guides = [
            ("数据维度", "Data dimensions",
             "全部指标按品牌分行，每行 = 一个品牌；品牌名为空归入「未分类 Unclassified」，排在品牌列表最后。",
             "All metrics are split by brand, one row per brand. Rows without a brand name fall into "
             "the Unclassified group and are listed last."),
            ("时间口径", "Time basis",
             "列顺序统一为：今日 → 本周 → 上周 → 本月 → 上月（Today / This Week / Last Week / MTD / Last Month）。"
             "零售 / 批发 / 领用三类发货按「配货日期 Allocate_Date」归集（与拣货箱数同口径），其余页面按单据日期 Sheet_Date。",
             "Column order is fixed: Today -> This Week -> Last Week -> MTD -> Last Month. "
             "Retail / Wholesale / Requisition are grouped by allocation date (Allocate_Date, same basis "
             "as picked cartons); all other sheets use the document date (Sheet_Date)."),
            ("① 集装箱跟踪 Container Tracking", "1. Container Tracking",
             "数据源为验收单 imchecksum / imchecksumitem + DHA 单 imimport / imimportitem + 品牌维表 bmgoodsowner / bmbrand；"
             "一行 = 一张验收单 × 一个品牌。按单据首次验收日 DATE(MIN(editdate)) 归集滚动 30 天（含当天），排除 flag=99 作废单与货主 W90。"
             "Po单号取验收单备注 note（描述文本，非纯 PO 号）；PO数量 = DHA 单 imimportitem.qty 合计，"
             "验收数量 = 验收明细 checkqty 合计，差异数量 = 二者之差。"
             "第一部分「未完成 INSPECTING」(flag=0) 全部品牌连续显示、不插空白行；"
             "第二部分「已完成 COMPLETED」(flag=100) 按品牌分块，块内自带表头、品牌编码/名称列纵向合并，块间留 1 个空白行。"
             "验收日期显示 yyyy-mm-dd，开始/结束验收时间与关单时间显示 yyyy-mm-dd hh:mm:ss。"
             "第一部分中「未完成且验收日期距报表基准日超过 5 天」的行整行浅红填充 + 深红字（滞留预警），已完成段不受影响。"
             "第三部分「集装箱月度收货统计」：品牌为行、月份为列（转置），值为该品牌该月的去重标准箱号数"
             "（Container_No 匹配 ^[A-Z]{4}[0-9]+$ 才计入，空值/纯数字/含符号等非标准箱号不计，该月可能为 0）；"
             "月份固定为近 12 个自然月（当月往前推 11 个月，每月 1 号至月末完整归集），"
             "末尾合计行按各月求和（一只箱只属一个品牌，可直接相加）。",
             "Source: receiving sheets imchecksum / imchecksumitem + DHA sheets imimport / imimportitem + "
             "brand tables bmgoodsowner / bmbrand; one row = one receiving sheet x one brand. Grouped by the "
             "first receiving date DATE(MIN(editdate)) over a rolling 30 days (incl. today); voided sheets "
             "(flag=99) and owner W90 are excluded. Po No is the sheet remark (note), not a pure PO number; "
             "PO Qty = sum of imimportitem.qty on the DHA sheet, Received Qty = sum of checkqty, "
             "Diff Qty = the difference. Part 1 INSPECTING (flag=0) lists all brands continuously with no "
             "blank rows; part 2 COMPLETED (flag=100) is grouped by brand with its own header and merged "
             "brand columns, one blank row between blocks. Dates are shown as yyyy-mm-dd, timestamps as "
             "yyyy-mm-dd hh:mm:ss. In part 1, rows that are still inspecting more than 5 days after the "
             "first receipt are filled light red with dark red text (aging alert); part 2 is unaffected. "
             "Part 3 Monthly container receipts: brands as rows, months as columns, value = distinct "
             "standard container numbers for that brand and month (only Container_No matching "
             "^[A-Z]{4}[0-9]+$ counts; empty / numeric / punctuated values are ignored, so a month can be 0). "
             "Months are fixed to the last 12 calendar months (first day to month end); the last row sums "
             "each month (a container belongs to one brand only, so the columns are additive)."),
            ("② 收货 Receiving", "2. Receiving",
             "五时段：订单数 Orders、SKU数 SKU Count、订单数量 Order Qty、验收数量 Received Qty、差异数量 Diff Qty（= 订单数量 − 验收数量）。"
             "数据源为验收单 imchecksum / imchecksumitem，按验收明细 operatedate 归集（含时分秒，按时段半开区间取值），排除 flag=99 作废单；"
             "SKU数 = 订单×SKU 行数。月度统计按品牌分块转置（同 ③~⑧ 页版式）：A 列品牌合并、块间留空白行、指标作行、C~N 为近 12 个月、O 列年度合计；"
             "末块「全品牌小计」取全品牌去重口径。末列环比与 WoW / MoM 汇总行基于「订单数量」。",
             "Five periods: Orders, SKU Count, Order Qty, Received Qty, Diff Qty (= Order Qty - Received Qty). "
             "Source: receiving sheets imchecksum / imchecksumitem, grouped by operatedate (with time part, "
             "half-open period ranges); voided sheets (flag=99) excluded. SKU Count = order x SKU lines. "
             "The monthly block is transposed by brand (same as sheets 3-8): col A merged per brand, one blank "
             "row between blocks, metrics as rows, cols C-N the last 12 months, col O the annual total; the "
             "last block is the all-brand subtotal using de-duplicated figures. The MoM column and the "
             "WoW / MoM summary rows are based on Order Qty."),
            ("③ 零售发货 / 月度统计版式", "3. Retail Shipments / monthly layout",
             "五时段：发货店数、订单数、订单行数、订单数量、实际拣货箱数（黄底加粗）；日期按配货日 Allocate_Date 归集。"
             "月度统计按品牌分块转置：A 列品牌（同一品牌块内纵向合并）、B 列指标为行、C~N 为近 12 个月、O 列为年度合计；各品牌块之间留 1 个空白行；"
             "末块「全品牌小计」取全品牌去重口径（去重类指标不可由品牌块相加得到）。④ 批发 / ⑤ 领用 / ⑥⑦⑧ 退货五页月度统计区统一采用同一版式。",
             "Five periods: Stores, Orders, Order Lines, Order Qty, Picked Cartons (highlighted). Grouped by "
             "allocation date (Allocate_Date). The monthly block is transposed by brand: col A merged per "
             "brand, col B metrics as rows, cols C-N the last 12 months, col O the annual total, one blank "
             "row between brand blocks; the last block is the all-brand subtotal (de-duplicated metrics "
             "cannot be obtained by adding brand blocks). Sheets 4 Wholesale / 5 Requisition / 6-8 Return "
             "use exactly the same monthly layout."),
            ("④ 批发客户发货", "4. Wholesale Shipments",
             "五时段：批发客户数、订单数、订单行数、订单数量、实际拣货箱数（黄底加粗）；日期按配货日 Allocate_Date 归集。"
             "月度统计同 ③ 按品牌分块转置（A 列品牌合并、块间留空白行、末块全品牌小计）。",
             "Five periods: Customers, Orders, Order Lines, Order Qty, Picked Cartons (highlighted); grouped "
             "by allocation date (Allocate_Date). Monthly block as in sheet 3 (col A merged per brand, blank "
             "row between blocks, last block = all-brand subtotal)."),
            ("⑤ 领用部门发货", "5. Requisition",
             "五时段：领用部门数、订单数、订单行数、订单数量、实际拣货箱数（黄底加粗）；日期按配货日 Allocate_Date 归集。"
             "月度统计同 ③ 按品牌分块转置（A 列品牌合并、块间留空白行、末块全品牌小计）。",
             "Five periods: Departments, Orders, Order Lines, Order Qty, Picked Cartons (highlighted); "
             "grouped by allocation date (Allocate_Date). Monthly block as in sheet 3."),
            ("⑥ 退货-门店", "6. Store Return",
             "五时段：退货门店数、订单数、订单行数、退货数量（无「件数环比」列）。"
             "月度统计同 ③ 按品牌分块转置（A 列品牌合并、块间留空白行、末块全品牌小计）。",
             "Five periods: Stores, Orders, Order Lines, Return Qty (no PCS MoM column). Monthly block as "
             "in sheet 3."),
            ("⑦ 退货-批发客户", "7. Wholesale Return",
             "五时段：退货批发客户数、订单数、订单行数、退货数量（无「件数环比」列）。"
             "月度统计同 ③ 按品牌分块转置（A 列品牌合并、块间留空白行、末块全品牌小计）。",
             "Five periods: Wholesale customers, Orders, Order Lines, Return Qty (no PCS MoM column). "
             "Monthly block as in sheet 3."),
            ("⑧ 退货-领回部门", "8. Requisition Return",
             "五时段：领回退回部门数、订单数、订单行数、退货数量（无「件数环比」列）。"
             "月度统计同 ③ 按品牌分块转置（A 列品牌合并、块间留空白行、末块全品牌小计）。",
             "Five periods: Departments, Orders, Order Lines, Return Qty (no PCS MoM column). Monthly "
             "block as in sheet 3."),
            ("⑨ 库存 Inventory", "9. Inventory",
             "按品牌(分类)分行，品牌名称后为商品品项 Sku_Count（按品牌 COUNT(DISTINCT gdid) 去重）；"
             "7 个存货地各含 SKU 数、数量与金额三列，另加合计数量、合计金额列；存货地可扩展（在合计列前插入 3 列即可）。",
             "One row per brand; the brand name is followed by Sku_Count (COUNT(DISTINCT gdid) per brand). "
             "Each of the 7 storage locations has SKU Count / Qty / Amount columns, plus total Qty and total "
             "Amount. Locations are extensible (insert 3 columns before the total column)."),
            ("⑩ 呆滞库存 Slow-moving", "10. Slow-moving stock",
             "按品牌分行，4 档动销天数（≤30 / 31-90 / 91-180 / >180）。表头为两级合并："
             "第一级为库龄档（0-30d / 31-90d / 91-180d / >180d / 合计 / 各档占比%），"
             "第二级为该档的 SKU 数 / 金额 Amt；其后为合计 SKU / 合计金额、各档占比% 与呆滞率。"
             "呆滞率 =（91-180 + >180）÷ 合计 SKU（不再单列商品品项 Sku_Count）。"
             "本页只做品牌汇总；31 天以上商品的逐条明细见 ⑪。"
             "金额 = 库存数量 × 建议零售价（adviceprice）；品牌在商品主数据中无建议零售价时金额显示 - 且不计入合计。",
             "One row per brand, 4 aging buckets (<=30 / 31-90 / 91-180 / >180 days). The header is "
             "two-level merged: the first level is the aging bucket (0-30d / 31-90d / 91-180d / >180d / "
             "Total / Bucket Share%), the second level is SKU count and amount (Amt) for that bucket; "
             "then total SKU / total amount, each bucket share (%) and the slow-moving rate "
             "((91-180 + >180) / total SKU). Sku_Count is no longer listed separately. "
             "This sheet is the brand summary only; item-level detail for items older than 30 days "
             "is on sheet 11. Amount = stock qty x advice price; brands with no advice price in the "
             "item master show - and are excluded from the total."),
            ("⑪ 呆滞库存明细 Slow-moving Detail", "11. Slow-moving detail",
             "31 天以上商品的逐条明细（0-30 天不列出），一张连续表、单一表头，**不按库龄档分段**。"
             "首列「库龄档」标注 31-90d / 91-180d / >180d；排序 = 库龄档升序 → 档内库龄天数倒序 "
             "→ 品牌编码 → 商品编码（最老的在最前）。"
             "列：库龄档、品牌编码/名称、商品编码/名称、条码、单位、库存数量、库龄天数、"
             "最近入库/出库、建议零售价、库存金额。末尾合计行给出 SKU 数（明细行数）、库存数量与库存金额。"
             "金额 = 库存数量 × 建议零售价；无建议零售价的商品金额显示 - 且不计入合计。",
             "Item-level detail for items older than 30 days (the 0-30 bucket is not listed), as one "
             "continuous table with a single header, **not split into bucket sections**. The first "
             "column (Aging Bucket) marks 31-90d / 91-180d / >180d; sorted by bucket ascending, then "
             "aging days descending within a bucket, then brand code and item no (oldest first). "
             "Columns: bucket, brand code/name, item no/name, barcode, unit, qty, aging days, last in/out "
             "date, advice price, stock amount. The total row gives the SKU count (detail rows), on-hand "
             "qty and stock amount. Amount = qty x advice price; items without an advice price show - "
             "and are excluded from the total."),
            ("⑫ 配送差异 Delivery Discrepancy", "12. Delivery Discrepancy",
             "按 Ration_Dif 分三套完整纵向排列：短发 Short（1）/ 超发 Over（2）/ 全部差异 All Variances（1+2，SQL 单独聚合去重指标，与改造前口径一致）；"
             "每套含「品牌 × 五时段」+「月度统计按品牌分块转置」（同 ③ 零售发货页），月度块 A 列标签为「类型·品牌」组合、块间留空白行、末块为该类型全品牌小计；"
             "4 指标：差异门店数、差异订单数、差异行数、差异数量；无「件数环比」列。",
             "Three complete vertical sets by Ration_Dif: Short (1) / Over (2) / All Variances (1+2, "
             "de-duplicated metrics aggregated separately in SQL, same basis as before). Each set has "
             "brand x five periods plus a monthly block transposed by brand (as in sheet 3); the monthly "
             "block labels col A as type + brand, keeps a blank row between blocks and ends with an "
             "all-brand subtotal for that type. Four metrics: stores with variance, orders with variance, "
             "lines with variance, variance qty; no PCS MoM column."),
            ("⑬ 配送差异率 Delivery Discrepancy Rate", "13. Delivery Discrepancy Rate",
             "按「品牌 × 月份」排布（品牌为行、月份为列，取近 12 个自然月），分上下两块："
             "第一块配送数量差异率 QTY_RATE = Σ差异数量 ÷ Σ配送数量 × 1000；"
             "第二块 SKU 差异率 sku_rate = Σ差异行数 ÷ Σ明细行数 × 1000；两者均为千分比（‰，4.17‰ = 0.417%）。"
             "两块各含「合计」列（该品牌近 12 个月整体）与「合计」行（该月全品牌整体），合计按整体重算（Σ分子 ÷ Σ分母），"
             "不是各月或各品牌的简单平均。差异数量 = 短发差异单 + 超发差异单，按 配送单 + 货主 + 商品 关联；"
             "已排除商品 797733。「-」表示该品牌该月没有配送记录。"
             "与 ⑫ 的区别：⑫ 看差异的绝对量（门店数 / 单数 / 行数 / 数量），本页看差异占配送规模的比例，"
             "可跨月份、跨品牌横向比较。",
             "Laid out as brand x month (brands as rows, months as columns, last 12 calendar months), "
             "in two blocks: "
             "(1) delivery qty discrepancy rate QTY_RATE = sum of discrepancy qty / sum of delivered qty "
             "x 1000; (2) SKU discrepancy rate sku_rate = sum of discrepancy lines / sum of detail lines "
             "x 1000. Both are per-mille (‰, 4.17‰ = 0.417%). Each block has a Total column (that brand "
             "over the 12 months) and a Total row (all brands in that month); totals are recomputed on the "
             "aggregate (sum numerator / sum "
             "denominator), not a simple average across months or brands. Discrepancy qty = short-pick + "
             "over-ship documents, linked by delivery no + owner + item; item 797733 is excluded. \"-\" "
             "means the brand had no delivery in that month. Unlike sheet 12, which shows absolute "
             "discrepancy volumes, this sheet shows discrepancy as a share of delivery volume, so months "
             "and brands can be compared on a like-for-like basis."),
            ("⑭ 配送满足率 Fill Rate（件数 + 行口径）", "14. Fill Rate (qty + line basis)",
             "件数口径：分配满足率 = 分配总量 ÷ 订单总量，配送满足率 = 配送总量 ÷ 订单总量；"
             "行口径（2026-11-11 新增）：订单行数、配送满足行数、配送行数满足率 = 满足行数 ÷ 订单行数，"
             "其中「满足行」= 该明细行 Delivery_Qty ≥ Order_Qty（整行足量配送）。合计行按整体重算（不是各行平均）。"
             "口径：仅统计 Flag=100 的正式单据，并剔除 6 个物料品类（Category_No 201/202/103/118/120/507：门店用品、非库存赠品样品、GWP、物料、配件、N2）。",
             "Qty basis: allocation fill rate = allocated / ordered; delivery fill rate = delivered / "
             "ordered. Line basis (added 2026-11-11): order lines, fulfilled lines, line fill rate = "
             "fulfilled lines / order lines, where a line counts as fulfilled when Delivery_Qty >= "
             "Order_Qty. The total row is recomputed on the aggregate, not averaged across rows. Scope: "
             "only Flag=100 documents, excluding 6 material categories (Category_No 201/202/103/118/120/507: "
             "store supplies, non-stock samples, GWP, material, accessories, N2)."),
            ("⑮ 配送满足率分析 Fill Rate Analysis", "15. Fill Rate Analysis",
             "「门店 · 品牌 × 月份」交叉表，值为配送行数满足率%（行口径，2026-11-11 起由件数口径改为行口径）。"
             "月份列与「年度合计」「月均」统一按百分比显示（% 前 2 位小数）。"
             "年度合计 = 窗口内 Σ满足行数 ÷ Σ订单行数（按行数整体重算，不是 12 个月百分比相加）；"
             "月均 = 有数据月份满足率的算术平均（反映「典型月份」水平，与年度合计口径不同）。"
             "「-」表示该月无出库记录（无业务），与「0.00%（有单但一行未足量配送）」不同。",
             "Store + brand x month cross-tab, values = delivery line fill rate % (line basis since "
             "2026-11-11). Month columns, the annual total and the monthly average are all shown as "
             "percentages with 2 decimals. Annual = sum of fulfilled lines / sum of order lines within the "
             "window (recomputed, not a sum of 12 monthly percentages); monthly average = arithmetic mean "
             "of the months with data (a typical-month view, a different basis from the annual figure). "
             "\"-\" means no outbound record in that month, which differs from 0.00% (orders exist but no "
             "line was fully delivered)."),
            ("⑯ 品牌配送满足率分析 Brand Fill Rate Analysis", "16. Brand Fill Rate Analysis",
             "只按「品牌 × 月份」聚合、不拆门店，口径与 ⑮ 相同（配送行数满足率）。"
             "第一部分所有品牌放在同一张表里：品牌为行、月份为列（近 12 个月），单元格 = 满足率%，不分品牌分块、无空白分隔行；「-」表示该月无出库记录。"
             "第二部分为折线图，所有品牌画在同一张图上（X = 月份，Y = 满足率%），便于横向比较品牌间差距。",
             "Aggregated by brand x month only (no store split), same basis as sheet 15. Part 1 puts all "
             "brands in one table: brands as rows, months as columns (last 12 months), cell = fill rate %; "
             "no brand blocks and no blank separator rows; \"-\" means no outbound record in that month. "
             "Part 2 is a line chart with all brands on the same chart (X = month, Y = fill rate %) for easy "
             "comparison across brands."),
            ("⑰ 每周作业监控", "17. Weekly Operations",
             "独立周报页：行 = 周一~周日 + Total，列 = 入库收货 / 入库上架 / 拣货(按行·按件) / 出库 / 考勤；"
             "数据范围固定为上周一~上周日，与日报的「今日/本周/本月」口径无关。"
             "**全部货主合并在同一页**（2026-11-18 合并）：深蓝分区条 = 一个货主，其下为该货主的周一~周日 + Total；"
             "表头只出现一次，冻结 C5，纵向滚动即可比对各货主。"
             "某货主只在部分环节有单时对应列显示 0，属正常。"
             "另有独立周报文件 Weekly_WH_Ops_Report_*.xlsx 单独发邮件，共 6 页："
             "周汇总总览 / 库存 / 呆滞库存 / 配送差异率 / 品牌配送满足率分析 / 每周作业监控（本页）。"
             "Putaway 按上架作业日归集（非收货日），故单日会出现负差异或 >100%，周合计才可比；"
             "Picking 完成率可 >100%（超拣）。考勤三列与 Delivery Complaint 无 WMS 数据源，留空/记 0。",
             "Standalone weekly sheet: rows = Mon-Sun + Total; columns = Inbound Receiving / Putaway / "
             "Picking (lines and pcs) / Outbound / Attendance. The range is fixed to last Monday-Sunday and "
             "is independent of the daily Today/Week/Month periods. All owners share one sheet: a dark-blue "
             "band marks each owner, followed by that owner's Mon-Sun rows + Total; the header appears once and "
             "panes are frozen at C5 so owners can be compared by scrolling. A column shows 0 when the owner "
             "had no activity in that step, which is normal. The same content is also sent as a separate "
             "weekly file Weekly_WH_Ops_Report_*.xlsx by email (6 sheets: Weekly Overview / Inventory / "
             "Slow-moving / Delivery Discrepancy Rate / Brand Fill Rate / Weekly Operations). "
             "Putaway is grouped by the putaway operation "
             "date (not the receiving date), so a single day can show a negative variance or >100%; only the "
             "weekly total is comparable. Picking completion can exceed 100% (over-picking). Attendance and "
             "Delivery Complaint have no WMS source and are left blank / 0."),
            ("口径天数（关键）", "Days basis (key)",
             "本页末尾「口径参数 Inputs」区的两个黄色格 = 本月已进行天数、上月总天数，由程序按报表基准日自动计算；"
             "明细表的「日均」与环比均以这两天数为基准。",
             "The two yellow cells in the Inputs block at the bottom of this sheet are the days elapsed in "
             "the current month and the total days of last month, both computed by the program from the "
             "report date. Daily averages and MoM in the detail sheets use these two numbers."),
            ("日均指标", "Daily averages",
             "各明细表月度区末行「本月日均」= 本月累计 ÷ 本月已进行天数，用于剔除天数差异后的真实节奏对比。",
             "The last row of each monthly block, MTD daily average = month-to-date total / days elapsed this "
             "month, so months can be compared on a like-for-like daily rhythm."),
            ("退货汇总", "Returns summary",
             "总览页将三类退货按品牌加总为退货合计与退货率，一页看清逆向物流压力。",
             "The overview sheet adds the three return types per brand into total returns and return rate, so "
             "reverse-logistics pressure is visible on one page."),
            ("发货箱数", "Picked cartons",
             "五时段发货箱数均为实际拣货录入（黄底加粗），不由订单数量折算；日均箱数 = 本月箱数 ÷ 本月已进行天数。",
             "Picked cartons in all five periods come from actual picking entries (highlighted), not "
             "converted from order qty; daily cartons = MTD cartons / days elapsed this month."),
            ("配色", "Colour coding",
             "蓝=到货 绿=零售 橙=批发 紫=领用 红/深橙/紫红=三类退货，看颜色即知业务渠道；"
             "集装箱跟踪页状态列浅黄=未完成、浅绿=已完成；整行浅红=未完成且验收日期超过 5 天（滞留预警）。",
             "Blue = receiving, green = retail, orange = wholesale, purple = requisition, red / dark orange "
             "/ magenta = the three return types, so colour alone shows the channel. On the container "
             "tracking sheet the status cell is light yellow = inspecting, light green = completed; a light "
             "red row = inspecting with more than 5 days since receipt (aging alert)."),
            ("更新", "Refresh",
             "报表由程序按基准日自动重算，保留黄色合计行与公式，直接覆盖品牌行数据即可；建议更新前备份。",
             "The report is recalculated from the report date by the program. Keep the yellow total rows and "
             "formulas and simply overwrite the brand rows. Back up the file before refreshing."),
        ]

        # 日报工作簿不含周报页时，去掉这一条说明（编号在下面统一重排）
        if not include_weekly:
            guides = [g for g in guides if "每周作业监控" not in str(g[0])]

        def _guide_lines(text: str, width: int) -> int:
            """估算某列在给定列宽下需要的行数（中文按 2 个宽度单位）。"""
            units = sum(2 if ord(ch) > 127 else 1 for ch in str(text))
            return max(1, math.ceil(units / max(width - 2, 8)))

        # 行 2: 表头（5 列：序号 / 主题中英 / 说明中英）
        headers5 = ["序号\nNo.", "主题 Topic（中文）", "Topic (English)",
                    "说明 Description（中文）", "Description (English)"]
        for col, h in enumerate(headers5, start=1):
            cell = ws.cell(row=2, column=col, value=h)
            cell.font = FONT_DASH_BAND
            cell.fill = FILL_DARK_BLUE
            cell.alignment = ALIGN_CENTER
            cell.border = BORDER_BF
        ws.row_dimensions[2].height = 30

        for i, row_data in enumerate(guides, start=3):
            cn_title, en_title, cn_desc, en_desc = row_data
            values = [i - 2, cn_title, en_title, cn_desc, en_desc]
            for col, val in enumerate(values, start=1):
                cell = ws.cell(row=i, column=col, value=val)
                cell.border = BORDER_BF
                if col == 1:
                    cell.font = FONT_DASH_IDX
                    cell.alignment = ALIGN_CENTER
                    cell.fill = FILL_LABEL
                elif col in (2, 3):
                    cell.font = FONT_DASH_LABEL
                    cell.alignment = ALIGN_LEFT
                    cell.fill = FILL_LABEL
                else:
                    cell.font = FONT_DASH_TEXT
                    cell.alignment = ALIGN_LEFT
            # 行高自适应：D 列宽 58、E 列宽 64，取两列所需行数的较大值
            n_lines = max(_guide_lines(cn_desc, 58), _guide_lines(en_desc, 64))
            ws.row_dimensions[i].height = max(30, 15 * n_lines + 4)

        # ================= 口径参数（行号按说明条目数动态计算） =================
        pr = 3 + len(guides) + 1          # 表头 1 行 + 条目 N 行，空一行后放口径参数
        ws.row_dimensions[pr - 1].height = 21.75
        ws.merge_cells(start_row=pr, start_column=1, end_row=pr, end_column=5)
        cell = ws.cell(row=pr, column=1)
        cell.value = "口径参数 Inputs（按报表基准日自动计算，供核对口径）"
        cell.font = FONT_DASH_BAND
        cell.fill = FILL_DARK_BLUE
        cell.alignment = ALIGN_CENTER
        ws.row_dimensions[pr].height = 24

        rd = getattr(self, "report_date", None) or datetime.now()
        cur_days = rd.day
        prev_month_last = rd.replace(day=1) - timedelta(days=1)
        prev_days = monthrange(prev_month_last.year, prev_month_last.month)[1]

        inputs = [
            ("本月已进行天数  Current Month Days", cur_days, "从当月 1 日算到报表基准日的天数"),
            ("上月总天数    Last Month Days", prev_days, "上月整月天数（用于环比与日均基准）"),
        ]
        for i, (label, value, desc) in enumerate(inputs, start=pr + 1):
            # 5 列布局下：A:B 合并放标签（A 列仅 6 宽，单列放不下）、C 列放数值、D:E 合并放说明
            ws.merge_cells(start_row=i, start_column=1, end_row=i, end_column=2)
            a = ws.cell(row=i, column=1, value=label)
            a.font = FONT_DASH_LABEL
            a.alignment = Alignment(horizontal="left", vertical="center")
            a.border = BORDER_BF
            ws.cell(row=i, column=2).border = BORDER_BF

            b = ws.cell(row=i, column=3, value=value)
            b.font = Font(name="微软雅黑", size=10, bold=True, color="C55A11")
            b.fill = FILL_INPUT
            b.alignment = ALIGN_CENTER
            b.number_format = "#,##0"
            b.border = BORDER_BF

            ws.merge_cells(start_row=i, start_column=4, end_row=i, end_column=5)
            c = ws.cell(row=i, column=4, value=desc)
            c.font = FONT_DASH_TEXT
            c.alignment = ALIGN_LEFT
            c.border = BORDER_BF
            ws.cell(row=i, column=5).border = BORDER_BF
            ws.row_dimensions[i].height = 25.5

        for r in range(pr + 3, pr + 6):
            ws.row_dimensions[r].height = 15

        # 列宽（对齐设计稿）
        ws.column_dimensions["A"].width = 6
        ws.column_dimensions["B"].width = 30
        ws.column_dimensions["C"].width = 34
        ws.column_dimensions["D"].width = 58
        ws.column_dimensions["E"].width = 64

    # ============================================================
    # Sheet 2: 汇总总览 Overview
    # ============================================================
    # 明细页名称（跨表引用用）
    SH_CONTAINER = "2 收货 Receiving"
    SH_RETAIL = "3 零售发货 Retail"
    SH_WHOLESALE = "4 批发客户发货 Wholesale"
    SH_REQUISITION = "5 领用部门 Requisition"
    SH_RET_STORE = "6 退货(门店) Store Return"
    SH_RET_WHOLESALE = "7 退货(批发) Wholesale Return"
    SH_RET_DEPT = "8 退货(部门) Requisition Return"

    def _ov_ref(self, sheet_name: str, metric_key: str, period_key: str,
                row: Optional[int] = None) -> Optional[str]:
        """拼一个跨表单元格引用；布局未知时返回 None"""
        meta = self._sheet_meta.get(sheet_name)
        if not meta:
            return None
        ps = meta.get("period_start") or {}
        keys = meta.get("metrics") or []
        if period_key not in ps or metric_key not in keys:
            return None
        col = ps[period_key] + keys.index(metric_key)
        r = row if row is not None else meta.get("total_row")
        if not r:
            return None
        return f"'{sheet_name}'!{get_column_letter(col)}{r}"

    def add_overview_sheet(self, data: Optional[Dict] = None):
        """
        添加汇总总览 Sheet（版式对齐 Warehouse_Operations_Dashboard_v89）

        数值全部为跨表公式，引用各明细页的「合计」行 / 品牌行，
        明细数据变化后总览自动跟随，无需重新计算。
        data 参数保留仅为兼容旧调用。
        """
        ws = self.wb.create_sheet("汇总总览 Overview")

        # ================= 行 1~2: 标题 =================
        ws.merge_cells("A1:H2")
        cell = ws["A1"]
        cell.value = "运营汇总总览  Operations Overview（按品牌 · 五时段）"
        cell.font = FONT_DASH_TITLE
        cell.fill = FILL_DARK_BLUE
        cell.alignment = ALIGN_CENTER
        ws.row_dimensions[1].height = 27.75
        ws.row_dimensions[2].height = 13.5
        ws.row_dimensions[3].height = 15

        def _sum(*refs) -> str:
            valid = [r for r in refs if r]
            if not valid:
                return 0
            if len(valid) == 1:
                return "=" + valid[0]
            return "=SUM(" + ",".join(valid) + ")"

        # ================= 分区定义 =================
        sections = [
            ("① 收货  RECEIVING", [
                ("本月订单数  MTD Orders",
                 _sum(self._ov_ref(self.SH_CONTAINER, "Order_Cnt", "this_month"))),
                ("上月订单数  Last Month Orders",
                 _sum(self._ov_ref(self.SH_CONTAINER, "Order_Cnt", "last_month"))),
                ("本月验收数量  MTD Received Qty",
                 _sum(self._ov_ref(self.SH_CONTAINER, "Receive_Qty", "this_month"))),
                ("上月验收数量  Last Month Received Qty",
                 _sum(self._ov_ref(self.SH_CONTAINER, "Receive_Qty", "last_month"))),
            ]),
            ("② 零售发货  RETAIL SHIPMENTS", [
                ("本月店数  MTD Stores",
                 _sum(self._ov_ref(self.SH_RETAIL, "store_cnt", "this_month"))),
                ("本月订单  MTD Orders",
                 _sum(self._ov_ref(self.SH_RETAIL, "order_cnt", "this_month"))),
                ("本月行数  MTD Order Lines",
                 _sum(self._ov_ref(self.SH_RETAIL, "line_cnt", "this_month"))),
                ("本月数量  MTD Qty",
                 _sum(self._ov_ref(self.SH_RETAIL, "qty", "this_month"))),
                ("本月物流箱数  MTD Logistics CTN",
                 _sum(self._ov_ref(self.SH_RETAIL, "pick_ctn", "this_month"))),
            ]),
            ("③ 批发客户发货  WHOLESALE SHIPMENTS", [
                ("本月客户数  MTD Customers",
                 _sum(self._ov_ref(self.SH_WHOLESALE, "customer_cnt", "this_month"))),
                ("本月订单  MTD Orders",
                 _sum(self._ov_ref(self.SH_WHOLESALE, "order_cnt", "this_month"))),
                ("本月行数  MTD Order Lines",
                 _sum(self._ov_ref(self.SH_WHOLESALE, "line_cnt", "this_month"))),
                ("本月数量  MTD Qty",
                 _sum(self._ov_ref(self.SH_WHOLESALE, "qty", "this_month"))),
                ("本月发货箱数  MTD Shipments CTN",
                 _sum(self._ov_ref(self.SH_WHOLESALE, "pick_ctn", "this_month"))),
            ]),
            ("④ 领用部门  REQUISITION", [
                ("本月部门数  MTD Depts",
                 _sum(self._ov_ref(self.SH_REQUISITION, "dept_cnt", "this_month"))),
                ("本月订单  MTD Orders",
                 _sum(self._ov_ref(self.SH_REQUISITION, "order_cnt", "this_month"))),
                ("本月行数  MTD Order Lines",
                 _sum(self._ov_ref(self.SH_REQUISITION, "line_cnt", "this_month"))),
                ("本月数量  MTD Qty",
                 _sum(self._ov_ref(self.SH_REQUISITION, "qty", "this_month"))),
                ("本月发货箱数  MTD Shipments CTN",
                 _sum(self._ov_ref(self.SH_REQUISITION, "pick_ctn", "this_month"))),
            ]),
            ("⑤ 退货合计  RETURNS TOTAL", [
                ("本月退货门店数  MTD Return Stores",
                 _sum(self._ov_ref(self.SH_RET_STORE, "store_cnt", "this_month"))),
                ("本月退货批发客户数  MTD Return Wholesale Cust",
                 _sum(self._ov_ref(self.SH_RET_WHOLESALE, "customer_cnt", "this_month"))),
                ("本月领回部门数  MTD Return Depts",
                 _sum(self._ov_ref(self.SH_RET_DEPT, "dept_cnt", "this_month"))),
                ("本月退货订单  MTD Return Orders",
                 _sum(self._ov_ref(self.SH_RET_STORE, "order_cnt", "this_month"),
                      self._ov_ref(self.SH_RET_WHOLESALE, "order_cnt", "this_month"),
                      self._ov_ref(self.SH_RET_DEPT, "order_cnt", "this_month"))),
                ("本月退货数量  MTD Return Qty",
                 _sum(self._ov_ref(self.SH_RET_STORE, "qty", "this_month"),
                      self._ov_ref(self.SH_RET_WHOLESALE, "qty", "this_month"),
                      self._ov_ref(self.SH_RET_DEPT, "qty", "this_month"))),
            ]),
        ]

        row = 4
        for band, items in sections:
            # 分区条
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
            cell = ws.cell(row=row, column=1, value=band)
            cell.font = FONT_DASH_BAND
            cell.fill = FILL_DARK_BLUE
            cell.alignment = Alignment(horizontal="left", vertical="center")
            ws.row_dimensions[row].height = 19.5
            row += 1

            for label, value in items:
                a = ws.cell(row=row, column=1, value=label)
                a.font = FONT_DASH_LABEL
                a.fill = FILL_OV_LABEL
                a.alignment = Alignment(horizontal="left", vertical="center")
                a.border = BORDER_BF

                b = ws.cell(row=row, column=2, value=value)
                b.font = FONT_DASH_VAL
                b.fill = FILL_WHITE
                b.alignment = Alignment(horizontal="right", vertical="center")
                b.number_format = "#,##0"
                b.border = BORDER_BF
                ws.row_dimensions[row].height = 16.5
                row += 1

            # 分区之间的空行
            ws.row_dimensions[row].height = 15
            row += 1

        # ================= ⑥ 按品牌汇总 =================
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
        cell = ws.cell(row=row, column=1, value="⑥ 按品牌汇总  BY BRAND SUMMARY")
        cell.font = FONT_DASH_BAND
        cell.fill = FILL_DARK_BLUE
        cell.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[row].height = 19.5
        row += 1

        headers = [
            "品牌 / Brand",
            "零售数量\nRetail Qty",
            "批发数量\nWholesale Qty",
            "领用数量\nRequisition Qty",
            "出库合计\nOutbound Total",
            "退货合计\nReturns Total",
            "净出库\nNet Outbound",
            "退货率\nReturn Rate",
        ]
        hdr_row = row
        for c, h in enumerate(headers, start=1):
            cell = ws.cell(row=hdr_row, column=c, value=h)
            cell.font = FONT_DASH_HDR
            cell.fill = FILL_SECTION_HDR
            cell.alignment = ALIGN_CENTER
            cell.border = BORDER_BF
        ws.row_dimensions[hdr_row].height = 30
        row += 1

        # 品牌顺序：各明细页品牌并集，按品牌编码升序，未分类固定最后
        brand_set: List[str] = []
        for sn in (self.SH_RETAIL, self.SH_WHOLESALE, self.SH_REQUISITION,
                   self.SH_RET_STORE, self.SH_RET_WHOLESALE, self.SH_RET_DEPT):
            for label in (self._sheet_meta.get(sn, {}).get("brand_rows") or {}):
                if label not in brand_set:
                    brand_set.append(label)

        def _brand_sort(label: str):
            if label.startswith("未分类"):
                return (1, 0, "")
            m = re.match(r"^(\d+)", label)
            return (0, int(m.group(1)), label) if m else (0, 10 ** 9, label)

        brand_order = sorted(brand_set, key=_brand_sort)

        first_brand_row = row
        for idx, label in enumerate(brand_order):
            fill = FILL_WHITE if idx % 2 == 0 else FILL_ALT

            def _brand_ref(sn, key):
                br = (self._sheet_meta.get(sn, {}).get("brand_rows") or {}).get(label)
                return self._ov_ref(sn, key, "this_month", row=br) if br else None

            retail_ref = _brand_ref(self.SH_RETAIL, "qty")
            whole_ref = _brand_ref(self.SH_WHOLESALE, "qty")
            req_ref = _brand_ref(self.SH_REQUISITION, "qty")
            ret_refs = [_brand_ref(self.SH_RET_STORE, "qty"),
                        _brand_ref(self.SH_RET_WHOLESALE, "qty"),
                        _brand_ref(self.SH_RET_DEPT, "qty")]

            a = ws.cell(row=row, column=1, value=label)
            a.font = FONT_DASH_LABEL
            a.fill = fill
            a.alignment = Alignment(horizontal="left", vertical="center")
            a.border = BORDER_BF

            values = [
                _sum(retail_ref) if retail_ref else 0,
                _sum(whole_ref) if whole_ref else 0,
                _sum(req_ref) if req_ref else 0,
                f"=SUM(B{row}:D{row})",
                _sum(*ret_refs),
                f"=E{row}-F{row}",
                f"=IF(E{row}=0,0,F{row}/E{row})",
            ]
            for c, v in enumerate(values, start=2):
                cell = ws.cell(row=row, column=c, value=v)
                cell.font = FONT_DASH_VAL
                cell.fill = fill
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "0.000%" if c == 8 else "#,##0"
                cell.border = BORDER_BF
            ws.row_dimensions[row].height = 16.5
            row += 1

        last_brand_row = row - 1

        # 合计行
        if last_brand_row >= first_brand_row:
            tot = ws.cell(row=row, column=1, value="合计  TOTAL")
            tot.font = FONT_DASH_VAL_TOTAL
            tot.fill = FILL_OV_TOTAL
            tot.alignment = Alignment(horizontal="left", vertical="center")
            tot.border = BORDER_BF
            for c in range(2, 9):
                col_l = get_column_letter(c)
                if c == 8:
                    formula = f"=IF(E{row}=0,0,F{row}/E{row})"
                else:
                    formula = f"=SUM({col_l}{first_brand_row}:{col_l}{last_brand_row})"
                cell = ws.cell(row=row, column=c, value=formula)
                cell.font = FONT_DASH_VAL_TOTAL_WIN
                cell.fill = FILL_OV_TOTAL
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "0.000%" if c == 8 else "#,##0"
                cell.border = BORDER_BF
            ws.row_dimensions[row].height = 18

        # 列宽
        ws.column_dimensions["A"].width = 26
        for c in range(2, 8):
            ws.column_dimensions[get_column_letter(c)].width = 15
        ws.column_dimensions["H"].width = 13

    # ============================================================
    # 通用品牌维度 Sheet 生成器
    # ============================================================
    # 五时段定义: (key, 表头标签, 表头底色)
    PERIOD_DEFS = [
        ("today",      "今日 Today",      COLOR_TODAY),
        ("this_week",  "本周 This Week",  COLOR_THIS_WEEK),
        ("last_week",  "上周 Last Week",  COLOR_LAST_WEEK),
        ("this_month", "本月 MTD",        COLOR_THIS_MONTH),
        ("last_month", "上月 Last Month", COLOR_LAST_MONTH),
    ]

    @staticmethod
    def _brand_label(code, name: str) -> str:
        """品牌显示名：编码 + 名称"""
        if code == -1:
            return "未分类 Unclassified"
        code_str = "" if code is None else str(code).strip()
        name = (name or "").strip()
        if code_str and name:
            return f"{code_str} {name}"
        return code_str or name or "—"

    def _render_monthly_transposed_by_brand(
        self,
        ws,
        title_row: int,
        last_col: int,
        metrics: List[Dict[str, str]],
        empty_cols: set,
        monthly_rows: List[Dict[str, Any]],
        by_brand_rows: List[Dict[str, Any]],
        label_prefix: str = "",
    ) -> int:
        """
        品牌周期类页（② 收货 ~ ⑧ 退货部门）共用：月度统计区「按品牌分块 + 转置」。

        结构（对齐设计稿转置样式）:
            每个品牌一个独立小表，块顺序按品牌编码升序（-1 未分类置末），
            块内月份按时间升序。品牌作为 A 列放在「月份 Month」前面，
            同一品牌块内 10 行指标行的 A 列纵向合并为一个单元格：
                A 列 = 品牌 Brand（同块相同品牌合并，表头浅蓝）
                B 列 = 指标名（原始指标 + 日均指标）
                C~N 列 = 近 12 个月
                O 列 = 年度合计 Annual
            各品牌块之间留 1 个空白行；最后追加「全品牌小计」块，
            固定取 monthly_12m 去重口径：店数/订单数是品牌内
            COUNT(DISTINCT ...)，品牌行相加会重复计数。

        配色（完全对齐设计稿）:
            表头行浅蓝、A 列品牌浅蓝、B 列指标名更浅蓝、数据区白底、
            最右「年度合计 Annual」整列浅黄加粗；
            不再有深蓝分区条、整行小计黄底或实际拣货箱数黄底高亮。

        label_prefix: 月度转置块 A 列标签前缀（如「短发 Short」），用于
                      「12 配送差异」在同一页区分不同差异类型；默认空串，其它页不变。
        Returns: 渲染结束行号，供同一 worksheet 纵向排多套时计算下一套起始行。
        """
        fill_header = PatternFill(start_color=COLOR_HEADER_BG,
                                  end_color=COLOR_HEADER_BG, fill_type="solid")
        fill_label = PatternFill(start_color=COLOR_SUBHEADER_BG,
                                 end_color=COLOR_SUBHEADER_BG, fill_type="solid")
        fill_total = PatternFill(start_color=COLOR_TOTAL_BG,
                                 end_color=COLOR_TOTAL_BG, fill_type="solid")

        # ---- 月份列：近 12 个月，时间升序 ----
        ref_date = getattr(self, "report_date", None) or datetime.now()
        months: List[str] = []
        y_, m_ = ref_date.year, ref_date.month
        for _ in range(12):
            months.append(f"{y_}-{m_:02d}")
            m_ -= 1
            if m_ == 0:
                m_ = 12
                y_ -= 1
        months.reverse()

        def _month_days(ms: str):
            # 当月按已过天数算日均，历史月份按自然月天数
            try:
                y, mo = int(ms[:4]), int(ms[5:7])
                if (y, mo) == (ref_date.year, ref_date.month):
                    return ref_date.day
                return monthrange(y, mo)[1]
            except (ValueError, IndexError):
                return None

        days_by_month = {ms: _month_days(ms) for ms in months}
        # 品牌不单独占行，改为 A 列放在「月份」前面；指标名列由 A 右移到 B。
        month_start_col = 3                   # C：A=品牌 / B=指标名·月份
        month_end_col = 2 + len(months)       # N
        annual_col = month_end_col + 1        # O

        # ---- 数据归集：brand_month[brand_code][month] = {metric: value} ----
        brand_month: Dict[Any, Dict[str, Dict[str, float]]] = {}
        brand_names: Dict[Any, str] = {}
        for r in by_brand_rows:
            ms = str(r.get("month") or "")
            code = r.get("brand_code")
            if code is None:
                code = -1
            nm = str(r.get("brand_name") or "").strip()
            if nm:
                brand_names.setdefault(code, nm)
            slot = brand_month.setdefault(code, {}).setdefault(ms, {})
            for m in metrics:
                k = m["key"]
                if k in empty_cols:
                    continue
                v = r.get(k)
                if v is None:
                    continue
                try:
                    slot[k] = slot.get(k, 0.0) + float(v)
                except (TypeError, ValueError):
                    continue

        # 全品牌小计固定取 monthly_12m（跨品牌去重口径正确）
        total_by_month = {str(r.get("month") or ""): r for r in monthly_rows}

        def _sort_key(c):
            return (1, "", "") if c == -1 else (0, str(type(c).__name__), str(c))

        def _num(v):
            try:
                return float(v) if v is not None else 0.0
            except (TypeError, ValueError):
                return 0.0

        # ---- 块定义：(块标题, 取值函数)；按品牌编码升序 ----
        blocks = []
        for code in sorted(brand_month.keys(), key=_sort_key):
            base_label = self._brand_label(code, brand_names.get(code, ""))
            label = f"{label_prefix}·{base_label}" if label_prefix else base_label
            bmap = brand_month[code]
            blocks.append((label,
                           lambda ms, k, bm=bmap: _num((bm.get(ms) or {}).get(k))))
        subtotal_label = ("全品牌小计 All Brands Subtotal" if not label_prefix
                          else f"{label_prefix}·全品牌小计 All Brands Subtotal")
        blocks.append((subtotal_label,
                       lambda ms, k: _num((total_by_month.get(ms) or {}).get(k))))

        # ---- 月度统计区标题 ----
        ws.merge_cells(start_row=title_row, start_column=1,
                       end_row=title_row, end_column=last_col)
        band = f"{label_prefix} · " if label_prefix else ""
        cell = ws.cell(row=title_row, column=1,
                       value=f"月度统计 Monthly Statistics（{band}近 12 个月 · 按品牌分组 · 转置）")
        cell.font = Font(name="微软雅黑", size=11, bold=True)
        cell.alignment = ALIGN_LEFT

        # ---- 逐块渲染 ----
        row = title_row + 1
        for block_label, getter in blocks:
            # 品牌作为 A 列放在「月份」左边；同块 10 行指标行的品牌名相同，
            # 渲染完统一纵向合并 A 列，避免重复文字、便于阅读。
            # 表头行：A=品牌 / B=月份 / C~N=12 个月 / O=年度合计
            hrow = row
            bhead = ws.cell(row=hrow, column=1, value="品牌\nBrand")
            bhead.font = FONT_HEADER
            bhead.alignment = ALIGN_CENTER
            bhead.fill = fill_header
            bhead.border = THIN_BORDER
            head = ws.cell(row=hrow, column=2, value="月份\nMonth")
            head.font = FONT_HEADER
            head.alignment = ALIGN_CENTER
            head.fill = fill_header
            head.border = THIN_BORDER
            for i, ms in enumerate(months):
                c = ws.cell(row=hrow, column=month_start_col + i, value=ms)
                c.font = FONT_HEADER
                c.alignment = ALIGN_CENTER
                c.fill = fill_header
                c.border = THIN_BORDER
            a_head = ws.cell(row=hrow, column=annual_col, value="年度合计\nAnnual")
            a_head.font = FONT_HEADER
            a_head.alignment = ALIGN_CENTER
            a_head.fill = fill_total
            a_head.border = THIN_BORDER
            ws.row_dimensions[hrow].height = 28
            row += 1

            # 指标行：先 num_metrics 个原始指标，再 num_metrics 个日均指标
            row_defs = [(m, False) for m in metrics] + [(m, True) for m in metrics]
            first_data_row = row
            for m, is_daily in row_defs:
                k = m["key"]
                label = ("日均" + m["label"].split("\n")[0]) if is_daily else m["label"]
                # A 列品牌：先逐行写同值 + 样式，块末再纵向合并（合并区内部样式得以保留）
                bc = ws.cell(row=row, column=1, value=block_label)
                bc.font = FONT_HEADER
                bc.alignment = ALIGN_CENTER
                bc.fill = fill_header
                bc.border = THIN_BORDER
                lc = ws.cell(row=row, column=2, value=label)
                lc.font = FONT_HEADER
                lc.alignment = ALIGN_LEFT
                lc.fill = fill_label
                lc.border = THIN_BORDER

                for i, ms in enumerate(months):
                    col = month_start_col + i
                    c = ws.cell(row=row, column=col)
                    if k in empty_cols:
                        val = None
                    else:
                        val = getter(ms, k)
                        if is_daily:
                            d = days_by_month.get(ms)
                            val = (val / d) if d else None
                    c.value = val
                    c.font = FONT_DATA
                    c.alignment = ALIGN_CENTER
                    c.border = THIN_BORDER
                    c.number_format = "#,##0.0" if is_daily else "#,##0"

                # 年度合计列：12 个月求和
                ac = ws.cell(row=row, column=annual_col)
                b_l = get_column_letter(month_start_col)
                e_l = get_column_letter(month_end_col)
                ac.value = f"=SUM({b_l}{row}:{e_l}{row})"
                ac.font = FONT_TOTAL
                ac.alignment = ALIGN_CENTER
                ac.fill = fill_total
                ac.border = THIN_BORDER
                ac.number_format = "#,##0.0" if is_daily else "#,##0"
                row += 1

            # 同一品牌块内 A 列品牌名相同 → 纵向合并为一个单元格
            last_data_row = row - 1
            if last_data_row > first_data_row:
                ws.merge_cells(start_row=first_data_row, start_column=1,
                               end_row=last_data_row, end_column=1)
                # 合并区内部单元格仍显式带同款样式：部分预览器 / WPS 会读内部格样式，
                # 只靠左上角着色时可能显示白底。
                for rr in range(first_data_row + 1, last_data_row + 1):
                    ic = ws.cell(row=rr, column=1)
                    ic.font = FONT_HEADER
                    ic.alignment = ALIGN_CENTER
                    ic.fill = fill_header
                    ic.border = THIN_BORDER

            # 各品牌块之间留 1 个完全空白行（不写任何单元格），做视觉分隔。
            row += 1

        # 返回最后一个有内容的行号；末块之后 row 停在空白行上，故减 1。
        return row - 1

    def add_brand_period_sheet(
        self,
        sheet_name: str,
        title: str,
        subtitle: str,
        metrics: List[Dict[str, str]],
        subtitle_en: str = "",
        data: Optional[Dict[str, List[Dict]]] = None,
        empty_columns: Optional[List[str]] = None,
        show_mom: bool = True,
        monthly_by_brand: bool = False,
        mom_metric_key: str = "qty",
        mom_header: str = "件数环比\nPCS MoM %",
        target_ws=None,
        row_offset: int = 0,
        block_label_prefix: str = "",
        record_meta: bool = True,
        set_layout: bool = True,
    ):
        """
        生成「品牌 × 五时段」+「近 12 个月」报表

        Args:
            metrics: 指标定义 [{"key": "qty", "label": "订单数量\\nQty"}, ...]
            subtitle_en: 英文副标题，与 subtitle 逐句对应。非空时在中文副标题下方
                      再渲染一行（同底色、左对齐），表头与数据整体下移 1 行；
                      留空则版式与旧版完全一致（不插行）。
            data: {query_name: [rows]}，其中
                  brand_period = 长表（period / brand_code / brand_name / 各指标）
                  monthly_12m  = 按月汇总（month / 各指标）
                  也兼容直接传行列表（按「今日」处理）
            empty_columns: 需留空的指标 key
            show_mom: 是否在最右侧输出「件数环比 PCS MoM %」列。
                      退货类（门店/批发/部门）与配送差异 Sheet 不需要该列，传 False。
            monthly_by_brand: 月度统计区是否按品牌分块并转置（目前「2 收货」~「8 退货(部门) Requisition Return」共 7 页开启）。
                      开启后需同时提供 monthly_12m_by_brand 查询：每个品牌一个独立小表，
                      A 列 = 品牌（同块相同品牌纵向合并）、B 列 = 指标 + 日均指标、
                      C~N 列 = 12 个月、O 列 = 年度合计；各品牌块之间留 1 个空白行，
                      末尾追加全品牌小计块。
                      未提供该查询结果时自动回退为原「每月 1 行」长表布局，不影响其它 Sheet。
            mom_metric_key: 环比列与 WoW/MoM 汇总行所基于的指标 key，
                      默认 qty；② 收货改用 Po_Qty（订单数量）。
            mom_header: 最右侧环比列表头，默认「件数环比 PCS MoM %」；
                      ② 收货改为「订单数量环比 Qty MoM %」。
            target_ws / row_offset: 传入已有 worksheet 并从指定行偏移开始渲染，
                      用于「12 配送差异」在同一页纵向排多套；默认 None / 0 时行为不变。
            block_label_prefix: 月度转置块 A 列标签前缀，默认空串。
            record_meta / set_layout: 是否写 _sheet_meta / 设置列宽冻结，默认 True。
        """
        ws = target_ws if target_ws is not None else self.wb.create_sheet(sheet_name)
        ro = row_offset
        # 副标题行：中文必有一行；subtitle_en 非空时其下再插一行英文，后续整体下移 1 行。
        has_en = bool(str(subtitle_en or "").strip())
        shift = 1 if has_en else 0
        r1, r2, r2e = 1 + ro, 2 + ro, 3 + ro
        r3, r4 = 3 + ro + shift, 4 + ro + shift      # 一级表头 / 二级表头
        empty_cols = set(empty_columns or [])
        num_metrics = len(metrics)
        period_defs = self.PERIOD_DEFS
        n_period = len(period_defs)

        period_rows = self._extract_rows(data, "brand_period")
        monthly_rows = self._extract_rows(data, "monthly_12m")

        # ================= 品牌 × 时段 聚合 =================
        # brands = {brand_code: {"name": 名称, "periods": {period: {metric: value}}}}
        brands: Dict[Any, Dict[str, Any]] = {}
        for r in period_rows:
            code = r.get("brand_code")
            if code is None:
                code = -1
            p_key = str(r.get("period") or "today").strip().lower()
            info = brands.setdefault(code, {"name": "", "periods": {}})
            nm = str(r.get("brand_name") or "").strip()
            if nm:
                info["name"] = nm
            bucket = info["periods"].setdefault(p_key, {})
            for m in metrics:
                k = m["key"]
                if k in empty_cols:
                    continue
                v = r.get(k)
                if v is None:
                    continue
                try:
                    v = float(v)
                except (TypeError, ValueError):
                    continue
                bucket[k] = bucket.get(k, 0.0) + v

        # 品牌排序：未分类(-1) 固定放最后
        def _sort_key(c):
            return (1, "", "") if c == -1 else (0, str(type(c).__name__), str(c))

        brand_codes = sorted(brands.keys(), key=_sort_key)

        # ================= 列布局 =================
        # A=品牌, 之后每时段 num_metrics 列；show_mom 时最后再加 1 列 MoM 环比
        data_last_col = 1 + num_metrics * n_period
        mom_col = data_last_col + 1 if show_mom else None
        last_col = mom_col if show_mom else data_last_col

        period_start: Dict[str, int] = {}
        c = 2
        for p_key, _label, _color in period_defs:
            period_start[p_key] = c
            c += num_metrics

        qty_idx = next((i for i, m in enumerate(metrics) if m["key"] == mom_metric_key), None)
        tm_col = period_start["this_month"] + qty_idx if qty_idx is not None else None
        lm_col = period_start["last_month"] + qty_idx if qty_idx is not None else None

        # ================= 行 1: 标题 =================
        ws.merge_cells(start_row=r1, start_column=1, end_row=r1, end_column=last_col)
        ws.cell(row=r1, column=1, value=title)
        ws.cell(row=r1, column=1).font = FONT_TITLE
        ws.cell(row=r1, column=1).fill = PatternFill(
            start_color=COLOR_TITLE_BG, end_color=COLOR_TITLE_BG, fill_type="solid")
        ws.cell(row=r1, column=1).alignment = ALIGN_CENTER
        ws.row_dimensions[r1].height = 25

        # ================= 行 2: 副标题 =================
        ws.merge_cells(start_row=r2, start_column=1, end_row=r2, end_column=last_col)
        ws.cell(row=r2, column=1, value=subtitle)
        ws.cell(row=r2, column=1).font = FONT_SMALL
        ws.cell(row=r2, column=1).alignment = ALIGN_LEFT
        ws.cell(row=r2, column=1).fill = PatternFill(
            start_color=COLOR_GUIDE_BG, end_color=COLOR_GUIDE_BG, fill_type="solid")
        ws.row_dimensions[r2].height = 20

        # ================= 行 3: 英文副标题（可选） =================
        if has_en:
            ws.merge_cells(start_row=r2e, start_column=1, end_row=r2e, end_column=last_col)
            cell = ws.cell(row=r2e, column=1, value=subtitle_en)
            cell.font = FONT_SMALL
            cell.alignment = ALIGN_LEFT
            cell.fill = PatternFill(
                start_color=COLOR_GUIDE_BG, end_color=COLOR_GUIDE_BG, fill_type="solid")
            ws.row_dimensions[r2e].height = 20

        # ================= 行 4: 一级表头（时段） =================
        ws.merge_cells(start_row=r3, start_column=1, end_row=r4, end_column=1)
        h = ws.cell(row=r3, column=1, value="品牌\nBrand")
        h.font = FONT_HEADER
        h.alignment = ALIGN_CENTER
        h.fill = PatternFill(start_color=COLOR_HEADER_BG, end_color=COLOR_HEADER_BG, fill_type="solid")
        h.border = THIN_BORDER

        for p_key, p_label, p_color in period_defs:
            s_col = period_start[p_key]
            e_col = s_col + num_metrics - 1
            if e_col > s_col:
                ws.merge_cells(start_row=r3, start_column=s_col, end_row=r3, end_column=e_col)
            cell = ws.cell(row=r3, column=s_col, value=p_label)
            cell.font = FONT_HEADER
            cell.alignment = ALIGN_CENTER
            cell.fill = PatternFill(start_color=p_color, end_color=p_color, fill_type="solid")
            cell.border = THIN_BORDER
            # 合并区域其余单元格补边框
            for cc in range(s_col, e_col + 1):
                ws.cell(row=r3, column=cc).border = THIN_BORDER
                ws.cell(row=r3, column=cc).fill = PatternFill(
                    start_color=p_color, end_color=p_color, fill_type="solid")

        if show_mom:
            ws.merge_cells(start_row=r3, start_column=mom_col, end_row=r4, end_column=mom_col)
            cell = ws.cell(row=r3, column=mom_col, value=mom_header)
            cell.font = FONT_HEADER
            cell.alignment = ALIGN_CENTER
            cell.fill = PatternFill(start_color=COLOR_HEADER_BG, end_color=COLOR_HEADER_BG, fill_type="solid")
            cell.border = THIN_BORDER

        # ================= 行 5: 二级表头（指标） =================
        for p_key, _label, _color in period_defs:
            for i, m in enumerate(metrics):
                cell = ws.cell(row=r4, column=period_start[p_key] + i, value=m["label"])
                cell.font = FONT_HEADER
                cell.alignment = ALIGN_CENTER
                cell.fill = PatternFill(
                    start_color=COLOR_SUBHEADER_BG, end_color=COLOR_SUBHEADER_BG, fill_type="solid")
                cell.border = THIN_BORDER

        # ================= 行 6+: 数据行 =================
        data_start_row = 5 + ro + shift
        row = data_start_row
        brand_rows: Dict[str, int] = {}
        for code in brand_codes:
            info = brands[code]
            label = self._brand_label(code, info["name"])
            brand_rows[label] = row
            cell = ws.cell(row=row, column=1, value=label)
            cell.font = FONT_DATA
            cell.alignment = ALIGN_CENTER
            cell.border = THIN_BORDER

            for p_key, _label, _color in period_defs:
                pdata = info["periods"].get(p_key, {})
                for i, m in enumerate(metrics):
                    k = m["key"]
                    col = period_start[p_key] + i
                    cell = ws.cell(row=row, column=col)
                    if k not in empty_cols:
                        # 无数据的单元格统一写 0，不保留空白
                        try:
                            cell.value = float(pdata[k]) if k in pdata else 0
                        except (TypeError, ValueError):
                            cell.value = 0
                        cell.number_format = "#,##0"
                    if k == "pick_ctn":
                        # 实际拣货箱数：黄底加粗，与实际拣货录入区分
                        cell.font = FONT_HIGHLIGHT
                        cell.fill = PatternFill(
                            start_color=COLOR_HIGHLIGHT_BG,
                            end_color=COLOR_HIGHLIGHT_BG,
                            fill_type="solid")
                    else:
                        cell.font = FONT_DATA
                    cell.alignment = ALIGN_CENTER
                    cell.border = THIN_BORDER

            # MoM 环比（退货类 Sheet 不输出该列）
            if show_mom:
                cell = ws.cell(row=row, column=mom_col)
                if tm_col and lm_col:
                    tm_l = get_column_letter(tm_col)
                    lm_l = get_column_letter(lm_col)
                    cell.value = f'=IFERROR(({tm_l}{row}-{lm_l}{row})/{lm_l}{row},"")'
                cell.number_format = "0.00%"
                cell.font = FONT_DATA
                cell.alignment = ALIGN_CENTER
                cell.border = THIN_BORDER

            row += 1

        if not brand_codes:
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=last_col)
            cell = ws.cell(row=row, column=1, value="本期无数据（No data for the selected date）")
            cell.font = FONT_DATA
            cell.alignment = ALIGN_CENTER
            cell.border = THIN_BORDER
            row += 1

        # ================= 合计行 =================
        total_row = row
        ws.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=1)
        cell = ws.cell(row=total_row, column=1, value="合计 Total")
        cell.font = FONT_TOTAL
        cell.alignment = ALIGN_CENTER
        cell.fill = PatternFill(start_color=COLOR_TOTAL_BG, end_color=COLOR_TOTAL_BG, fill_type="solid")
        cell.border = THIN_BORDER

        last_data_row = total_row - 1
        for col in range(2, last_col + 1):
            cell = ws.cell(row=total_row, column=col)
            cell.font = FONT_TOTAL
            cell.alignment = ALIGN_CENTER
            cell.fill = PatternFill(start_color=COLOR_TOTAL_BG, end_color=COLOR_TOTAL_BG, fill_type="solid")
            cell.border = THIN_BORDER
            if show_mom and col == mom_col:
                if tm_col and lm_col:
                    tm_l = get_column_letter(tm_col)
                    lm_l = get_column_letter(lm_col)
                    cell.value = (f'=IFERROR(({tm_l}{total_row}-{lm_l}{total_row})'
                                  f'/{lm_l}{total_row},"")')
                cell.number_format = "0.00%"
            elif brand_codes and last_data_row >= data_start_row:
                # 该列是否属于 empty_columns
                p_idx = None
                for p_key, _l, _c in period_defs:
                    if period_start[p_key] <= col < period_start[p_key] + num_metrics:
                        p_idx = col - period_start[p_key]
                        break
                if p_idx is not None and metrics[p_idx]["key"] in empty_cols:
                    continue
                col_l = get_column_letter(col)
                cell.value = f"=SUM({col_l}{data_start_row}:{col_l}{last_data_row})"
                cell.number_format = "#,##0"

        # 记录布局元数据，供「汇总总览」跨表引用。
        # 同一 worksheet 渲染多套时（配送差异页）不记录：本页不被总览引用，
        # 且各套行号不同，写同一 key 会互相覆盖。
        if record_meta:
            self._sheet_meta[sheet_name] = {
                "total_row": total_row,
                "brand_rows": dict(brand_rows),
                "period_start": dict(period_start),
                "metrics": [m["key"] for m in metrics],
            }

        # ================= 环比汇总行 =================
        wow_row = total_row + 1
        mom_row = total_row + 2
        for r_idx, label, cur_p, base_p in [
            (wow_row, "本周环比 WoW", "this_week", "last_week"),
            (mom_row, "本月环比 MoM", "this_month", "last_month"),
        ]:
            cell = ws.cell(row=r_idx, column=1, value=label)
            cell.font = FONT_TOTAL
            cell.alignment = ALIGN_LEFT
            cell.border = THIN_BORDER
            if qty_idx is not None:
                cur_l = get_column_letter(period_start[cur_p] + qty_idx)
                base_l = get_column_letter(period_start[base_p] + qty_idx)
                tgt = ws.cell(row=r_idx, column=period_start[cur_p] + qty_idx)
                tgt.value = (f'=IFERROR(({cur_l}{total_row}-{base_l}{total_row})'
                             f'/{base_l}{total_row},"")')
                tgt.number_format = "0.00%"
                tgt.font = FONT_TOTAL
                tgt.alignment = ALIGN_CENTER
                tgt.border = THIN_BORDER

        # ================= 月度统计区 =================
        # 默认布局：每月 1 行（全品牌合计），维持其余 7 个共用本函数的 Sheet 原样。
        # ②~⑧ 品牌周期页 monthly_by_brand=True 时改走「按品牌分块 + 转置」渲染：
        # 每个品牌一个独立小表（A=品牌同块纵向合并 / B=指标+日均 /
        # C~N=12 个月 / O=年度合计），块之间留 1 个空白行；
        # 品牌按编码升序、块内月份按时间升序，最后追加「全品牌小计」块。
        by_brand_rows: List[Dict[str, Any]] = []
        if monthly_by_brand and isinstance(data, dict) and "monthly_12m_by_brand" in data:
            by_brand_rows = self._extract_rows(data, "monthly_12m_by_brand")

        monthly_title_row = mom_row + 3
        if by_brand_rows:
            block_end_row = self._render_monthly_transposed_by_brand(
                ws=ws,
                title_row=monthly_title_row,
                last_col=last_col,
                metrics=metrics,
                empty_cols=empty_cols,
                monthly_rows=monthly_rows,
                by_brand_rows=by_brand_rows,
                label_prefix=block_label_prefix,
            )
            # 列宽为整表共享：A=品牌 / B=指标名 / C~N=月份 / O=年度合计，其余沿用上半部分
            # 同一 worksheet 多套渲染时由外层统一设置一次，避免重复覆盖。
            if set_layout:
                ws.column_dimensions["A"].width = 24
                ws.column_dimensions["B"].width = 18
                for col in range(3, last_col + 1):
                    ws.column_dimensions[get_column_letter(col)].width = 13
                ws.column_dimensions[get_column_letter(15)].width = 16
                ws.freeze_panes = f"B{data_start_row}"
            self._last_block_end_row = block_end_row
            return ws

        # ---- 以下为原有「每月 1 行」长表布局，逐字保持不变 ----
        ws.merge_cells(start_row=monthly_title_row, start_column=1,
                       end_row=monthly_title_row, end_column=last_col)
        cell = ws.cell(row=monthly_title_row, column=1,
                       value="月度统计 Monthly Statistics（近 12 个月）")
        cell.font = Font(name="微软雅黑", size=11, bold=True)
        cell.alignment = ALIGN_LEFT

        mh_row = monthly_title_row + 1
        cell = ws.cell(row=mh_row, column=1, value="月份\nMonth")
        cell.font = FONT_HEADER
        cell.alignment = ALIGN_CENTER
        cell.fill = PatternFill(start_color=COLOR_HEADER_BG, end_color=COLOR_HEADER_BG, fill_type="solid")
        cell.border = THIN_BORDER

        for i, m in enumerate(metrics):
            cell = ws.cell(row=mh_row, column=2 + i, value=m["label"])
            cell.font = FONT_HEADER
            cell.alignment = ALIGN_CENTER
            cell.fill = PatternFill(start_color=COLOR_HEADER_BG, end_color=COLOR_HEADER_BG, fill_type="solid")
            cell.border = THIN_BORDER

        daily_start = 2 + num_metrics
        for i, m in enumerate(metrics):
            short = m["label"].split("\n")[0]
            cell = ws.cell(row=mh_row, column=daily_start + i, value=f"日均{short}")
            cell.font = FONT_HEADER
            cell.alignment = ALIGN_CENTER
            cell.fill = PatternFill(start_color=COLOR_SUBHEADER_BG, end_color=COLOR_SUBHEADER_BG, fill_type="solid")
            cell.border = THIN_BORDER

        monthly_last_col = daily_start + num_metrics - 1

        # 月度数据行（固定补齐近 12 个月，无数据的月份显示 0）
        ref_date = getattr(self, "report_date", None) or datetime.now()
        mmap = {str(r.get("month") or ""): r for r in monthly_rows}

        months: List[str] = []
        y_, m_ = ref_date.year, ref_date.month
        for _ in range(12):
            months.append(f"{y_}-{m_:02d}")
            m_ -= 1
            if m_ == 0:
                m_ = 12
                y_ -= 1
        months.reverse()

        mrows = [mmap.get(ms, {"month": ms}) for ms in months]
        m_first = mh_row + 1
        for i, mr in enumerate(mrows):
            r_idx = m_first + i
            month_str = str(mr.get("month") or "")
            cell = ws.cell(row=r_idx, column=1, value=month_str)
            cell.font = FONT_DATA
            cell.alignment = ALIGN_CENTER
            cell.border = THIN_BORDER

            # 该月天数（当月按已过天数算日均）
            try:
                y, mo = int(month_str[:4]), int(month_str[5:7])
                if (y, mo) == (ref_date.year, ref_date.month):
                    days = ref_date.day
                else:
                    days = monthrange(y, mo)[1]
            except (ValueError, IndexError):
                days = None

            for j, m in enumerate(metrics):
                k = m["key"]
                col = 2 + j
                cell = ws.cell(row=r_idx, column=col)
                val = mr.get(k)
                if k not in empty_cols:
                    try:
                        cell.value = float(val) if val is not None else 0
                    except (TypeError, ValueError):
                        cell.value = 0
                    cell.number_format = "#,##0"
                if k == "pick_ctn":
                    cell.font = FONT_HIGHLIGHT
                    cell.fill = PatternFill(
                        start_color=COLOR_HIGHLIGHT_BG,
                        end_color=COLOR_HIGHLIGHT_BG,
                        fill_type="solid")
                else:
                    cell.font = FONT_DATA
                cell.alignment = ALIGN_CENTER
                cell.border = THIN_BORDER

                # 日均列
                dcell = ws.cell(row=r_idx, column=daily_start + j)
                if k not in empty_cols and days:
                    src_l = get_column_letter(col)
                    dcell.value = f'=IFERROR({src_l}{r_idx}/{days},"")'
                    dcell.number_format = "#,##0.0"
                dcell.font = FONT_DATA
                dcell.alignment = ALIGN_CENTER
                dcell.border = THIN_BORDER

        m_last = m_first + len(mrows) - 1 if mrows else m_first

        # 年度合计行
        annual_row = m_last + 1 if mrows else m_first
        cell = ws.cell(row=annual_row, column=1, value="年度合计\nAnnual")
        cell.font = FONT_TOTAL
        cell.alignment = ALIGN_CENTER
        cell.fill = PatternFill(start_color=COLOR_TOTAL_BG, end_color=COLOR_TOTAL_BG, fill_type="solid")
        cell.border = THIN_BORDER

        for col in range(2, monthly_last_col + 1):
            cell = ws.cell(row=annual_row, column=col)
            cell.font = FONT_TOTAL
            cell.alignment = ALIGN_CENTER
            cell.fill = PatternFill(start_color=COLOR_TOTAL_BG, end_color=COLOR_TOTAL_BG, fill_type="solid")
            cell.border = THIN_BORDER
            # 留空指标不做合计
            m_idx = col - 2
            if 0 <= m_idx < num_metrics and metrics[m_idx]["key"] in empty_cols:
                continue
            if mrows:
                col_l = get_column_letter(col)
                cell.value = f"=SUM({col_l}{m_first}:{col_l}{m_last})"
                cell.number_format = "#,##0" if col < daily_start else "#,##0.0"

        # ================= 列宽 / 冻结 =================
        if set_layout:
            ws.column_dimensions["A"].width = 24
            for col in range(2, last_col + 1):
                ws.column_dimensions[get_column_letter(col)].width = 13
            ws.freeze_panes = f"B{data_start_row}"
        self._last_block_end_row = annual_row

        return ws


    # ============================================================
    # 各业务 Sheet 的便捷方法
    # ============================================================
    def add_container_sheet(self, data=None):
        """Sheet 3: 收货 Receiving（验收口径 5 指标）"""
        metrics = [
            {"key": "Order_Cnt",   "label": "订单数\nOrders"},
            {"key": "Sku_Count",   "label": "SKU数\nSKU Count"},
            {"key": "Po_Qty",      "label": "订单数量\nOrder Qty"},
            {"key": "Receive_Qty", "label": "验收数量\nReceived Qty"},
            {"key": "Dif_Qty",     "label": "差异数量\nDiff Qty"},
        ]
        return self.add_brand_period_sheet(
            sheet_name="2 收货 Receiving",
            title="② 收货  Receiving",
            subtitle="按品牌 · 五维度：今日 / 本周 / 上周 / 本月 / 上月   ｜   验收口径：订单数 · SKU数 · 订单数量 · 验收数量 · 差异数量；按 operatedate 归集   ｜   月度统计按品牌分块转置（同 ③~⑧ 页）",
            subtitle_en=(
                "By brand · five periods: Today / This Week / Last Week / This Month / Last Month"
                "   |   Receiving basis: Orders · SKU Count · Order Qty · Received Qty · Diff Qty, "
                "grouped by operatedate   |   Monthly statistics transposed by brand (same as sheets ③~⑧)"
            ),
            metrics=metrics,
            data=data,
            mom_metric_key="Po_Qty",
            mom_header="订单数量环比\nQty MoM %",
            monthly_by_brand=True,
        )

    def add_retail_sheet(self, data=None):
        """Sheet 4: 零售发货"""
        metrics = [
            {"key": "store_cnt", "label": "店数\nStores"},
            {"key": "order_cnt", "label": "订单数\nOrders"},
            {"key": "line_cnt", "label": "订单行数\nLines"},
            {"key": "qty", "label": "订单数量\nQty"},
            {"key": "pick_ctn", "label": "实际拣货箱数\nPick CTN"},
        ]
        return self.add_brand_period_sheet(
            sheet_name="3 零售发货 Retail",
            title="③ 零售发货 Retail Shipments",
            subtitle="按品牌 · 五维度：今日 / 本周 / 上周 / 本月 / 上月   ｜   月度统计（按品牌分块转置）：A列同品牌合并 · B列指标 · C~N列月份 · O列年度合计；块间留空白行，末块为全品牌小计",
            subtitle_en=(
                "By brand · five periods: Today / This Week / Last Week / This Month / Last Month"
                "   |   Monthly statistics (transposed by brand): col A merged per brand · col B metric · "
                "cols C~N months · col O annual total; one blank row between blocks, "
                "last block = all-brand subtotal"
            ),
            metrics=metrics,
            data=data,
            monthly_by_brand=True,
        )

    def add_wholesale_sheet(self, data=None):
        """Sheet 5: 批发客户发货"""
        metrics = [
            {"key": "customer_cnt", "label": "客户数\nCustomers"},
            {"key": "order_cnt", "label": "订单数\nOrders"},
            {"key": "line_cnt", "label": "订单行数\nLines"},
            {"key": "qty", "label": "订单数量\nQty"},
            {"key": "pick_ctn", "label": "实际拣货箱数\nPick CTN"},
        ]
        return self.add_brand_period_sheet(
            sheet_name="4 批发客户发货 Wholesale",
            title="④ 批发客户发货  Wholesale Shipments",
            subtitle="按品牌 · 五维度：今日 / 本周 / 上周 / 本月 / 上月   ｜   月度统计（按品牌分块转置）：A列同品牌合并 · B列指标 · C~N列月份 · O列年度合计；块间留空白行，末块为全品牌小计",
            subtitle_en=(
                "By brand · five periods: Today / This Week / Last Week / This Month / Last Month"
                "   |   Monthly statistics (transposed by brand): col A merged per brand · col B metric · "
                "cols C~N months · col O annual total; one blank row between blocks, "
                "last block = all-brand subtotal"
            ),
            metrics=metrics,
            data=data,
            monthly_by_brand=True,
        )

    def add_requisition_sheet(self, data=None):
        """Sheet 6: 领用部门"""
        metrics = [
            {"key": "dept_cnt", "label": "部门数\nDepts"},
            {"key": "order_cnt", "label": "订单数\nOrders"},
            {"key": "line_cnt", "label": "订单行数\nLines"},
            {"key": "qty", "label": "订单数量\nQty"},
            {"key": "pick_ctn", "label": "实际拣货箱数\nPick CTN"},
        ]
        return self.add_brand_period_sheet(
            sheet_name="5 领用部门 Requisition",
            title="⑤ 领用部门领用  Requisition",
            subtitle="按品牌 · 五维度：今日 / 本周 / 上周 / 本月 / 上月   ｜   月度统计（按品牌分块转置）：A列同品牌合并 · B列指标 · C~N列月份 · O列年度合计；块间留空白行，末块为全品牌小计",
            subtitle_en=(
                "By brand · five periods: Today / This Week / Last Week / This Month / Last Month"
                "   |   Monthly statistics (transposed by brand): col A merged per brand · col B metric · "
                "cols C~N months · col O annual total; one blank row between blocks, "
                "last block = all-brand subtotal"
            ),
            metrics=metrics,
            data=data,
            monthly_by_brand=True,
        )

    def add_returns_store_sheet(self, data=None):
        """Sheet 7: 退货(门店)"""
        metrics = [
            {"key": "store_cnt", "label": "门店数\nStores"},
            {"key": "order_cnt", "label": "订单数\nOrders"},
            {"key": "line_cnt", "label": "订单行数\nLines"},
            {"key": "qty", "label": "退货数量\nQty"},
        ]
        return self.add_brand_period_sheet(
            sheet_name="6 退货(门店) Store Return",
            title="⑥ 退货-门店  Store Return (Stores)",
            subtitle="按品牌 · 五维度：今日 / 本周 / 上周 / 本月 / 上月   ｜   月度统计（按品牌分块转置）：A列同品牌合并 · B列指标 · C~N列月份 · O列年度合计；块间留空白行，末块为全品牌小计",
            subtitle_en=(
                "By brand · five periods: Today / This Week / Last Week / This Month / Last Month"
                "   |   Monthly statistics (transposed by brand): col A merged per brand · col B metric · "
                "cols C~N months · col O annual total; one blank row between blocks, "
                "last block = all-brand subtotal"
            ),
            metrics=metrics,
            data=data,
            monthly_by_brand=True,
            show_mom=False,  # 退货页不输出「件数环比」列
        )

    def add_returns_wholesale_sheet(self, data=None):
        """Sheet 8: 退货(批发)"""
        metrics = [
            {"key": "customer_cnt", "label": "客户数\nCustomers"},
            {"key": "order_cnt", "label": "订单数\nOrders"},
            {"key": "line_cnt", "label": "订单行数\nLines"},
            {"key": "qty", "label": "退货数量\nQty"},
        ]
        return self.add_brand_period_sheet(
            sheet_name="7 退货(批发) Wholesale Return",
            title="⑦ 退货-批发客户  Wholesale Return (Wholesale)",
            subtitle="按品牌 · 五维度：今日 / 本周 / 上周 / 本月 / 上月   ｜   月度统计（按品牌分块转置）：A列同品牌合并 · B列指标 · C~N列月份 · O列年度合计；块间留空白行，末块为全品牌小计",
            subtitle_en=(
                "By brand · five periods: Today / This Week / Last Week / This Month / Last Month"
                "   |   Monthly statistics (transposed by brand): col A merged per brand · col B metric · "
                "cols C~N months · col O annual total; one blank row between blocks, "
                "last block = all-brand subtotal"
            ),
            metrics=metrics,
            data=data,
            monthly_by_brand=True,
            show_mom=False,  # 退货页不输出「件数环比」列
        )

    def add_returns_dept_sheet(self, data=None):
        """Sheet 9: 退货(部门)"""
        metrics = [
            {"key": "dept_cnt", "label": "部门数\nDepts"},
            {"key": "order_cnt", "label": "订单数\nOrders"},
            {"key": "line_cnt", "label": "订单行数\nLines"},
            {"key": "qty", "label": "退货数量\nQty"},
        ]
        return self.add_brand_period_sheet(
            sheet_name="8 退货(部门) Requisition Return",
            title="⑧ 退货-领回部门  Requisition Return (Dept)",
            subtitle="按品牌 · 五维度：今日 / 本周 / 上周 / 本月 / 上月   ｜   月度统计（按品牌分块转置）：A列同品牌合并 · B列指标 · C~N列月份 · O列年度合计；块间留空白行，末块为全品牌小计",
            subtitle_en=(
                "By brand · five periods: Today / This Week / Last Week / This Month / Last Month"
                "   |   Monthly statistics (transposed by brand): col A merged per brand · col B metric · "
                "cols C~N months · col O annual total; one blank row between blocks, "
                "last block = all-brand subtotal"
            ),
            metrics=metrics,
            data=data,
            monthly_by_brand=True,
            show_mom=False,  # 退货页不输出「件数环比」列
        )

    def add_delivery_variance_sheet(self, data=None):
        """Sheet 12: 配送差异（短发 / 超发 / 全部差异 三套，各带月度转置区）"""
        sheet_name = "12 配送差异 Delivery Discrepancy"
        metrics = [
            {"key": "store_cnt", "label": "差异门店数\nStores"},
            {"key": "order_cnt", "label": "差异订单数\nOrders"},
            {"key": "line_cnt", "label": "差异行数\nLines"},
            {"key": "qty", "label": "差异数量\nQty"},
        ]
        # 三套口径：1=短发 / 2=超发 / 0=全部差异。
        # 0 组由 SQL 单独聚合（去重类指标不能由 1+2 结果行相加），用于与改造前对账。
        GROUPS = [
            (1, "短发 Short Delivery（Ration_Dif = 1）", "短发 Short"),
            (2, "超发 Over Delivery（Ration_Dif = 2）", "超发 Over"),
            (0, "全部差异 All Variances（Ration_Dif = 1 + 2）", "全部差异 All"),
        ]
        QUERY_KEYS = ("brand_period", "monthly_12m", "monthly_12m_by_brand")

        def split_by_group(rows):
            out = {0: [], 1: [], 2: []}
            for r in rows or []:
                try:
                    g = int(r.get("ration_group"))
                except (TypeError, ValueError):
                    continue
                if g in out:
                    out[g].append(r)
            return out

        # 显式按 key 取值，避免 _extract_rows 在 key 缺失时回退到别的结果集。
        src = data if isinstance(data, dict) else {}
        split = {k: split_by_group(src.get(k) or []) for k in QUERY_KEYS}

        ws = self.wb.create_sheet(sheet_name)
        last_col = 1 + len(metrics) * len(self.PERIOD_DEFS)   # 4 指标 × 5 时段 = 21

        # ---------- 页大标题 + 口径说明（整页仅一行） ----------
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
        c = ws.cell(row=1, column=1, value="⑫ 配送差异  Delivery Discrepancy")
        c.font = FONT_TITLE
        c.fill = PatternFill(start_color=COLOR_TITLE_BG,
                             end_color=COLOR_TITLE_BG, fill_type="solid")
        c.alignment = ALIGN_CENTER
        ws.row_dimensions[1].height = 28

        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)
        c = ws.cell(row=2, column=1, value=(
            "按差异类型分三套：短发 Short（Ration_Dif=1） / 超发 Over（Ration_Dif=2） / "
            "全部差异 All Variances（1+2，SQL 单独聚合去重指标）   ｜   "
            "每套含「品牌 × 五时段」+「月度统计按品牌分块转置」；月度块标签为「类型·品牌」组合"))
        c.font = FONT_SMALL
        c.fill = PatternFill(start_color=COLOR_GUIDE_BG,
                             end_color=COLOR_GUIDE_BG, fill_type="solid")
        c.alignment = ALIGN_LEFT
        ws.row_dimensions[2].height = 30

        # ---------- 行 3: 英文口径说明（与上行中文逐句对应） ----------
        ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=last_col)
        c = ws.cell(row=3, column=1, value=(
            "Split into three sets by variance type: Short Delivery (Ration_Dif=1) / "
            "Over Delivery (Ration_Dif=2) / All Variances (1+2, distinct metrics aggregated "
            "separately in SQL)   |   Each set contains \u300cbrand \u00d7 five periods\u300d + "
            "\u300cmonthly statistics transposed by brand\u300d; monthly block labels are "
            "\u300ctype\u00b7brand\u300d combinations"))
        c.font = FONT_SMALL
        c.fill = PatternFill(start_color=COLOR_GUIDE_BG,
                             end_color=COLOR_GUIDE_BG, fill_type="solid")
        c.alignment = ALIGN_LEFT
        ws.row_dimensions[3].height = 30

        # ---------- 三套完整纵向排列，套间留 1 个空白行 ----------
        row_offset = 3
        for g, heading, prefix in GROUPS:
            group_data = {k: split[k][g] for k in QUERY_KEYS}
            self.add_brand_period_sheet(
                sheet_name=sheet_name,
                title=f"配送差异 Delivery Discrepancy ｜ {heading}",
                subtitle=(f"口径：{heading}   ｜   按品牌 · 五维度：今日 / 本周 / 上周 / 本月 / 上月"
                          f"   ｜   月度统计按品牌分块转置（A列 {prefix}·品牌 · B列指标 · "
                          f"C~N月份 · O年度合计；块间留空白行，末块为该类型全品牌小计）"),
                subtitle_en=(
                    f"Basis: {prefix}   |   By brand \u00b7 five periods: Today / This Week / "
                    f"Last Week / This Month / Last Month   |   Monthly statistics transposed by "
                    f"brand (col A {prefix}\u00b7brand \u00b7 col B metric \u00b7 cols C~N months "
                    f"\u00b7 col O annual total; one blank row between blocks, last block = "
                    f"subtotal for all brands of this type)"
                ),
                metrics=metrics,
                data=group_data,
                show_mom=False,          # 配送差异不输出「件数环比」列
                monthly_by_brand=True,
                target_ws=ws,
                row_offset=row_offset,
                block_label_prefix=prefix,
                record_meta=False,       # 本页不被总览引用，且三套行号不同
                set_layout=False,        # 列宽 / 冻结由下方统一设置一次
            )
            end_row = getattr(self, "_last_block_end_row", row_offset + 20)
            row_offset = end_row + 2   # +2 => 中间留 1 个完全空白行

        # ---------- 追加：差异行数 品牌（行）× 月份（列）矩阵 ----------
        # 数据来自 monthly_12m_by_brand 的 ration_group=0（全部差异 = 短发 + 超发），
        # 一行一品牌、一列一月份，值为「差异行数 line_cnt」，末尾合计列/行。
        self._render_variance_lines_matrix(
            ws, row_offset, split["monthly_12m_by_brand"][0]
        )

        # ---------- 整页列宽 / 冻结 ----------
        ws.column_dimensions["A"].width = 26
        ws.column_dimensions["B"].width = 18
        for col in range(3, 16):
            ws.column_dimensions[get_column_letter(col)].width = 13
        ws.freeze_panes = "B4"
        return ws

    def _render_variance_lines_matrix(self, ws, start_row: int,
                                      rows: List[Dict[str, Any]]) -> int:
        """
        配送差异页附加块：差异行数 按 品牌（行）× 月份（列）。

        Args:
            ws: 目标 worksheet（复用「12 配送差异」页）
            start_row: 起始行
            rows: monthly_12m_by_brand 中 ration_group = 0 的行
        Returns:
            结束后的下一行行号
        """
        now = getattr(self, "report_date", None) or datetime.now()
        months = []
        for i in range(11, -1, -1):
            y, m = now.year, now.month - i
            while m <= 0:
                m += 12
                y -= 1
            months.append(f"{y}-{m:02d}")
        month_set = set(months)

        # 聚合 {brand_code: {name, vals: {month: 差异行数}}}
        agg: Dict[Any, Dict[str, Any]] = {}
        for r in rows or []:
            code = r.get("brand_code")
            key = -1 if code is None else code
            info = agg.setdefault(key, {"name": r.get("brand_name") or "", "vals": {}})
            m = str(r.get("month") or "")
            if m in month_set:
                info["vals"][m] = info["vals"].get(m, 0) + float(r.get("line_cnt") or 0)

        first_month_col = 2
        total_col = first_month_col + len(months)
        row = start_row

        # 分区条
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=total_col)
        c = ws.cell(row=row, column=1,
                    value="⑦ 差异行数 按品牌 × 月份（全部差异 Ration_Dif = 1 + 2）"
                          "　｜　行为品牌、列为月份，值为差异行数")
        c.font = FONT_HEADER
        c.fill = PatternFill(start_color=COLOR_SUBHEADER_BG,
                             end_color=COLOR_SUBHEADER_BG, fill_type="solid")
        c.alignment = ALIGN_LEFT
        row += 1

        # 表头
        hdr = row
        ws.cell(row=hdr, column=1, value="品牌\nBrand")
        for i, m in enumerate(months):
            ws.cell(row=hdr, column=first_month_col + i, value=m)
        ws.cell(row=hdr, column=total_col, value="合计\nTotal")
        for ci in range(1, total_col + 1):
            cell = ws.cell(row=hdr, column=ci)
            cell.font = FONT_HEADER
            cell.alignment = ALIGN_CENTER
            cell.fill = PatternFill(start_color=COLOR_HEADER_BG,
                                    end_color=COLOR_HEADER_BG, fill_type="solid")
            cell.border = THIN_BORDER
        row += 1

        # 数据行（数字编码按数值升序，未分类 -1 排最后）
        def _key(k):
            return (1, "") if k == -1 else (0, k)

        data_first = row
        for k in sorted(agg.keys(), key=_key):
            info = agg[k]
            ws.cell(row=row, column=1, value=self._brand_label(k, info["name"]))
            tot = 0.0
            for i, m in enumerate(months):
                v = info["vals"].get(m, 0)
                tot += v
                ws.cell(row=row, column=first_month_col + i,
                        value=int(round(v))).number_format = "#,##0"
            ws.cell(row=row, column=total_col,
                    value=int(round(tot))).number_format = "#,##0"
            for ci in range(1, total_col + 1):
                cell = ws.cell(row=row, column=ci)
                cell.font = FONT_DATA
                cell.alignment = ALIGN_LEFT if ci == 1 else ALIGN_CENTER
                cell.border = THIN_BORDER
            row += 1

        # 合计行（各月 × 各品牌求和；每行差异只属一个品牌，可直接相加）
        ws.cell(row=row, column=1, value="合计 Total")
        for ci in range(first_month_col, total_col + 1):
            letter = get_column_letter(ci)
            ws.cell(row=row, column=ci,
                    value=f"=SUM({letter}{data_first}:{letter}{row - 1})"
                    ).number_format = "#,##0"
        for ci in range(1, total_col + 1):
            cell = ws.cell(row=row, column=ci)
            cell.font = FONT_TOTAL
            cell.alignment = ALIGN_CENTER
            cell.fill = PatternFill(start_color=COLOR_TOTAL_BG,
                                    end_color=COLOR_TOTAL_BG, fill_type="solid")
            cell.border = THIN_BORDER
        return row + 1

    # ============================================================
    # 特殊 Sheet: 配送差异率 Delivery Discrepancy Rate
    # ============================================================
    def add_delivery_diff_rate_sheet(self, data=None, name: Optional[str] = None):
        """
        Sheet 13: 配送差异率（品牌 × 月份，千分比）

        数据来源: sheet_18_delivery_diff_rate.sql -> @query:delivery_diff_rate
        源 SQL 为「品牌 × 月份」分组，本页按「品牌为行、月份为列」排布，
        月份取**近 12 个自然月**（当月往前推 11 个月，与页 13/14/15 同窗口），分上下两块：
            第一块 配送数量差异率 QTY_RATE = Σ差异数量 ÷ Σ配送数量 × 1000
            第二块 SKU 差异率      sku_rate = Σ差异行数 ÷ Σ明细行数 × 1000
        两块各含「合计」列（该品牌近 12 个月整体）与「合计」行（该月全品牌整体）；
        合计一律按整体重算（Σ分子 ÷ Σ分母），不是各月 / 各品牌的简单平均。
        单元格 "-" 表示该品牌在该月没有配送记录（与「差异率 0」不同）。
        """
        # 页签名受 Excel 31 字符上限约束，英文名缩写为 Diff Rate
        # 页签名上限 31 字符（Excel 硬限制，超出会报「不可读取的内容」）：
        # 「13 配送差异率 Delivery Discrepancy Rate」= 34 字符放不下，
        # 故省掉英文末尾的 Rate（中文「差异率」已表达），保留完整 Delivery Discrepancy。
        ws = self.wb.create_sheet(name or "13 配送差异率 Delivery Discrepancy")
        rows = self._extract_rows(data, "delivery_diff_rate")

        def _pick(r, *names):
            """大小写不敏感取值（不同驱动返回的键大小写可能不同）"""
            for n in names:
                if n in r:
                    return r[n]
            low = {str(k).lower(): v for k, v in r.items()}
            for n in names:
                if n.lower() in low:
                    return low[n.lower()]
            return None

        def _num(v):
            try:
                return float(v) if v is not None else 0.0
            except (TypeError, ValueError):
                return 0.0

        def _rate(num, den):
            """千分比：分子 ÷ 分母 × 1000；分母为 0 返回 None"""
            d = _num(den)
            return (float(num) / d * 1000.0) if d else None

        # ---------- 近 12 个自然月窗口（跟随报表基准日）----------
        now = getattr(self, "report_date", None) or datetime.now()
        months = []
        for i in range(11, -1, -1):
            year, month = now.year, now.month - i
            while month <= 0:
                month += 12
                year -= 1
            months.append(f"{year}-{month:02d}")
        month_set = set(months)

        # ---------- 聚合：{brand: {name, months: {month: {...}}}} ----------
        brands: Dict[str, Dict[str, Any]] = {}
        for r in rows:
            code = str(_pick(r, "Brand_ID") or "").strip()
            m = str(_pick(r, "Month") or "").strip()
            if not code or m not in month_set:
                continue
            info = brands.setdefault(
                code, {"name": (_pick(r, "Brand_Name") or "").strip(), "months": {}}
            )
            info["months"][m] = {
                "diff": _num(_pick(r, "Diff_Qty")),
                "del": _num(_pick(r, "Del_Qty")),
                "dif_rows": _num(_pick(r, "Dif_Rows")),
                "all_rows": _num(_pick(r, "All_Rows")),
            }

        def _brand_order(b: str):
            try:
                return (0, int(b), "")
            except (TypeError, ValueError):
                return (1, 0, b)

        ordered_brands = sorted(brands.keys(), key=_brand_order)

        first_month_col = 3
        total_col = first_month_col + len(months)     # 合计列
        last_col = total_col

        # ---------- 标题 ----------
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
        # 圈号前缀只在日报里用；周报复用本方法时页序不同，去掉 ⑬ 避免误导
        c = ws.cell(row=1, column=1,
                    value=f"{'' if name else '⑬ '}配送差异率  Delivery Discrepancy Rate"
                          "（品牌 × 月份，近 12 个月，值为千分比 ‰）")
        c.font = FONT_TITLE
        c.fill = PatternFill(start_color=COLOR_TITLE_BG, end_color=COLOR_TITLE_BG,
                             fill_type="solid")
        c.alignment = ALIGN_CENTER
        ws.row_dimensions[1].height = 25

        def _band(r, text):
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=last_col)
            cc = ws.cell(row=r, column=1, value=text)
            cc.font = FONT_DASH_BAND
            cc.fill = FILL_DARK_BLUE
            cc.alignment = ALIGN_CENTER
            ws.row_dimensions[r].height = 22

        def _hdr(r):
            for ci, h in ((1, "品牌编码\nBrand Code"), (2, "品牌名称\nBrand Name")):
                cell = ws.cell(row=r, column=ci, value=h)
                cell.font = FONT_HEADER
                cell.alignment = ALIGN_CENTER
                cell.fill = PatternFill(start_color=COLOR_HEADER_BG,
                                        end_color=COLOR_HEADER_BG, fill_type="solid")
                cell.border = THIN_BORDER
            for i, m in enumerate(months):
                cell = ws.cell(row=r, column=first_month_col + i, value=m)
                cell.font = FONT_HEADER
                cell.alignment = ALIGN_CENTER
                cell.fill = PatternFill(start_color=COLOR_HEADER_BG,
                                        end_color=COLOR_HEADER_BG, fill_type="solid")
                cell.border = THIN_BORDER
            cell = ws.cell(row=r, column=total_col, value="合计\nTotal")
            cell.font = FONT_HEADER
            cell.alignment = ALIGN_CENTER
            cell.fill = PatternFill(start_color=COLOR_HEADER_BG,
                                    end_color=COLOR_HEADER_BG, fill_type="solid")
            cell.border = THIN_BORDER

        def _block(band_row, band_text, num_key, den_key):
            """渲染一块（一个指标）：返回下一可用行号"""
            _band(band_row, band_text)
            hdr_row = band_row + 1
            _hdr(hdr_row)

            r = hdr_row + 1
            if not ordered_brands:
                ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=last_col)
                cc = ws.cell(row=r, column=1, value="暂无配送差异率数据")
                cc.font = FONT_DATA
                cc.alignment = ALIGN_CENTER
                cc.border = THIN_BORDER
                return r + 2

            # 各月全品牌合计（供合计行）
            month_sum = {m: {"num": 0.0, "den": 0.0} for m in months}
            grand = {"num": 0.0, "den": 0.0}

            for b in ordered_brands:
                info = brands[b]
                ws.cell(row=r, column=1, value=b)
                ws.cell(row=r, column=2, value=info["name"])
                b_num = b_den = 0.0
                for i, m in enumerate(months):
                    src = info["months"].get(m)
                    cell = ws.cell(row=r, column=first_month_col + i)
                    if src is None:
                        cell.value = NO_DATA
                    else:
                        rate = _rate(src[num_key], src[den_key])
                        cell.value = NO_DATA if rate is None else round(rate, 3)
                        cell.number_format = "0.000"
                        b_num += src[num_key]
                        b_den += src[den_key]
                        month_sum[m]["num"] += src[num_key]
                        month_sum[m]["den"] += src[den_key]
                # 该品牌近 12 个月合计
                cell = ws.cell(row=r, column=total_col)
                rate = _rate(b_num, b_den)
                cell.value = NO_DATA if rate is None else round(rate, 3)
                cell.number_format = "0.000"
                grand["num"] += b_num
                grand["den"] += b_den

                for ci in range(1, last_col + 1):
                    cc = ws.cell(row=r, column=ci)
                    cc.font = FONT_NODATA if cc.value == NO_DATA else FONT_DATA
                    cc.alignment = ALIGN_LEFT if ci == 2 else ALIGN_CENTER
                    cc.border = THIN_BORDER
                r += 1

            # 合计行：各月全品牌整体重算
            ws.cell(row=r, column=1, value="合计 Total")
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
            for i, m in enumerate(months):
                cell = ws.cell(row=r, column=first_month_col + i)
                rate = _rate(month_sum[m]["num"], month_sum[m]["den"])
                cell.value = NO_DATA if rate is None else round(rate, 3)
                cell.number_format = "0.000"
            cell = ws.cell(row=r, column=total_col)
            rate = _rate(grand["num"], grand["den"])
            cell.value = NO_DATA if rate is None else round(rate, 3)
            cell.number_format = "0.000"
            for ci in range(1, last_col + 1):
                cc = ws.cell(row=r, column=ci)
                cc.font = FONT_TOTAL
                cc.alignment = ALIGN_CENTER
                cc.fill = PatternFill(start_color=COLOR_TOTAL_BG,
                                      end_color=COLOR_TOTAL_BG, fill_type="solid")
                cc.border = THIN_BORDER
            return r + 2

        row = 2
        row = _block(
            row,
            "第一部分　配送数量差异率 QTY_RATE（Σ差异数量 ÷ Σ配送数量 × 1000，‰）",
            "diff", "del",
        )
        row = _block(
            row,
            "第二部分　SKU 差异率 sku_rate（Σ差异行数 ÷ Σ明细行数 × 1000，‰）",
            "dif_rows", "all_rows",
        )

        # 脚注
        note_row = row
        ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=last_col)
        cc = ws.cell(
            row=note_row, column=1,
            value=("注：千分比 ‰（4.17‰ = 0.417%）。月份为近 12 个自然月，"
                   "早于窗口的月份不列出。差异数量 = 短发差异单 + 超发差异单，"
                   "按 配送单 + 货主 + 商品 关联；已排除商品 797733。"
                   "「-」= 该品牌该月无配送记录，「0」= 有配送但无差异。"
                   "合计行 / 合计列按整体重算，非简单平均。"
                   "当月为月中数据（截至报表基准日），分母偏小，比率波动大于完整月份，属正常。"),
        )
        cc.font = FONT_SMALL
        cc.alignment = ALIGN_LEFT
        ws.row_dimensions[note_row].height = 18

        # 列宽
        ws.column_dimensions["A"].width = 11
        ws.column_dimensions["B"].width = 16
        for i in range(len(months)):
            ws.column_dimensions[get_column_letter(first_month_col + i)].width = 11
        ws.column_dimensions[get_column_letter(total_col)].width = 11
        ws.freeze_panes = "C4"
        return ws

    # ============================================================
    # 特殊 Sheet: 库存 Inventory
    # ============================================================
    def add_inventory_sheet(self, data=None, name: Optional[str] = None):
        """Sheet 9: 库存（按品牌 × 存货地透视，数量 + 金额）"""
        ws = self.wb.create_sheet(name or "9 库存 Inventory")
        rows = self._extract_rows(data, "inventory")

        # C 列 Sku_Count：来自独立查询 inventory_sku_count（按品牌去重，每品牌一行）。
        # 必须显式判断 key 是否存在，否则 _extract_rows 会回退取第一个非空结果集，
        # 把库存明细行误当成 SKU 行。
        sku_rows = []
        if isinstance(data, dict) and "inventory_sku_count" in data:
            sku_rows = self._extract_rows(data, "inventory_sku_count")
        sku_by_brand = {}
        for r in sku_rows:
            bid = r.get("Brand_ID")
            if bid is not None:
                sku_by_brand[str(bid).strip()] = int(r.get("Sku_Count") or 0)
        if not sku_by_brand:
            logger.warning("库存页未取到 inventory_sku_count 结果，Sku_Count 列填 0")

        # ---------- 汇总为 品牌 × 存货地 矩阵 ----------
        # brands: {brand_id: {"name": 品牌名, "cells": {dept_id: (sku, qty, amount)}}}
        brands: Dict[Any, Dict[str, Any]] = {}
        dept_names: Dict[str, str] = {}
        for r in rows:
            bid = r.get("Brand_ID")
            dept = str(r.get("Department_ID") or "").strip()
            sku = int(r.get("Sku_Count") or 0)
            qty = float(r.get("Inventory_Qty") or 0)
            amt = float(r.get("Inventory_Amount") or 0)
            if bid not in brands:
                brands[bid] = {"name": (r.get("Brand_Name") or "").strip(), "cells": {}}
            if dept and dept not in dept_names:
                dept_names[dept] = (r.get("Department_Name") or "").strip()
            prev = brands[bid]["cells"].get(dept)
            # 同一 品牌×存货地 只应有一行（SQL 已 GROUP BY），累加仅为容错
            brands[bid]["cells"][dept] = (
                (prev[0] + sku, prev[1] + qty, prev[2] + amt) if prev else (sku, qty, amt)
            )

        # 存货地按编码升序，动态生成列
        # 实际库位: 000000 Normal / 000001 Damaged / 000008 Marketing / 000009 Near Expiry
        #           777777 Discrepancy / 888888 lock dept / 999999 Overseas
        # 每个存货地占 3 列：SKU数 / 数量 / 金额
        depts = sorted(dept_names.keys())
        n_dept = len(depts)
        cols_per_dept = 3
        sku_col = 3                     # C 列：商品品项 Sku_Count（品牌级去重合计）
        first_dept_col = 4              # D 列起：各存货地 SKU数/数量/金额 三列
        total_col = first_dept_col + n_dept * cols_per_dept   # 合计-数量列
        last_col = total_col + 1                  # 合计-金额列

        # ---------- 标题 ----------
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
        ws.cell(row=1, column=1, value="库存  Inventory（按品牌 · 存货地拆分，实时快照）")
        ws["A1"].font = FONT_TITLE
        ws["A1"].fill = PatternFill(start_color=COLOR_TITLE_BG, end_color=COLOR_TITLE_BG, fill_type="solid")
        ws["A1"].alignment = ALIGN_CENTER
        ws.row_dimensions[1].height = 25

        # ---------- 两行表头 ----------
        ws.cell(row=2, column=1, value="品牌编码\nBrand Code")
        ws.cell(row=2, column=2, value="品牌名称\nBrand Name")
        ws.cell(row=2, column=sku_col, value="商品品项\nSku_Count")
        ws.merge_cells(start_row=2, start_column=1, end_row=3, end_column=1)
        ws.merge_cells(start_row=2, start_column=2, end_row=3, end_column=2)
        ws.merge_cells(start_row=2, start_column=sku_col, end_row=3, end_column=sku_col)

        col = first_dept_col
        for d in depts:
            label = f"{d} {dept_names.get(d, '')}".strip()
            ws.cell(row=2, column=col, value=label)
            ws.merge_cells(start_row=2, start_column=col, end_row=2, end_column=col + 2)
            ws.cell(row=3, column=col, value="SKU数\nSKU Count")
            ws.cell(row=3, column=col + 1, value="数量\nQty")
            ws.cell(row=3, column=col + 2, value="金额\nAmount")
            col += cols_per_dept
        ws.cell(row=2, column=total_col, value="合计 Total")
        ws.merge_cells(start_row=2, start_column=total_col, end_row=2, end_column=total_col + 1)
        ws.cell(row=3, column=total_col, value="数量\nQty")
        ws.cell(row=3, column=total_col + 1, value="金额\nAmount")

        for c in range(1, last_col + 1):
            h1 = ws.cell(row=2, column=c)
            h1.font = FONT_HEADER
            h1.alignment = ALIGN_CENTER
            h1.fill = PatternFill(start_color=COLOR_HEADER_BG, end_color=COLOR_HEADER_BG, fill_type="solid")
            h1.border = THIN_BORDER
            h2 = ws.cell(row=3, column=c)
            h2.font = FONT_HEADER
            h2.alignment = ALIGN_CENTER
            h2.fill = PatternFill(start_color=COLOR_SUBHEADER_BG, end_color=COLOR_SUBHEADER_BG, fill_type="solid")
            h2.border = THIN_BORDER

        # ---------- 数据行 ----------
        start_row = 4
        if not brands:
            ws.cell(row=start_row, column=1, value="暂无库存数据")
            ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=last_col)
            cell = ws.cell(row=start_row, column=1)
            cell.font = FONT_DATA
            cell.alignment = ALIGN_CENTER
            cell.border = THIN_BORDER
            total_row = start_row + 1
        else:
            row = start_row
            for bid in sorted(brands.keys(), key=lambda x: str(x)):
                info = brands[bid]
                ws.cell(row=row, column=1, value=bid)
                ws.cell(row=row, column=2, value=info["name"])
                ws.cell(row=row, column=sku_col,
                        value=sku_by_brand.get(str(bid).strip(), 0)).number_format = "#,##0"
                c = first_dept_col
                row_qty = 0.0
                row_amt = 0.0
                for d in depts:
                    sku, qty, amt = info["cells"].get(d, (0, 0.0, 0.0))
                    ws.cell(row=row, column=c, value=sku).number_format = "#,##0"
                    ws.cell(row=row, column=c + 1, value=qty).number_format = "#,##0"
                    ws.cell(row=row, column=c + 2, value=amt).number_format = "#,##0.00"
                    row_qty += qty
                    row_amt += amt
                    c += cols_per_dept
                ws.cell(row=row, column=total_col, value=row_qty).number_format = "#,##0"
                ws.cell(row=row, column=total_col + 1, value=row_amt).number_format = "#,##0.00"
                for cc in range(1, last_col + 1):
                    cell = ws.cell(row=row, column=cc)
                    cell.font = FONT_DATA
                    cell.alignment = ALIGN_CENTER
                    cell.border = THIN_BORDER
                row += 1
            total_row = row

        # ---------- 合计行 ----------
        ws.cell(row=total_row, column=1, value="合计 Total")
        ws.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=2)
        if brands:
            for c in range(3, last_col + 1):
                col_letter = get_column_letter(c)
                ws.cell(
                    row=total_row, column=c,
                    value=f"=SUM({col_letter}{start_row}:{col_letter}{total_row - 1})",
                )
        for c in range(1, last_col + 1):
            cell = ws.cell(row=total_row, column=c)
            cell.font = FONT_TOTAL
            cell.alignment = ALIGN_CENTER
            cell.fill = PatternFill(start_color=COLOR_TOTAL_BG, end_color=COLOR_TOTAL_BG, fill_type="solid")
            cell.border = THIN_BORDER
            if c >= sku_col:
                if c == sku_col or c == total_col:
                    cell.number_format = "#,##0"          # 品牌级 SKU 数 / 合计数量
                elif c == total_col + 1:
                    cell.number_format = "#,##0.00"       # 合计金额
                else:
                    # 存货地三列：SKU数(0) / 数量(1) 为整数，金额(2) 两位小数
                    cell.number_format = (
                        "#,##0" if (c - first_dept_col) % cols_per_dept in (0, 1) else "#,##0.00"
                    )

        # ---------- 列宽 / 冻结 ----------
        ws.column_dimensions["A"].width = 12
        ws.column_dimensions["B"].width = 16
        for c in range(3, last_col + 1):
            ws.column_dimensions[get_column_letter(c)].width = 13
        ws.freeze_panes = "C4"

    # ============================================================
    # 特殊 Sheet: 呆滞库存 Slow-moving
    # ============================================================
    def add_slow_moving_sheet(self, data=None, name: Optional[str] = None):
        """Sheet 10: 呆滞库存（按品牌 · 动销天数分档：SKU 数 + 库存金额）"""
        ws = self.wb.create_sheet(name or "10 呆滞库存 Slow-moving")

        # 列序（17 列）——每档 SKU 与其金额相邻，与邮件正文 5.2 的分组口径一致：
        #   A 品牌编码 / B 品牌名称
        #   C ≤30天 SKU    / D ≤30金额
        #   E 31-90天 SKU  / F 31-90金额
        #   G 91-180天 SKU / H 91-180金额
        #   I >180天 SKU   / J >180金额
        #   K 合计 SKU     / L 合计金额
        #   M~P 各档占比%  / Q 呆滞率%
        #
        # 两级合并表头（与邮件正文一致）：
        #   行 2 分组：「≤30天 0-30d」横向合并 C:D、「合计 Total」合并 K:L，
        #              「各档占比%」合并 M:P；品牌列与呆滞率列纵向合并 行2:行3
        #   行 3 子列：SKU / 金额 Amt，占比四档
        GROUP_HEADERS = (
            (1, 1, "品牌编码\nBrand Code"),
            (2, 2, "品牌名称\nBrand Name"),
            (3, 4, "≤30天\n0-30d"),
            (5, 6, "31-90天\n31-90d"),
            (7, 8, "91-180天\n91-180d"),
            (9, 10, ">180天\n>180d"),
            (11, 12, "合计\nTotal"),
            (13, 16, "各档占比%\nBucket Share%"),
            (17, 17, "呆滞率%\nSlow Rate"),
        )
        SUB_HEADERS = {
            3: "SKU数\nSKU", 4: "金额\nAmt",
            5: "SKU数\nSKU", 6: "金额\nAmt",
            7: "SKU数\nSKU", 8: "金额\nAmt",
            9: "SKU数\nSKU", 10: "金额\nAmt",
            11: "SKU数\nSKU", 12: "金额\nAmt",
            13: "≤30%", 14: "31-90%", 15: "91-180%", 16: ">180%",
        }
        ncol = 17
        SKU_COLS = (3, 5, 7, 9)             # 四档 SKU 所在列
        AMT_COLS = (4, 6, 8, 10)            # 四档金额所在列（与 SKU 一一相邻）
        COL_TOTAL_SKU, COL_TOTAL_AMT = 11, 12
        PCT_COLS = (13, 14, 15, 16)
        COL_SLOW = 17

        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
        c = ws.cell(row=1, column=1,
                    value="呆滞库存  Slow-moving（按品牌 · 动销天数分档：SKU 数 + 库存金额）")
        c.font = FONT_TITLE
        c.fill = PatternFill(start_color=COLOR_TITLE_BG, end_color=COLOR_TITLE_BG, fill_type="solid")
        c.alignment = ALIGN_CENTER
        ws.row_dimensions[1].height = 25

        # 两级表头：先合并、再统一套样式（merge_cells 会重置被合并格的样式，
        # 若先设样式后合并，C2:D2 的右半格会丢边框，出现缺口）
        for c1, c2, text in GROUP_HEADERS:
            if c1 == c2:
                # 单列组：纵向合并 行2:行3
                ws.merge_cells(start_row=2, start_column=c1, end_row=3, end_column=c1)
            else:
                ws.merge_cells(start_row=2, start_column=c1, end_row=2, end_column=c2)
            ws.cell(row=2, column=c1, value=text)

        for col, text in SUB_HEADERS.items():
            ws.cell(row=3, column=col, value=text)

        for r, bg in ((2, COLOR_HEADER_BG), (3, "D9E2F3")):
            for col in range(1, ncol + 1):
                cell = ws.cell(row=r, column=col)
                cell.font = FONT_HEADER
                cell.alignment = ALIGN_CENTER
                cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type="solid")
                cell.border = THIN_BORDER

        ws.row_dimensions[2].height = 22
        ws.row_dimensions[3].height = 26

        # 品牌数据（真实查询结果）
        rows = self._extract_rows(data, "slow_moving")
        start_row = 4
        no_price_brands: List[str] = []
        if not rows:
            ws.cell(row=start_row, column=1, value="暂无呆滞库存数据")
            ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=ncol)
            cell = ws.cell(row=start_row, column=1)
            cell.font = FONT_DATA
            cell.alignment = ALIGN_CENTER
            cell.border = THIN_BORDER
            total_row = start_row + 1
        else:
            row = start_row
            for r in sorted(rows, key=lambda x: str(x.get("Brand_ID"))):
                b30 = float(r.get("Aging_30_Bucket") or 0)
                b90 = float(r.get("Aging_90_Bucket") or 0)
                b180 = float(r.get("Aging_180_Bucket") or 0)
                bmore = float(r.get("More_Than_Aging_Bucket") or 0)
                total = b30 + b90 + b180 + bmore

                a30 = round(float(r.get("Inv_amt_30d") or 0), 2)
                a90 = round(float(r.get("Inv_amt_90d") or 0), 2)
                a180 = round(float(r.get("Inv_amt_180d") or 0), 2)
                amore = round(float(r.get("Inv_amt_Other") or 0), 2)
                amt_total = a30 + a90 + a180 + amore

                # 有 SKU 但金额全为 0 → 该品牌商品在主数据里没有建议零售价（如 Hooga 1999），
                # 金额列显示 "-"，不计入合计（SUM 忽略文本），避免误读成"库存无价值"
                priced = amt_total > 0 or total == 0

                ws.cell(row=row, column=1, value=r.get("Brand_ID"))
                ws.cell(row=row, column=2, value=(r.get("Brand_Name") or "").strip())
                # C/D、E/F、G/H、I/J：每档 SKU 与其金额相邻
                for sku_col, amt_col, sku_v, amt_v in (
                    (3, 4, b30, a30), (5, 6, b90, a90),
                    (7, 8, b180, a180), (9, 10, bmore, amore),
                ):
                    ws.cell(row=row, column=sku_col, value=sku_v).number_format = "#,##0"
                    cell = ws.cell(row=row, column=amt_col,
                                   value=amt_v if priced else NO_DATA)
                    if priced:
                        cell.number_format = "#,##0.00"
                    else:
                        cell.font = FONT_NODATA
                # K / L：合计 SKU + 合计金额
                ws.cell(row=row, column=COL_TOTAL_SKU,
                        value=total).number_format = "#,##0"
                cell = ws.cell(row=row, column=COL_TOTAL_AMT,
                               value=amt_total if priced else NO_DATA)
                if priced:
                    cell.number_format = "#,##0.00"
                else:
                    cell.font = FONT_NODATA
                if not priced:
                    no_price_brands.append(str(r.get("Brand_ID")))

                # 各档占比 = 该档 SKU 数 / 合计 SKU（C/E/G/I ÷ K）
                for pct_col, sku_col in zip(PCT_COLS, SKU_COLS):
                    ws.cell(
                        row=row, column=pct_col,
                        value=f"=IF($K{row}=0,0,{get_column_letter(sku_col)}{row}/$K{row})",
                    ).number_format = "0.00%"
                # 呆滞率 = (91-180天 + >180天) / 合计 SKU → (G+I)/K
                ws.cell(
                    row=row, column=COL_SLOW,
                    value=f"=IF($K{row}=0,0,(G{row}+I{row})/$K{row})",
                ).number_format = "0.00%"

                for c in range(1, ncol + 1):
                    cell = ws.cell(row=row, column=c)
                    cell.font = FONT_DATA
                    cell.alignment = ALIGN_CENTER
                    cell.border = THIN_BORDER
                # 无价格品牌：金额列在统一套用 FONT_DATA 后再置灰
                if not priced:
                    for c in AMT_COLS + (COL_TOTAL_AMT,):
                        ws.cell(row=row, column=c).font = FONT_NODATA
                row += 1
            total_row = row

        # 合计
        ws.cell(row=total_row, column=1, value="合计 Total")
        ws.merge_cells(f"A{total_row}:B{total_row}")
        if rows:
            # C~L：四档 SKU / 四档金额 / 合计 SKU / 合计金额 逐列求和
            for c in range(3, COL_TOTAL_AMT + 1):
                col_letter = get_column_letter(c)
                ws.cell(row=total_row, column=c,
                        value=f"=SUM({col_letter}{start_row}:{col_letter}{total_row - 1})")
            # 合计占比按整体计算，而非各行平均
            for pct_col, sku_col in zip(PCT_COLS, SKU_COLS):
                sku_letter = get_column_letter(sku_col)
                ws.cell(
                    row=total_row, column=pct_col,
                    value=f"=IF($K{total_row}=0,0,{sku_letter}{total_row}/$K{total_row})",
                ).number_format = "0.00%"
            ws.cell(
                row=total_row, column=COL_SLOW,
                value=f"=IF($K{total_row}=0,0,(G{total_row}+I{total_row})/$K{total_row})",
            ).number_format = "0.00%"

        for c in range(1, ncol + 1):
            cell = ws.cell(row=total_row, column=c)
            cell.font = FONT_TOTAL
            cell.alignment = ALIGN_CENTER
            cell.fill = PatternFill(start_color=COLOR_TOTAL_BG, end_color=COLOR_TOTAL_BG, fill_type="solid")
            cell.border = THIN_BORDER
            if c in SKU_COLS or c == COL_TOTAL_SKU:
                cell.number_format = "#,##0"
            elif c in AMT_COLS or c == COL_TOTAL_AMT:
                cell.number_format = "#,##0.00"

        # 脚注：说明金额口径与无价格品牌
        last_row = total_row
        if no_price_brands:
            note_row = total_row + 1
            ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=ncol)
            c = ws.cell(
                row=note_row, column=1,
                value=("注：金额 = 库存数量 × 建议零售价（adviceprice）。品牌 "
                       + " / ".join(no_price_brands)
                       + " 的商品在商品主数据中没有建议零售价，金额列显示 - 且不计入合计。"),
            )
            c.font = FONT_SMALL
            c.alignment = ALIGN_LEFT
            ws.row_dimensions[note_row].height = 18
            last_row = note_row

        # 31 天以上商品明细已拆到独立页「11 呆滞库存明细 Slow-moving Detail」
        # （2026-11-18），本页只保留品牌汇总，不再在下半部分重复渲染。
        widths = {1: 10, 2: 18}
        for c in SKU_COLS + (COL_TOTAL_SKU,):
            widths[c] = 14
        for c in AMT_COLS + (COL_TOTAL_AMT,):
            widths[c] = 17
        for c in PCT_COLS + (COL_SLOW,):
            widths[c] = 11
        for c in range(1, ncol + 1):
            ws.column_dimensions[get_column_letter(c)].width = widths.get(c, 14)
        ws.freeze_panes = "C4"

    # ============================================================
    # Sheet 11: 呆滞库存明细 Slow-moving Detail
    # ============================================================
    def add_slow_moving_detail_sheet(self, data=None):
        """Sheet 11: 31 天以上呆滞商品明细（独立页 · 单表头 · 连续数据行）。

        数据源: sheet_11_slow_moving.sql -> @query:slow_moving_detail（与页 10 同源）
        只列 31-90 / 91-180 / >180 三档，**0-30 天不显示**。

        2026-11-18 从页 10 下半部分拆出：不再按库龄档分段、不重复表头，
        改为「库龄档」列 + 一张连续表；排序 = 库龄档升序 → 档内库龄天数倒序
        → 品牌编码 → 商品编码（最老的在最前）。
        """
        ws = self.wb.create_sheet("11 呆滞库存明细 Slow-moving Detail")
        headers = [
            "库龄档\nAging Bucket",
            "品牌编码\nBrand Code", "品牌名称\nBrand Name",
            "商品编码\nItem No", "商品名称\nItem Name",
            "条码\nBarcode", "单位\nUnit",
            "库存数量\nInventory Qty", "库龄天数\nAging Days",
            "最近入库\nLast In Date", "最近出库\nLast Out Date",
            "建议零售价\nAdvice Price", "库存金额\nInventory Amount",
        ]
        ncol = len(headers)                 # 13（A~M）
        BUCKET_LABEL = {2: "31-90d", 3: "91-180d", 4: ">180d"}

        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
        c = ws.cell(row=1, column=1, value=(
            "呆滞库存明细  Slow-moving Detail"
            "（31 天以上商品 · 按库龄档升序 / 档内库龄天数倒序）"))
        c.font = FONT_TITLE
        c.fill = PatternFill(start_color=COLOR_TITLE_BG, end_color=COLOR_TITLE_BG, fill_type="solid")
        c.alignment = ALIGN_CENTER
        ws.row_dimensions[1].height = 25

        fill_hdr = PatternFill(start_color=COLOR_HEADER_BG,
                               end_color=COLOR_HEADER_BG, fill_type="solid")
        for i, h in enumerate(headers, 1):
            cell = ws.cell(row=2, column=i, value=h)
            cell.font = FONT_HEADER
            cell.alignment = ALIGN_CENTER
            cell.fill = fill_hdr
            cell.border = THIN_BORDER
        ws.row_dimensions[2].height = 28

        rows = self._extract_rows(data, "slow_moving_detail")
        items: List[tuple] = []
        for r in rows:
            try:
                bucket = int(r.get("Aging_Bucket"))
            except (TypeError, ValueError):
                continue
            if bucket not in BUCKET_LABEL:      # 0/1 = 30 天内，不列出
                continue
            items.append((bucket, r))
        items.sort(key=lambda t: (
            t[0],
            -int(t[1].get("Aging_Over_Days") or 0),
            str(t[1].get("Brand_ID") or ""),
            str(t[1].get("Item_No") or ""),
        ))

        start_row = 3
        row = start_row
        if not items:
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)
            c = ws.cell(row=row, column=1,
                        value="暂无 31 天以上呆滞商品  No items older than 30 days")
            c.font = FONT_DATA
            c.alignment = ALIGN_CENTER
            c.border = THIN_BORDER
            row += 1
        else:
            for bucket, r in items:
                price = float(r.get("adviceprice") or 0)
                ws.cell(row=row, column=1, value=BUCKET_LABEL[bucket])
                ws.cell(row=row, column=2, value=r.get("Brand_ID"))
                ws.cell(row=row, column=3, value=(r.get("Brand_Name") or "").strip())
                ws.cell(row=row, column=4, value=r.get("Item_No"))
                ws.cell(row=row, column=5, value=(r.get("Item_Name") or "").strip())
                ws.cell(row=row, column=6, value=r.get("Barcode"))
                ws.cell(row=row, column=7, value=(r.get("Unit") or "").strip())
                ws.cell(row=row, column=8,
                        value=float(r.get("Inventory_Qty") or 0)).number_format = "#,##0"
                ws.cell(row=row, column=9,
                        value=int(r.get("Aging_Over_Days") or 0)).number_format = "#,##0"
                for col, key in ((10, "Last_In_Date"), (11, "Last_Out_Date")):
                    v = r.get(key)
                    if isinstance(v, datetime):
                        v = v.date()
                    ws.cell(row=row, column=col, value=v).number_format = "yyyy-mm-dd"
                ws.cell(row=row, column=12, value=price).number_format = "#,##0.00"
                # 无建议零售价（如 Hooga 1999）：金额显示 - 并置灰，与页 10 口径一致
                priced = price > 0
                amt_cell = ws.cell(
                    row=row, column=13,
                    value=float(r.get("Inventory_Amount") or 0) if priced else NO_DATA)
                if priced:
                    amt_cell.number_format = "#,##0.00"
                else:
                    amt_cell.font = FONT_NODATA

                for col in range(1, ncol + 1):
                    cell = ws.cell(row=row, column=col)
                    if not (col == 13 and not priced):
                        cell.font = FONT_DATA
                    cell.alignment = ALIGN_CENTER
                    cell.border = THIN_BORDER
                row += 1

        # 合计行：SKU 数（明细行数）+ 库存数量 + 库存金额
        total_row = row
        label = (f"合计 Total　·　{len(items):,} 个 SKU" if items else "合计 Total")
        ws.cell(row=total_row, column=1, value=label)
        ws.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=7)
        if items:
            ws.cell(row=total_row, column=8,
                    value=f"=SUM(H{start_row}:H{total_row - 1})").number_format = "#,##0"
            ws.cell(row=total_row, column=13,
                    value=f"=SUM(M{start_row}:M{total_row - 1})").number_format = "#,##0.00"
        for col in range(1, ncol + 1):
            cell = ws.cell(row=total_row, column=col)
            cell.font = FONT_TOTAL
            cell.alignment = ALIGN_CENTER
            cell.fill = PatternFill(start_color=COLOR_TOTAL_BG,
                                    end_color=COLOR_TOTAL_BG, fill_type="solid")
            cell.border = THIN_BORDER

        note_row = total_row + 1
        ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=ncol)
        c = ws.cell(row=note_row, column=1, value=(
            "注：仅列 31 天以上商品（0-30 天不列出）；SKU 数 = 明细行数。"
            "金额 = 库存数量 × 建议零售价（adviceprice），"
            "商品主数据中无建议零售价的品牌金额显示 - 且不计入合计。"))
        c.font = FONT_SMALL
        c.alignment = ALIGN_LEFT
        ws.row_dimensions[note_row].height = 18

        widths = {1: 12, 2: 10, 3: 20, 4: 15, 5: 34, 6: 16, 7: 8,
                  8: 12, 9: 11, 10: 12, 11: 12, 12: 13, 13: 15}
        for col in range(1, ncol + 1):
            ws.column_dimensions[get_column_letter(col)].width = widths.get(col, 14)
        ws.freeze_panes = "C3"

        return ws

    # ============================================================
    # Sheet: 1 集装箱跟踪 Container Tracking
    # ============================================================
    def add_container_tracking_sheet(self, data=None):
        """
        集装箱跟踪（按验收单 + 品牌，分「未完成 / 已完成」两段渲染）。

        数据来源: sheet_16_container_tracking.sql -> @query:container_tracking
        一行 = 一张验收单 × 一个品牌；区间为滚动 30 天含当天，按单据首次验收日
        Receive_Date = DATE(MIN(t2.editdate)) 归集。

        版式（按用户确认）:
            第一部分「未完成 INSPECTING」(flag=0)：所有品牌在一起，单一表头、连续数据行，
                不合并品牌单元格、不插空白行；按品牌编码 → 验收日期 → DHA 单号排序。
            第二部分「已完成 COMPLETED」(flag=100)：按品牌分组，每个品牌一个独立块，
                块内自带表头，A/B 列（品牌编码 / 名称）同块纵向合并并沿用表头浅蓝，
                块间留 1 个完全空白行；品牌按编码升序，未分类（-1）置末。
            「Po单号」按确认原样取 t1.note（备注描述文本，不是纯 PO 号）。
            超期预警：未完成段中 (报表基准日 - Receive_Date).days > 5 的行，
                A~M 整行填浅红 FFC7CE + 深红字 9C0006（含状态列），保留边框与数字格式；
                已完成段与此无关，保持原样。
        """
        sheet_name = "1 集装箱跟踪 Container Tracking"
        ws = self.wb.create_sheet(sheet_name)
        last_col = 13

        fill_header = PatternFill(start_color=COLOR_HEADER_BG,
                                  end_color=COLOR_HEADER_BG, fill_type="solid")
        fill_band = PatternFill(start_color=COLOR_DARK_BLUE,
                                end_color=COLOR_DARK_BLUE, fill_type="solid")
        fill_inspecting = PatternFill(start_color=COLOR_TOTAL_BG,
                                      end_color=COLOR_TOTAL_BG, fill_type="solid")
        fill_completed = PatternFill(start_color=COLOR_THIS_WEEK,
                                     end_color=COLOR_THIS_WEEK, fill_type="solid")

        headers = [
            "品牌编码\nBrand Code", "品牌名称\nBrand Name",
            "验收状态\nStatus", "DHA单号\nDHA No", "Po单号\nPO No",
            "集装箱\nContainer No", "验收日期\nReceive Date",
            "开始验收时间\nBegin Receiving", "结束验收时间\nEnd Receiving",
            "关单时间\nClose Date", "PO数量\nPO Qty",
            "验收数量\nReceived Qty", "差异数量\nDiff Qty",
        ]
        DATE_FMT = "yyyy-mm-dd"
        DATETIME_FMT = "yyyy-mm-dd hh:mm:ss"

        # ---------- 行 1: 标题 ----------
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
        cell = ws.cell(row=1, column=1, value="① 集装箱跟踪  Container Tracking")
        cell.font = FONT_TITLE
        cell.fill = PatternFill(start_color=COLOR_TITLE_BG,
                                end_color=COLOR_TITLE_BG, fill_type="solid")
        cell.alignment = ALIGN_CENTER
        ws.row_dimensions[1].height = 26

        # ---------- 行 2: 口径副标题 ----------
        rd = getattr(self, "report_date", None) or datetime.now()
        if isinstance(rd, datetime):
            rd = rd.date()
        d_start = rd - timedelta(days=29)
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=last_col)
        cell = ws.cell(
            row=2, column=1,
            value=(f"一、二段按单据首次验收日 Receive_Date 归集 · 滚动 30 天含当天 "
                   f"（{d_start:%Y-%m-%d} ~ {rd:%Y-%m-%d}）   ｜   "
                   "未完成：全部品牌连续显示   ｜   已完成：按品牌分块（块间留空白行）   ｜   "
                   "第三段月度收货统计：近 12 个自然月（每月 1 号至月末），品牌为行、月份为列   ｜   "
                   "Po单号取验收单备注 note；排除 flag=99 作废单与货主 W90"),
        )
        cell.font = FONT_SMALL
        cell.alignment = ALIGN_LEFT
        ws.row_dimensions[2].height = 32

        # ---------- 行 3: 英文副标题（与上行中文逐句对应） ----------
        ws.merge_cells(start_row=3, start_column=1, end_row=3, end_column=last_col)
        cell = ws.cell(
            row=3, column=1,
            value=(f"Parts 1 & 2 grouped by first receiving date Receive_Date \u00b7 rolling 30 days "
                   f"including today ({d_start:%Y-%m-%d} ~ {rd:%Y-%m-%d})   |   "
                   "Inspecting: all brands in one continuous list   |   "
                   "Completed: grouped by brand (blank row between blocks)   |   "
                   "Part 3 monthly container receipts: last 12 calendar months "
                   "(1st to month end), brands as rows, months as columns   |   "
                   "PO No taken from receiving-sheet remark note; flag=99 voided sheets and "
                   "owner W90 excluded"),
        )
        cell.font = FONT_SMALL
        cell.alignment = ALIGN_LEFT
        cell.fill = PatternFill(start_color=COLOR_GUIDE_BG,
                                end_color=COLOR_GUIDE_BG, fill_type="solid")
        ws.row_dimensions[3].height = 32

        rows = self._extract_rows(data, "container_tracking")

        def _num(v):
            try:
                return float(v) if v is not None else None
            except (TypeError, ValueError):
                return None

        def _receive_date(r):
            """Receive_Date 归一为 date：pymysql 返回 date/datetime，也可能是字符串。"""
            v = r.get("Receive_Date")
            if isinstance(v, datetime):
                return v.date()
            if isinstance(v, date):
                return v
            if isinstance(v, str):
                try:
                    return date.fromisoformat(v.strip()[:10])
                except ValueError:
                    return None
            return None

        def _overdue(r):
            """未完成且验收日期距报表基准日超过 5 天（严格 > 5，第 6 天起）。"""
            if str(r.get("Flag") or "").upper() != "INSPECTING":
                return False
            d = _receive_date(r)
            return d is not None and (rd - d).days > 5

        def _brand_code(r):
            c = r.get("Brand_ID")
            return -1 if c is None else c

        def _brand_sort_key(c):
            return (1, "", "") if c == -1 else (0, str(type(c).__name__), str(c))

        def _row_sort(r):
            c = _brand_code(r)
            return (_brand_sort_key(c), str(r.get("Receive_Date") or ""),
                    str(r.get("Dha_No") or ""))

        def _band(row, text):
            ws.merge_cells(start_row=row, start_column=1,
                           end_row=row, end_column=last_col)
            c = ws.cell(row=row, column=1, value=text)
            c.font = FONT_DASH_BAND
            c.fill = fill_band
            c.alignment = ALIGN_LEFT
            ws.row_dimensions[row].height = 24

        def _write_header(row):
            for c, h in enumerate(headers, 1):
                cell = ws.cell(row=row, column=c, value=h)
                cell.font = FONT_HEADER
                cell.alignment = ALIGN_CENTER
                cell.fill = fill_header
                cell.border = THIN_BORDER
            ws.row_dimensions[row].height = 32

        def _write_data(row, r, code, name, merged=False, overdue=False):
            values = [
                "未分类" if code == -1 else code,
                (name or "").strip() or ("未分类 Unclassified" if code == -1 else ""),
                r.get("Flag") or "",
                r.get("Dha_No") or "",
                r.get("Po_NO") or "",
                r.get("Container_No") or "",
                r.get("Receive_Date"),
                r.get("Begin_Receiving_Date"),
                r.get("End_Receiving_Date"),
                r.get("Close_Date"),
                _num(r.get("Po_Qty")),
                _num(r.get("Receive_Qty")),
                _num(r.get("Dif_Qty")),
            ]
            for c, v in enumerate(values, 1):
                cell = ws.cell(row=row, column=c, value=v)
                cell.font = (FONT_OVERDUE if overdue
                             else (FONT_HEADER if (merged and c <= 2) else FONT_DATA))
                cell.alignment = ALIGN_LEFT if c == 5 else ALIGN_CENTER
                cell.border = THIN_BORDER
                if overdue:
                    cell.fill = FILL_OVERDUE
                elif merged and c <= 2:
                    cell.fill = fill_header
                if c == 7:
                    cell.number_format = DATE_FMT
                elif c in (8, 9, 10):
                    cell.number_format = DATETIME_FMT
                elif c in (11, 12, 13):
                    cell.number_format = "#,##0"
            # 状态列：未完成浅黄 / 已完成浅绿；超期未完成行整行浅红（含状态列）
            sc = ws.cell(row=row, column=3)
            sc.fill = (FILL_OVERDUE if overdue
                       else (fill_inspecting if r.get("Flag") == "INSPECTING"
                             else fill_completed))
            ws.row_dimensions[row].height = 20

        def _empty(row, text):
            ws.merge_cells(start_row=row, start_column=1,
                           end_row=row, end_column=last_col)
            c = ws.cell(row=row, column=1, value=text)
            c.font = FONT_DATA
            c.alignment = ALIGN_CENTER
            c.border = THIN_BORDER

        inspecting = [r for r in rows if str(r.get("Flag") or "").upper() == "INSPECTING"]
        completed = [r for r in rows if str(r.get("Flag") or "").upper() != "INSPECTING"]

        # ---------- 第一部分：未完成，所有品牌在一起 ----------
        row = 4
        _band(row, f"一、未完成 INSPECTING（flag = 0）   ·   共 {len(inspecting)} 单"
                   f"   ·   浅红行 = 验收日期距 {rd:%Y-%m-%d} 超过 5 天（滞留预警）")
        row += 1
        _write_header(row)
        row += 1
        if not inspecting:
            _empty(row, "暂无未完成验收单  No inspecting sheets in this period")
            row += 1
        else:
            for r in sorted(inspecting, key=_row_sort):
                _write_data(row, r, _brand_code(r), r.get("Brand_Name"),
                            merged=False, overdue=_overdue(r))
                row += 1

        # 两段之间留 1 个空白行做视觉分隔
        row += 1

        # ---------- 第二部分：已完成，按品牌分块 ----------
        _band(row, f"二、已完成 COMPLETED（flag = 100）   ·   共 {len(completed)} 单 · 按品牌分组")
        row += 1
        if not completed:
            _write_header(row)
            row += 1
            _empty(row, "暂无已完成验收单  No completed sheets in this period")
            row += 1
        else:
            groups: Dict[Any, List[Dict[str, Any]]] = {}
            brand_names: Dict[Any, str] = {}
            for r in completed:
                code = _brand_code(r)
                groups.setdefault(code, []).append(r)
                nm = str(r.get("Brand_Name") or "").strip()
                if nm:
                    brand_names.setdefault(code, nm)

            for idx, code in enumerate(sorted(groups.keys(), key=_brand_sort_key)):
                if idx > 0:
                    row += 1                      # 各品牌之间 1 个完全空白行
                _write_header(row)
                row += 1
                first_data_row = row
                for r in sorted(groups[code], key=_row_sort):
                    _write_data(row, r, code, brand_names.get(code, ""), merged=True)
                    row += 1
                last_data_row = row - 1
                # A/B 列同品牌纵向合并；合并区内部显式补样式，避免预览器白底
                if last_data_row > first_data_row:
                    for col in (1, 2):
                        ws.merge_cells(start_row=first_data_row, start_column=col,
                                       end_row=last_data_row, end_column=col)
                        for rr in range(first_data_row + 1, last_data_row + 1):
                            ic = ws.cell(row=rr, column=col)
                            ic.font = FONT_HEADER
                            ic.alignment = ALIGN_CENTER
                            ic.fill = fill_header
                            ic.border = THIN_BORDER

        # ---------- 第三部分：集装箱月度收货统计（品牌为行 · 月份为列）----------
        # 数据来源: 同文件 @query:monthly_container（与上面两段同一批验收单，
        # 只是不加 30 天窗口，改为按**自然月**取近 12 个月；箱量只统计标准箱号）。
        # 月份列由报表基准日生成固定 12 个（1 号~月末），
        # 即使某月全品牌都没有箱号（SQL 不返回该月）也不会少一列。
        row += 1
        monthly_rows = self._extract_rows(data, "monthly_container")
        months: List[str] = []
        for i in range(11, -1, -1):
            y, m = rd.year, rd.month - i
            while m <= 0:
                m += 12
                y -= 1
            months.append(f"{y}-{m:02d}")

        # 分区条宽度按月度块实际列数合并（12 个月份列 → A:R）
        band_last_col = (2 + len(months) + 1) if months else last_col
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=band_last_col)
        c = ws.cell(row=row, column=1,
                    value=(f"三、集装箱月度收货统计 MONTHLY CONTAINER RECEIPTS"
                           f"   ·   品牌为行、月份为列   ·   值为去重标准箱号数"
                           f"（4 位大写字母 + 数字）   ·   近 {len(months)} 个自然月"
                           f"（{months[0]} ~ {months[-1]}，每月 1 号至月末）"))
        c.font = FONT_DASH_BAND
        c.fill = fill_band
        c.alignment = ALIGN_LEFT
        ws.row_dimensions[row].height = 24
        row += 1

        if not months:
            _empty(row, "暂无集装箱月度收货数据  No monthly container data")
            row += 1
        else:
            last_m_col = 2 + len(months)          # 最后一个月份列
            total_col = last_m_col + 1            # 合计列

            # 表头
            ws.cell(row=row, column=1, value="品牌编码\nBrand Code")
            ws.cell(row=row, column=2, value="品牌名称\nBrand Name")
            for i, m in enumerate(months):
                ws.cell(row=row, column=3 + i, value=m)
            ws.cell(row=row, column=total_col, value="合计\nTotal")
            for ci in range(1, total_col + 1):
                cell = ws.cell(row=row, column=ci)
                cell.font = FONT_HEADER
                cell.alignment = ALIGN_CENTER
                cell.fill = fill_header
                cell.border = THIN_BORDER
            ws.row_dimensions[row].height = 32
            row += 1

            # 聚合 {brand_code: {name, vals{month: 箱量}}}
            monthly_agg: Dict[Any, Dict[str, Any]] = {}
            for r in monthly_rows:
                code = _brand_code(r)
                info = monthly_agg.setdefault(
                    code, {"name": str(r.get("Brand_Name") or "").strip(), "vals": {}}
                )
                if not info["name"]:
                    info["name"] = str(r.get("Brand_Name") or "").strip()
                m = str(r.get("month") or "").strip()
                if m:
                    info["vals"][m] = info["vals"].get(m, 0) + int(_num(r.get("Container_Count")) or 0)

            data_first = row
            month_tot = {m: 0 for m in months}
            for code in sorted(monthly_agg.keys(), key=_brand_sort_key):
                info = monthly_agg[code]
                ws.cell(row=row, column=1,
                        value="未分类" if code == -1 else code)
                ws.cell(row=row, column=2,
                        value=info["name"] or ("未分类 Unclassified" if code == -1 else ""))
                row_tot = 0
                for i, m in enumerate(months):
                    v = int(info["vals"].get(m, 0))
                    row_tot += v
                    month_tot[m] += v
                    ws.cell(row=row, column=3 + i, value=v).number_format = "#,##0"
                ws.cell(row=row, column=total_col,
                        value=row_tot).number_format = "#,##0"
                for ci in range(1, total_col + 1):
                    cell = ws.cell(row=row, column=ci)
                    cell.font = FONT_DATA
                    cell.alignment = ALIGN_LEFT if ci <= 2 else ALIGN_CENTER
                    cell.border = THIN_BORDER
                ws.row_dimensions[row].height = 20
                row += 1

            # 合计行：各月求和 + 总计（每只箱只属一个品牌，可直接相加）
            ws.cell(row=row, column=1, value="合计 Total")
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=2)
            grand = 0
            for i, m in enumerate(months):
                ws.cell(row=row, column=3 + i,
                        value=month_tot[m]).number_format = "#,##0"
                grand += month_tot[m]
            ws.cell(row=row, column=total_col, value=grand).number_format = "#,##0"
            for ci in range(1, total_col + 1):
                cell = ws.cell(row=row, column=ci)
                cell.font = FONT_TOTAL
                cell.alignment = ALIGN_LEFT if ci <= 2 else ALIGN_CENTER
                cell.fill = FILL_OV_TOTAL
                cell.border = THIN_BORDER
            ws.row_dimensions[row].height = 20

        # ---------- 列宽 / 冻结 ----------
        # A~M 需同时照顾上面两段明细表与下面月度矩阵：
        # 把「Po单号」(E) 由 44 收窄到 26、三个时间列由 21 收到 18，
        # 使月度块的月份列宽落在 13~26 区间，不至于出现一根 44 宽的月份列。
        widths = [12, 20, 14, 22, 26, 18, 13, 18, 18, 18, 13, 13, 13]
        for c, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(c)].width = w
        # 月度块可能超过 M 列（月份多时），新增列统一 13
        for c in range(14, 40):
            ws.column_dimensions[get_column_letter(c)].width = 13
        ws.freeze_panes = "C4"
        return ws

    # ============================================================
    # 特殊 Sheet: 配送满足率 Fill Rate
    # ============================================================
    def add_fill_rate_sheet(self, data=None):
        """Sheet 14: 配送满足率"""
        ws = self.wb.create_sheet("14 配送满足率 Fill Rate")
        ws.append(["⑭ 配送满足率 Fill Rate（按门店 / 品牌 / 月份明细，件数口径 + 行口径）"])
        ws.merge_cells("A1:M1")
        ws["A1"].font = FONT_TITLE
        ws["A1"].fill = PatternFill(start_color=COLOR_TITLE_BG, end_color=COLOR_TITLE_BG, fill_type="solid")
        ws["A1"].alignment = ALIGN_CENTER
        ws.row_dimensions[1].height = 25

        headers = [
            "门店编码\nStore Code", "门店名称\nStore Name",
            "品牌编码\nBrand Code", "品牌名称\nBrand Name",
            "月份\nMonth", "订单总量\nOrdered", "分配总量\nAllocated",
            "配送总量\nDelivered", "分配满足率%\nAlloc Fill Rate", "配送满足率%\nDeliv Fill Rate",
            # 2026-11-11 新增：行口径三列
            "订单行数\nOrder Lines", "配送满足行数\nDelivered Lines",
            "配送行数满足率%\nLine Fill Rate",
        ]
        ws.append(headers)
        for c, h in enumerate(headers, 1):
            cell = ws.cell(row=2, column=c, value=h)
            cell.font = FONT_HEADER
            cell.alignment = ALIGN_CENTER
            cell.fill = PatternFill(start_color=COLOR_HEADER_BG, end_color=COLOR_HEADER_BG, fill_type="solid")
            cell.border = THIN_BORDER

        # ---------- 数据行 ----------
        rows = self._extract_rows(data, "fill_rate")
        start_row = 3
        if not rows:
            ws.cell(row=start_row, column=1, value="暂无配送满足率数据")
            ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=13)
            cell = ws.cell(row=start_row, column=1)
            cell.font = FONT_DATA
            cell.alignment = ALIGN_CENTER
            cell.border = THIN_BORDER
            total_row = start_row + 1
        else:
            def _brand_of(rec) -> str:
                """品牌编码归一：NULL / 空串统一为 ""（后续归入「未分类」）"""
                b = rec.get("brand_code")
                return "" if b is None or str(b).strip() == "" else str(b).strip()

            def _brand_order(b: str):
                """数字编码按数值升序 → 其他编码 → 未分类固定最后"""
                if b == "":
                    return (2, 0, "")
                try:
                    return (0, int(b), "")
                except (TypeError, ValueError):
                    return (1, 0, b)

            rows = sorted(
                rows,
                key=lambda r: (
                    str(r.get("store_code") or ""),
                    _brand_order(_brand_of(r)),
                    str(r.get("month") or ""),
                ),
            )
            row = start_row
            for r in rows:
                bcode = _brand_of(r)
                ws.cell(row=row, column=1, value=r.get("store_code"))
                ws.cell(row=row, column=2, value=r.get("store_name"))
                # 品牌为空（HOOGA / QATAR HOOGA 等无品牌编码的门店）归入「未分类」，
                # 与 Guide 说明及各明细页口径一致，避免出现空白品牌列
                ws.cell(row=row, column=3,
                        value="未分类 Unclassified" if bcode == "" else r.get("brand_code"))
                ws.cell(row=row, column=4,
                        value="" if bcode == "" else r.get("brand_name"))
                ws.cell(row=row, column=5, value=r.get("month"))
                for c, key in ((6, "ordered"), (7, "allocated"), (8, "delivered")):
                    ws.cell(row=row, column=c, value=float(r.get(key) or 0)).number_format = "#,##0"
                for c, key in ((9, "alloc_fill_rate"), (10, "deliv_fill_rate")):
                    ws.cell(row=row, column=c, value=float(r.get(key) or 0)).number_format = "0.00%"
                # 行口径：订单行数 / 配送满足行数（整数）+ 配送行数满足率（百分比）
                for c, key in ((11, "order_line_count"), (12, "delivered_line_count")):
                    ws.cell(row=row, column=c, value=float(r.get(key) or 0)).number_format = "#,##0"
                ws.cell(row=row, column=13,
                        value=float(r.get("delivery_line_fill_rate") or 0)).number_format = "0.00%"
                for c in range(1, 14):
                    cell = ws.cell(row=row, column=c)
                    cell.font = FONT_DATA
                    cell.alignment = ALIGN_CENTER
                    cell.border = THIN_BORDER
                row += 1
            total_row = row

        # ---------- 合计行（满足率按整体重算，不是各行平均）----------
        ws.cell(row=total_row, column=1, value="合计 Total")
        ws.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=5)
        if rows:
            for c in (6, 7, 8, 11, 12):
                col_letter = get_column_letter(c)
                ws.cell(
                    row=total_row, column=c,
                    value=f"=SUM({col_letter}{start_row}:{col_letter}{total_row - 1})",
                )
            ws.cell(
                row=total_row, column=9,
                value=f"=IF($F{total_row}=0,0,$G{total_row}/$F{total_row})",
            )
            ws.cell(
                row=total_row, column=10,
                value=f"=IF($F{total_row}=0,0,$H{total_row}/$F{total_row})",
            )
            # 行口径合计：满足行数 ÷ 订单行数（按整体重算，不是各行平均）
            ws.cell(
                row=total_row, column=13,
                value=f"=IF($K{total_row}=0,0,$L{total_row}/$K{total_row})",
            )
        for c in range(1, 14):
            cell = ws.cell(row=total_row, column=c)
            cell.font = FONT_TOTAL
            cell.alignment = ALIGN_CENTER
            cell.fill = PatternFill(start_color=COLOR_TOTAL_BG, end_color=COLOR_TOTAL_BG, fill_type="solid")
            cell.border = THIN_BORDER
            if c in (6, 7, 8, 11, 12):
                cell.number_format = "#,##0"
            elif c in (9, 10, 13):
                cell.number_format = "0.00%"

        # 列宽 / 冻结
        ws.column_dimensions["A"].width = 12
        ws.column_dimensions["B"].width = 20
        ws.column_dimensions["C"].width = 12
        ws.column_dimensions["D"].width = 16
        ws.column_dimensions["E"].width = 11
        for c in range(6, 14):
            ws.column_dimensions[get_column_letter(c)].width = 14
        ws.freeze_panes = "A3"

    # ============================================================
    # 特殊 Sheet: 配送满足率分析 Fill Rate Analysis
    # ============================================================
    def add_fill_rate_analysis_sheet(self, data=None):
        """Sheet 15: 配送满足率分析（交叉表：门店·品牌 × 月份）"""
        ws = self.wb.create_sheet("15 配送满足率分析 Fill Rate Analysis")

        # 固定列头
        fixed_headers = [
            "门店编码\nStore Code", "门店名称\nStore Name",
            "品牌编码\nBrand Code", "品牌名称\nBrand Name"
        ]
        # 12 个月份列（从报表基准日所在月往前推11个月，共12个月）
        # 用 report_date 而非 datetime.now()：--base-date 补生成历史报表时列窗口也跟着走
        now = getattr(self, "report_date", None) or datetime.now()
        months = []
        for i in range(11, -1, -1):
            year = now.year
            month = now.month - i
            while month <= 0:
                month += 12
                year -= 1
            months.append(f"{year}-{month:02d}")

        # 末列「配送满足率%」已按需求删除，只保留 年度合计 / 月均
        headers = fixed_headers + months + ["年度合计\nAnnual", "月均\nMonthly Avg"]

        ws.append(["⑮ 配送满足率分析 Fill Rate Analysis（门店 × 品牌 × 月份交叉，值为配送行数满足率%）　注：「-」= 该月无出库记录，非满足率 0%"])
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
        ws["A1"].font = FONT_TITLE
        ws["A1"].fill = PatternFill(start_color=COLOR_TITLE_BG, end_color=COLOR_TITLE_BG, fill_type="solid")
        ws["A1"].alignment = ALIGN_CENTER
        ws.row_dimensions[1].height = 25

        ws.append(headers)
        for c, h in enumerate(headers, 1):
            cell = ws.cell(row=2, column=c, value=h)
            cell.font = FONT_HEADER
            cell.alignment = ALIGN_CENTER
            cell.fill = PatternFill(start_color=COLOR_HEADER_BG, end_color=COLOR_HEADER_BG, fill_type="solid")
            cell.border = THIN_BORDER

        # 列宽
        ws.column_dimensions["A"].width = 14
        ws.column_dimensions["B"].width = 14
        ws.column_dimensions["C"].width = 14
        ws.column_dimensions["D"].width = 14
        for c in range(5, len(headers) + 1):
            ws.column_dimensions[get_column_letter(c)].width = 12

        # 数据透视处理
        if data and "fill_rate_analysis" in data:
            rows = data["fill_rate_analysis"]
            # 构建透视字典: {(store_code, brand_code): {info_dict, month_values}}
            # 分组键统一转成字符串：SQL 的 NULL 会返回 None，若直接进 sorted()
            # 会报 `'<' not supported between instances of 'int' and 'NoneType'`
            # （2026-10-28 出现：HOOGA 门店 brand_code 为 NULL 的 32 行）；
            # 顺带把「同一编码以数字/字符串两种类型出现」合并成一行。
            def _sk(v):
                return "" if v is None else str(v).strip()

            pivot = {}
            for row in rows:
                key = (_sk(row.get("store_code")), _sk(row.get("brand_code")))
                if key not in pivot:
                    # 品牌为空归入「未分类 Unclassified」，与各明细页口径一致
                    pivot[key] = {
                        "store_code": key[0],
                        "store_name": row.get("store_name") or "",
                        "brand_code": "未分类 Unclassified" if key[1] == "" else key[1],
                        "brand_name": "" if key[1] == "" else (row.get("brand_name") or ""),
                        "months": {},
                        # 年度合计按行数重算需要保留分子/分母
                        "lines": {},
                        "delivered": {},
                    }
                month = row.get("month", "")
                # 2026-11-11 起改为行口径：配送行数满足率
                rate = row.get("delivery_line_fill_rate")
                if month:
                    pivot[key]["months"][month] = rate
                    pivot[key]["lines"][month] = float(row.get("order_line_count") or 0)
                    pivot[key]["delivered"][month] = float(row.get("delivered_line_count") or 0)

            def _brand_order(brand: str):
                """品牌排序：数字编码按数值升序 → 其他编码 → 未分类固定最后"""
                if brand == "":
                    return (2, 0, "")
                try:
                    return (0, int(brand), "")
                except (TypeError, ValueError):
                    return (1, 0, brand)

            # 写入数据行
            current_row = 3
            for key in sorted(pivot.keys(), key=lambda k: (k[0], _brand_order(k[1]))):
                info = pivot[key]
                ws.cell(row=current_row, column=1, value=info["store_code"])
                ws.cell(row=current_row, column=2, value=info["store_name"])
                ws.cell(row=current_row, column=3, value=info["brand_code"])
                ws.cell(row=current_row, column=4, value=info["brand_name"])

                # 各月份值（无出库记录的月份写 "-"，与「真实 0%」区分开）
                # month_values 仅用于「月均」（各月满足率的算术平均）
                month_values = []
                non_null = 0
                for idx, m in enumerate(months, start=5):
                    val = info["months"].get(m)
                    if val is None:
                        cell = ws.cell(row=current_row, column=idx, value=NO_DATA)
                        cell.number_format = "General"
                        month_values.append(0.0)
                    else:
                        cell = ws.cell(row=current_row, column=idx, value=val)
                        cell.number_format = "0.00%"
                        non_null += 1
                        month_values.append(round(float(val) * 100, 2) / 100)

                # 年度合计：按**行数重算**（窗口内 Σ满足行数 ÷ Σ订单行数），
                # 不再把 12 个月的百分比直接相加（那样会得出 1159% 这种无意义值）
                annual_col = 5 + len(months)
                tot_lines = sum(info["lines"].get(m, 0.0) for m in months)
                tot_deliv = sum(info["delivered"].get(m, 0.0) for m in months)
                if tot_lines > 0:
                    ws.cell(row=current_row, column=annual_col,
                            value=round(tot_deliv / tot_lines, 4)).number_format = "0.00%"
                else:
                    ws.cell(row=current_row, column=annual_col,
                            value=NO_DATA).number_format = "General"

                # 月均（按有数据的月份数平均），按百分比显示、% 前 2 位小数
                avg_col = annual_col + 1
                if non_null:
                    avg_val = round(sum(month_values) / non_null, 4)
                    ws.cell(row=current_row, column=avg_col,
                            value=avg_val).number_format = "0.00%"
                else:
                    ws.cell(row=current_row, column=avg_col,
                            value=NO_DATA).number_format = "General"

                # 样式（"-" 用浅灰，弱化显示）
                for c in range(1, len(headers) + 1):
                    cell = ws.cell(row=current_row, column=c)
                    cell.font = FONT_NODATA if cell.value == NO_DATA else FONT_DATA
                    cell.alignment = ALIGN_CENTER
                    cell.border = THIN_BORDER

                current_row += 1

    # ============================================================
    # 特殊 Sheet: 品牌配送满足率分析 Brand Fill Rate Analysis
    # ============================================================
    def add_brand_fill_rate_sheet(self, data=None, name: Optional[str] = None):
        """
        Sheet 16: 品牌配送满足率分析（2026-11-11 新增）

        数据来源: sheet_17_brand_fill_rate.sql -> @query:brand_fill_rate
        口径: 只按 品牌 × 月份 聚合（不拆门店），行口径
              order_line_count / delivered_line_count / delivery_line_fill_rate

        版式（按用户确认，2026-11-11 修订）:
            第一部分：**不分品牌分块**，所有品牌在一张表里 —— 品牌为行、月份为列，
                      单元格 = 配送行数满足率%（无出库记录的月份写 "-"）
            第二部分：全品牌同一张折线图（X = 月份，Y = 配送行数满足率%）
        """
        # 页签名受 Excel 31 字符上限约束，故英文名缩写为 Brand Fill Rate；
        # 完整名称见 A1 标题与 config.yml 的页名。
        ws = self.wb.create_sheet(name or "16 品牌配送满足率分析 Brand Fill Rate")

        # ---------- 12 个月窗口（与 13 页同口径，跟随报表基准日）----------
        now = getattr(self, "report_date", None) or datetime.now()
        months = []
        for i in range(11, -1, -1):
            year, month = now.year, now.month - i
            while month <= 0:
                month += 12
                year -= 1
            months.append(f"{year}-{month:02d}")
        month_set = set(months)

        rows = self._extract_rows(data, "brand_fill_rate")

        def _sk(v) -> str:
            return "" if v is None else str(v).strip()

        # ---------- 按品牌聚合 ----------
        # brands: {brand_code: {name, rate:{month: 满足率}}}
        brands: Dict[str, Dict[str, Any]] = {}
        for r in rows:
            b = _sk(r.get("brand_code"))
            info = brands.setdefault(
                b, {"name": (r.get("brand_name") or "").strip(), "rate": {}}
            )
            m = _sk(r.get("month"))
            if m in month_set:
                info["rate"][m] = r.get("delivery_line_fill_rate")

        def _brand_order(b: str):
            """数字编码按数值升序 → 其他编码 → 未分类固定最后"""
            if b == "":
                return (2, 0, "")
            try:
                return (0, int(b), "")
            except (TypeError, ValueError):
                return (1, 0, b)

        ordered = sorted(brands.keys(), key=_brand_order)

        # ---------- 列位置（月份列数决定总宽）----------
        first_month_col = 3
        last_col = first_month_col + len(months) - 1

        # ---------- 标题 ----------
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
        # 圈号前缀只在日报里用；周报复用本方法时页序不同，去掉 ⑯ 避免误导
        ws["A1"] = (f"{'' if name else '⑯ '}品牌配送满足率分析 Brand Fill Rate Analysis"
                    "（品牌 × 月份，配送行数满足率）")
        ws["A1"].font = FONT_TITLE
        ws["A1"].fill = PatternFill(start_color=COLOR_TITLE_BG, end_color=COLOR_TITLE_BG, fill_type="solid")
        ws["A1"].alignment = ALIGN_CENTER
        ws.row_dimensions[1].height = 25

        # ---------- 第一部分：数据（品牌为行、月份为列，值 = 配送行数满足率%）----------
        band = 2
        ws.merge_cells(start_row=band, start_column=1, end_row=band, end_column=last_col)
        c = ws.cell(row=band, column=1,
                    value="第一部分　数据（品牌为行 · 月份为列，值为配送行数满足率%）")
        c.font = FONT_DASH_BAND
        c.fill = FILL_DARK_BLUE
        c.alignment = ALIGN_CENTER
        ws.row_dimensions[band].height = 22

        # 表头：品牌编码 / 品牌名称 + 12 个月份
        hdr_row = band + 1
        for ci, h in ((1, "品牌编码\nBrand Code"), (2, "品牌名称\nBrand Name")):
            cell = ws.cell(row=hdr_row, column=ci, value=h)
            cell.font = FONT_HEADER
            cell.alignment = ALIGN_CENTER
            cell.fill = PatternFill(start_color=COLOR_HEADER_BG,
                                    end_color=COLOR_HEADER_BG, fill_type="solid")
            cell.border = THIN_BORDER
        for i, m in enumerate(months):
            cell = ws.cell(row=hdr_row, column=first_month_col + i, value=m)
            cell.font = FONT_HEADER
            cell.alignment = ALIGN_CENTER
            cell.fill = PatternFill(start_color=COLOR_HEADER_BG,
                                    end_color=COLOR_HEADER_BG, fill_type="solid")
            cell.border = THIN_BORDER

        # 数据行：一个品牌一行，所有品牌连续排列（不再按品牌分块）
        row = hdr_row + 1
        brand_rows: Dict[str, int] = {}
        if not ordered:
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=last_col)
            c = ws.cell(row=row, column=1, value="暂无品牌配送满足率数据")
            c.font = FONT_DATA
            c.alignment = ALIGN_CENTER
            c.border = THIN_BORDER
            row += 1
        else:
            for b in ordered:
                info = brands[b]
                ws.cell(row=row, column=1,
                        value="未分类 Unclassified" if b == "" else b)
                ws.cell(row=row, column=2,
                        value="" if b == "" else info["name"])
                for i, m in enumerate(months):
                    rate = info["rate"].get(m)
                    # 该月无出库记录写 "-"，与「真实 0%」区分
                    cell = ws.cell(row=row, column=first_month_col + i,
                                   value=NO_DATA if rate is None else rate)
                    cell.number_format = "General" if rate is None else "0.00%"
                for ci in range(1, last_col + 1):
                    cc = ws.cell(row=row, column=ci)
                    cc.font = FONT_NODATA if cc.value == NO_DATA else FONT_DATA
                    cc.alignment = ALIGN_CENTER
                    cc.border = THIN_BORDER
                brand_rows[b] = row
                row += 1

        # ---------- 第二部分：全品牌折线图 ----------
        chart_band = row + 1          # 与数据表之间空一行
        ws.merge_cells(start_row=chart_band, start_column=1,
                       end_row=chart_band, end_column=last_col)
        c = ws.cell(row=chart_band, column=1,
                    value="第二部分　图表（全品牌 配送行数满足率%，X = 月份）")
        c.font = FONT_DASH_BAND
        c.fill = FILL_DARK_BLUE
        c.alignment = ALIGN_CENTER
        ws.row_dimensions[chart_band].height = 22

        if ordered:
            chart = LineChart()
            chart.title = "品牌配送满足率 Brand Fill Rate（配送行数满足率）"
            chart.style = 2
            chart.x_axis.title = "Month"
            chart.y_axis.title = "Fill Rate"
            chart.y_axis.numFmt = "0.00%"
            # 图放大一些，7 条线 + 右侧图例才不挤
            chart.height = 16
            chart.width = 30
            chart.legend.position = "r"

            # Y 轴按数据区间缩放：满足率普遍在 90%+，从 0 起会把所有线压成一团，
            # 这里把下界取到「数据最小值向下取整到 10%」，并固定 10% 一格。
            rates = [float(v) for b in ordered
                     for v in brands[b]["rate"].values() if v is not None]
            if rates:
                lo = math.floor(min(rates) * 10) / 10
                chart.y_axis.scaling.min = max(0.0, min(lo, 0.9))
                chart.y_axis.scaling.max = 1.0
                chart.y_axis.majorUnit = 0.1

            # 每条线一种线型，重叠时也能分辨
            dash_styles = ("solid", "dash", "sysDash", "dot",
                           "dashDot", "lgDash", "sysDot")

            # 每个品牌一行 → 一条线（横向区间 = 12 个月份列）
            for i, b in enumerate(ordered):
                r = brand_rows[b]
                chart.add_data(
                    Reference(ws, min_col=first_month_col, max_col=last_col,
                              min_row=r, max_row=r),
                    from_rows=True, titles_from_data=False,
                )
                series = chart.series[-1]
                # 系列名取「品牌名称」列，名称缺失时退回「品牌编码」列
                name_col = 2 if brands[b]["name"] else 1
                series.tx = SeriesLabel(
                    strRef=StrRef(f"'{ws.title}'!${get_column_letter(name_col)}${r}")
                )
                series.smooth = False
                series.marker.symbol = "circle"
                series.marker.size = 5
                series.graphicalProperties.line.dashStyle = dash_styles[i % len(dash_styles)]

            # 类别轴 = 表头月份行（文本，用 strRef 避免部分 Excel 显示成 1/2/3）
            cat_ref = StrRef(
                f"'{ws.title}'!${get_column_letter(first_month_col)}${hdr_row}:"
                f"${get_column_letter(last_col)}${hdr_row}"
            )
            for s in chart.series:
                s.cat = AxDataSource(strRef=cat_ref)

            ws.add_chart(chart, f"A{chart_band + 1}")

        # ---------- 列宽 / 冻结 ----------
        ws.column_dimensions["A"].width = 12
        ws.column_dimensions["B"].width = 18
        for ci in range(first_month_col, last_col + 1):
            ws.column_dimensions[get_column_letter(ci)].width = 11
        ws.freeze_panes = f"C{hdr_row + 1}"

    # ============================================================
    # Sheet 17: 每周作业监控 Weekly Operations Monitoring
    # ============================================================
    @staticmethod
    def _to_date(v) -> Optional[date]:
        """把 SQL 返回的日期值（date / datetime / 字符串）统一成 date"""
        if isinstance(v, datetime):
            return v.date()
        if isinstance(v, date):
            return v
        if v is None:
            return None
        try:
            return datetime.strptime(str(v)[:10], "%Y-%m-%d").date()
        except ValueError:
            return None

    @classmethod
    def _index_by_day(cls, rows, key: str,
                      owner: Optional[str] = None) -> Dict[date, Dict[str, Any]]:
        """
        把 {日期: 行} 建成索引，便于按周一~周日逐日取值。

        Args:
            rows: SQL 结果（每行含 Owner_ID / Owner_Name / 日期 / 指标）
            key: 日期字段名（Receiving_Date / Putaway_Date / Document_Date）
            owner: 只保留该货主的行；None = 不过滤
        """
        out: Dict[date, Dict[str, Any]] = {}
        for r in (rows or []):
            if not isinstance(r, dict):
                continue
            if owner is not None and str(r.get("Owner_ID") or "").strip() != owner:
                continue
            d = cls._to_date(r.get(key))
            if d is not None:
                out[d] = r
        return out

    @staticmethod
    def _num(row: Optional[Dict[str, Any]], field: str) -> int:
        """安全取数值字段（Decimal / None / 空串 统一成 int）"""
        if not row:
            return 0
        v = row.get(field)
        if v is None:
            return 0
        try:
            return int(round(float(v)))
        except (TypeError, ValueError):
            return 0

    @classmethod
    def weekly_owners(cls, data=None) -> List[tuple]:
        """
        从周报 4 个结果集里收集出现过的货主，按 Owner_ID 排序。

        Returns:
            [(owner_id, owner_name), ...]
        """
        d = data if isinstance(data, dict) else {}
        owners: Dict[str, str] = {}
        for key in ("receiving_daily", "putaway_daily", "picking_daily", "outbound_daily"):
            for r in (d.get(key) or []):
                if not isinstance(r, dict):
                    continue
                oid = str(r.get("Owner_ID") or "").strip()
                if not oid:
                    continue
                name = str(r.get("Owner_Name") or "").strip()
                # 优先保留非空名称（不同源表可能只有部分表带 ownername）
                if oid not in owners or (not owners[oid] and name):
                    owners[oid] = name
        return sorted(owners.items(), key=lambda kv: kv[0])

    # ------------------------------------------------------------
    # 周报工作簿的页名（2026-11-18 起共 6 页）
    # ------------------------------------------------------------
    # 页 2~5 复用日报的生成器，这里只把「9 / 10 / 13 / 16」这类日报页号前缀去掉，
    # 否则在周报里会与真实页序打架（周报的第 2 页不该叫「9 库存」）。
    WEEKLY_OVERVIEW_NAME = "周汇总总览 Overview"
    WEEKLY_INVENTORY_NAME = "库存 Inventory"
    WEEKLY_SLOW_MOVING_NAME = "呆滞库存 Slow-moving"
    WEEKLY_DIFF_RATE_NAME = "配送差异率 Delivery Discrepancy"
    WEEKLY_BRAND_FILL_NAME = "品牌配送满足率分析 Brand Fill Rate"

    def add_weekly_overview_sheet(self, data=None):
        """
        周报工作簿**第 1 页**：周汇总总览 Overview —— 行 = 品牌，列 = 入库 + 出货。

        版式（2026-11-18 第五版：按 Inbound / Outbound **上下分块**，两块各 12 列 A~L）：
          块 1「一、入库 Inbound」：深蓝分区条 + 两行表头
            A~D 品牌编码 / 品牌名称 / 集装箱数 / 集装箱号（纵向合并两行）
            E~H Inbound Receiving ／ I~L Inbound Putaway
          块 2「二、出库 Outbound」：深蓝分区条 + 两行表头
            A~B 品牌（纵向合并）／ C~F Outbound Qty ／ G~I Returns / Net ／
            J~L Discrepancy / Fill Rate（日均差异行数 / 分配满足率% / 配送满足率%）
          两块各带「合计 Total」行，块间空 1 行，注脚统一放最下方。

        数据源: sheet_15_weekly_ops.sql
          brand_receiving_weekly -> po_qty / receive_qty（按收货日 imchecksum.sheetdate）
          brand_putaway_weekly   -> putaway_qty（按上架作业日 iminstockitem.operatedate）
          brand_outbound_weekly  -> retail_qty / wholesale_qty / requisition_qty（omdeliver）
          brand_returns_weekly   -> store / wholesale / dept_return_qty（umuntread）
          brand_fill_rate_weekly -> order_qty / allocate_qty / delivery_qty（omexp）
          brand_discrepancy_weekly -> diff_line_cnt / diff_qty（dwd_discrepancy）
          brand_container_weekly -> 一箱一行（Container_No / is_done），
                                    程序端拼「完成 / 总数」与红黑箱号清单
        七个查询的品牌集合可能不同（某品牌本周只在某一环节有单），此处取并集，
        缺失的一侧按 0 计，与各货主页「某环节无单显示 0」的处理一致。

        页面派生列：出库合计 = 零售 + 批发 + 领用；退货合计 = 三种退货之和；
        净出库 = 出库合计 − 退货合计；退货率 = 退货合计 ÷ 出库合计（3 位小数）；
        日均差异行数 = 本周差异明细行数 ÷ 7；
        分配满足率 = Σ分配数量 ÷ Σ订单数量；配送满足率 = Σ配送数量 ÷ Σ订单数量。
        订单数量为 0 时两个满足率显示浅灰「-」（无分母，不写 0% 以免被误读）；
        集装箱 C 列 = 已完成箱数 / 总箱数，D 列收货完成的箱号用红色富文本标出；
        集装箱合计行按箱号跨品牌去重，不是各品牌箱数相加。

        Args:
            data: weekly_ops 的查询结果字典（含全部 15 个 @query）
        """
        ws = self.wb.create_sheet(self.WEEKLY_OVERVIEW_NAME)
        week_start, week_end = self._week_range or weekly_range(self.report_date)
        d = data if isinstance(data, dict) else {}

        # ---------- 取数：4 个查询各自按 Brand_ID 建索引，再取并集 ----------
        def _by_brand(key: str) -> Dict[str, Dict[str, Any]]:
            out: Dict[str, Dict[str, Any]] = {}
            for r in (d.get(key) or []):
                if not isinstance(r, dict):
                    continue
                bid = str(r.get("Brand_ID") or "").strip()
                if bid:
                    out[bid] = r
            return out

        rcv = _by_brand("brand_receiving_weekly")
        put = _by_brand("brand_putaway_weekly")
        obd = _by_brand("brand_outbound_weekly")
        ret = _by_brand("brand_returns_weekly")
        fil = _by_brand("brand_fill_rate_weekly")
        dsc = _by_brand("brand_discrepancy_weekly")

        # 集装箱查询是「品牌 × 箱号」一箱一行，不能走 _by_brand（会互相覆盖），
        # 这里按品牌聚成 {Brand_ID: {箱号: 是否收货完成}}，箱号顺序即 SQL 的 ORDER BY。
        cont_map: Dict[str, Dict[str, int]] = {}
        cont_names: Dict[str, str] = {}
        for r in (d.get("brand_container_weekly") or []):
            if not isinstance(r, dict):
                continue
            bid = str(r.get("Brand_ID") or "").strip()
            cno = str(r.get("Container_No") or "").strip()
            if not bid or not cno:
                continue
            slot = cont_map.setdefault(bid, {})
            # 同一箱号可能对应多张 imimport，任一张 flag=100 即视为完成
            slot[cno] = max(slot.get(cno, 0), self._num(r, "is_done"))
            nm = str(r.get("Brand_Name") or "").strip()
            if nm:
                cont_names[bid] = nm

        brand_ids = sorted(set(rcv) | set(put) | set(obd) | set(ret)
                           | set(fil) | set(dsc) | set(cont_map))

        # 每行 17 个量：品牌编码 / 名称 + 集装箱 2 量 + 入库 3 量 + 出库 4 量
        #              + 退货 3 量 + 日均差异行数 / 分配满足率 / 配送满足率
        rows: List[List[Any]] = []
        for bid in brand_ids:
            r = rcv.get(bid) or {}
            p = put.get(bid) or {}
            o = obd.get(bid) or {}
            t = ret.get(bid) or {}
            f = fil.get(bid) or {}
            s = dsc.get(bid) or {}
            boxes = cont_map.get(bid) or {}
            name = str(r.get("Brand_Name") or p.get("Brand_Name")
                       or o.get("Brand_Name") or t.get("Brand_Name")
                       or f.get("Brand_Name") or s.get("Brand_Name")
                       or cont_names.get(bid) or "").strip()
            retail = self._num(o, "retail_qty")
            whole = self._num(o, "wholesale_qty")
            req = self._num(o, "requisition_qty")
            ret_total = (self._num(t, "store_return_qty")
                         + self._num(t, "wholesale_return_qty")
                         + self._num(t, "dept_return_qty"))
            rows.append([
                bid, name,
                list(boxes.items()),             # 2 集装箱号清单 [(箱号, 已完成)]
                sum(1 for v in boxes.values() if v),  # 3 已完成箱数
                self._num(r, "po_qty"),          # 4 PO
                self._num(r, "receive_qty"),     # 5 实收
                self._num(p, "putaway_qty"),     # 6 上架
                retail, whole, req,              # 7~9 零售 / 批发 / 领用
                retail + whole + req,            # 10 出库合计
                ret_total,                       # 11 退货合计
                retail + whole + req - ret_total,  # 12 净出库
                self._num(s, "diff_line_cnt"),   # 13 本周差异行数（页面上 ÷7）
                self._num(f, "order_qty"),       # 14 订单数量（满足率分母）
                self._num(f, "allocate_qty"),    # 15 分配数量
                self._num(f, "delivery_qty"),    # 16 配送数量
            ])
        # 合计一律「先汇总再算率」，不能把各品牌的百分比相加
        tot_po = sum(x[4] for x in rows)
        tot_recv = sum(x[5] for x in rows)
        tot_put = sum(x[6] for x in rows)
        tot_retail = sum(x[7] for x in rows)
        tot_whole = sum(x[8] for x in rows)
        tot_req = sum(x[9] for x in rows)
        tot_out = sum(x[10] for x in rows)
        tot_ret = sum(x[11] for x in rows)
        tot_net = sum(x[12] for x in rows)
        tot_diff_lines = sum(x[13] for x in rows)
        tot_order = sum(x[14] for x in rows)
        tot_alloc = sum(x[15] for x in rows)
        tot_deliv = sum(x[16] for x in rows)
        # 集装箱合计必须**跨品牌去重**：同一柜子可能装多个品牌的货，
        # 各品牌箱数直接相加会重复计数（本周 14+3=17，去重后 15）。
        tot_boxes: Dict[str, int] = {}
        for x in rows:
            for cno, done in x[2]:
                tot_boxes[cno] = max(tot_boxes.get(cno, 0), done)
        tot_container_all = len(tot_boxes)
        tot_container_done = sum(1 for v in tot_boxes.values() if v)
        # 日均 = 本周差异行数 ÷ 7（自然日固定 7 天，见注8）
        week_days = 7
        # 「未匹配品牌」不算品牌数，单独在标签里点出来
        mapped_cnt = sum(1 for x in rows if str(x[0]).upper() != "UNMAPPED")
        brand_label = f"{mapped_cnt} 个品牌"
        if mapped_cnt != len(rows):
            brand_label += " + 未匹配品牌"

        # ---------- 列定义（上下两块各 12 列，共用 A~L）----------
        ncol = 12
        # 块 1 Inbound：A~D 品牌 / 集装箱（纵向合并），E~H 收货，I~L 上架
        inbound_left = {
            1: "品牌编码\nBrand Code",
            2: "品牌名称\nBrand Name",
            3: "集装箱数\nContainer Count\n( 完成 / 总数 )",
            4: "集装箱号\nContainer No.",
        }
        inbound_cols = {
            5: "Inbound\n( Pcs )",
            6: "Actual received\n( Pcs )",
            7: "Difference",
            8: "Inbound Status-\nReceiving rate",
            9: "Inbound\nReceived\n( Pcs )",
            10: "Putaway\n( Pcs )",
            11: "Difference",
            12: "Inbound Status-\nputaway rate",
        }
        # 块 2 Outbound：A~B 品牌，C~F 出库数量，G~I 退货 / 净 / 率，J~L 差异与满足率
        outbound_left = {
            1: "品牌编码\nBrand Code",
            2: "品牌名称\nBrand Name",
        }
        outbound_cols = {
            3: "零售数量\nRetail Qty",
            4: "批发数量\nWholesale Qty",
            5: "领用数量\nRequisition Qty",
            6: "出库合计\nOutbound Total",
            7: "退货合计\nReturns Total",
            8: "净出库\nNet Outbound",
            9: "退货率\nReturn Rate",
            10: "日均差异行数\nAvg Diff Lines",
            11: "分配满足率%\nAlloc Fill Rate",
            12: "配送满足率%\nDeliv Fill Rate",
        }
        pending_in = ()                 # 块 1 已全部补齐（2026-11-18 第四批）
        pending_out = ()                # 块 2 已全部补齐（2026-11-18 第四版）
        fill_lv1 = PatternFill(start_color=COLOR_HEADER_BG, end_color=COLOR_HEADER_BG, fill_type="solid")
        fill_lv2 = PatternFill(start_color=COLOR_SUBHEADER_BG, end_color=COLOR_SUBHEADER_BG, fill_type="solid")
        fill_pending = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        fill_total = PatternFill(start_color=COLOR_TOTAL_BG, end_color=COLOR_TOTAL_BG, fill_type="solid")

        # ---------- 行 1：标题 ----------
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
        c = ws.cell(row=1, column=1)
        c.value = (f"周汇总总览 Weekly Overview"
                   f"（{week_start:%Y-%m-%d} ~ {week_end:%Y-%m-%d}　周一至周日"
                   f"　共 {brand_label}）")
        c.font = FONT_TITLE
        c.fill = FILL_DARK_BLUE
        c.alignment = ALIGN_CENTER
        ws.row_dimensions[1].height = 26

        # ---------- 表头 / 数据写入工具 ----------
        def _rate(a: int, b: int) -> float:
            """比率保留 4 位（0.00% 显示即两位小数），分母为 0 记 0"""
            return round(a / b, 4) if b else 0.0

        def paint_containers(row_idx: int, items) -> None:
            """
            块 1 D 列：箱号清单，**收货完成的箱号标红**。

            items = [(箱号, 是否完成)]，按 SQL 的 ORDER BY 顺序拼成一行。
            用富文本逐段着色（Excel / WPS 支持），同时把整格字色也设成
            全红或全黑作为兜底 —— 不支持富文本的阅读器至少还能看出「全完成」。
            """
            cell = ws.cell(row=row_idx, column=4)
            if not items:
                cell.value = NO_DATA
                cell.font = FONT_NODATA
                return
            blocks = []
            for i, (cno, done) in enumerate(items):
                if i:
                    blocks.append(TextBlock(_INLINE_BLACK, ", "))
                blocks.append(TextBlock(_INLINE_RED if done else _INLINE_BLACK, cno))
            cell.value = CellRichText(blocks)
            cell.font = FONT_DATA_RED if all(d for _, d in items) else FONT_DATA
            cell.alignment = Alignment(horizontal="left", vertical="center",
                                       wrap_text=True)
            text = ", ".join(c for c, _ in items)
            lines = min(6, max(1, -(-len(text) // 28)))
            ws.row_dimensions[row_idx].height = max(21, 14 * lines)

        def band(row_idx: int, text: str) -> None:
            """分区标题条：深蓝通栏、左对齐"""
            ws.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=ncol)
            cell = ws.cell(row=row_idx, column=1, value=text)
            cell.font = FONT_DASH_BAND
            cell.fill = FILL_DARK_BLUE
            cell.alignment = ALIGN_LEFT
            ws.row_dimensions[row_idx].height = 22

        def header(top_row: int, left: dict, groups, cols: dict, pending=()) -> None:
            """
            两行表头：top_row = 分组行，top_row+1 = 列名行。

            left    : {列号: 列名}，纵向合并 top_row..top_row+1（品牌 / 集装箱这类单层列）
            groups  : [(起列, 止列, 文字)]，在 top_row 横向合并
            cols    : {列号: 列名}，写在 top_row+1
            pending : 黄底待补列（表头两行都刷黄）
            """
            for col, txt in left.items():
                ws.merge_cells(start_row=top_row, start_column=col,
                               end_row=top_row + 1, end_column=col)
                cell = ws.cell(row=top_row, column=col, value=txt)
                cell.font = FONT_HEADER
                cell.fill = fill_lv1
                cell.alignment = ALIGN_CENTER
            for c1, c2, txt in groups:
                if c2 > c1:
                    ws.merge_cells(start_row=top_row, start_column=c1,
                                   end_row=top_row, end_column=c2)
                cell = ws.cell(row=top_row, column=c1, value=txt)
                cell.font = FONT_HEADER
                cell.fill = fill_lv1
                cell.alignment = ALIGN_CENTER
            for col, txt in cols.items():
                cell = ws.cell(row=top_row + 1, column=col, value=txt)
                cell.font = FONT_HEADER
                cell.fill = fill_pending if col in pending else fill_lv2
                cell.alignment = ALIGN_CENTER
            # 合并后只有左上角格带样式，必须逐格补边框/底色（否则合并区出现白块）
            for r, color in ((top_row, fill_lv1), (top_row + 1, fill_lv2)):
                for col in range(1, ncol + 1):
                    cell = ws.cell(row=r, column=col)
                    cell.border = THIN_BORDER
                    if cell.value is None:
                        cell.fill = color
            for r in (top_row, top_row + 1):
                for col in pending:
                    ws.cell(row=r, column=col).fill = fill_pending
            ws.row_dimensions[top_row].height = 22
            ws.row_dimensions[top_row + 1].height = 48

        def write_row(row_idx: int, bid, name, values: dict, *,
                      rate_cols=(), rate3_cols=(), dec2_cols=(),
                      pending=(), is_total: bool = False) -> None:
            """
            写一行：A 品牌编码 / B 品牌名称 / values 为 {列号: 数值}。

            Total 行 A:B 已合并，此时 bid 传标签文字、name 传 None。
            pending 列写浅灰「-」（不是 0，避免被误读成真实值）；行内某列无分母
            时也可以把它临时并进 pending，效果相同。
            """
            # 商品主数据未设品牌：SQL 返回 Brand_ID='UNMAPPED'，编码列显示浅灰「-」
            unmapped = str(bid or "").upper() == "UNMAPPED"
            cell_bid = ws.cell(row=row_idx, column=1, value=NO_DATA if unmapped else bid)
            if unmapped:
                cell_bid.font = FONT_NODATA
            ws.cell(row=row_idx, column=2, value=name)
            for col, val in values.items():
                cell = ws.cell(row=row_idx, column=col, value=val)
                if isinstance(val, str):
                    continue                          # 文本列（如箱号清单）不套数字格式
                if col in rate3_cols:
                    cell.number_format = "0.000%"     # 退货率保留 3 位（模板显示 1.720%）
                elif col in rate_cols:
                    cell.number_format = "0.00%"
                elif col in dec2_cols:
                    cell.number_format = "0.00"       # 日均差异行数：2 位小数
                else:
                    cell.number_format = "#,##0"
            for col in pending:
                cell = ws.cell(row=row_idx, column=col, value=NO_DATA)
                cell.font = FONT_NODATA
            for col in range(1, ncol + 1):
                cell = ws.cell(row=row_idx, column=col)
                if col not in pending and not (col == 1 and unmapped):
                    cell.font = FONT_TOTAL if is_total else FONT_DATA
                cell.alignment = ALIGN_CENTER
                cell.border = THIN_BORDER
                if is_total:
                    cell.fill = fill_total
            ws.row_dimensions[row_idx].height = 21

        # ---------- 块 1：入库 Inbound ----------
        band_row_in = 2
        band(band_row_in, f"一、入库 Inbound　（{week_start:%Y-%m-%d} ~ {week_end:%Y-%m-%d}　周一至周日）")
        header(band_row_in + 1, inbound_left,
               [(5, 8, "Inbound Receiving"), (9, 12, "Inbound Putaway")],
               inbound_cols, pending=pending_in)

        # ---------- 块 1 数据行 ----------
        data_start_in = band_row_in + 3         # 标题 + 分区条 + 两行表头
        if not rows:
            ws.merge_cells(start_row=data_start_in, start_column=1,
                           end_row=data_start_in, end_column=ncol)
            cell = ws.cell(row=data_start_in, column=1,
                           value="本期无入库 / 出库记录  No inbound or outbound records in this week")
            cell.font = FONT_DATA
            cell.alignment = ALIGN_CENTER
            cell.border = THIN_BORDER
            total_row_in = data_start_in
        else:
            for i, v in enumerate(rows):
                po, recv, pu = v[4], v[5], v[6]
                row_idx = data_start_in + i
                items = v[2]
                write_row(row_idx, v[0], v[1], {
                    # C 列：已完成箱数 / 总箱数（2026-11-18 第五批改为完成度）
                    3: f"{v[3]} / {len(items)}",
                    5: po, 6: recv, 7: recv - po, 8: _rate(recv, po),
                    9: recv, 10: pu, 11: pu - recv, 12: _rate(pu, recv),
                }, rate_cols=(8, 12))
                # D 列：箱号清单，收货完成的箱号标红（必须在 write_row 之后覆盖样式）
                paint_containers(row_idx, items)
            total_row_in = data_start_in + len(rows)

        # 块 1 合计（A:B 合并成标签）
        ws.merge_cells(start_row=total_row_in, start_column=1,
                       end_row=total_row_in, end_column=2)
        write_row(total_row_in, f"合计 Total（{brand_label}）", None, {
            # 合计行按箱号跨品牌去重（见注4）
            3: f"{tot_container_done} / {tot_container_all}",
            5: tot_po, 6: tot_recv, 7: tot_recv - tot_po, 8: _rate(tot_recv, tot_po),
            9: tot_recv, 10: tot_put, 11: tot_put - tot_recv, 12: _rate(tot_put, tot_recv),
        }, rate_cols=(8, 12), pending=(4,), is_total=True)

        # ---------- 块 2：出库 Outbound（与块 1 空 1 行）----------
        band_row_out = total_row_in + 2
        band(band_row_out, f"二、出库 Outbound　（{week_start:%Y-%m-%d} ~ {week_end:%Y-%m-%d}　周一至周日）")
        header(band_row_out + 1, outbound_left,
               [(3, 6, "Outbound Qty"), (7, 9, "Returns / Net"),
                (10, 12, "Discrepancy / Fill Rate")],
               outbound_cols, pending=pending_out)

        data_start_out = band_row_out + 3
        if not rows:
            ws.merge_cells(start_row=data_start_out, start_column=1,
                           end_row=data_start_out, end_column=ncol)
            cell = ws.cell(row=data_start_out, column=1,
                           value="本期无出库记录  No outbound records in this week")
            cell.font = FONT_DATA
            cell.alignment = ALIGN_CENTER
            cell.border = THIN_BORDER
            total_row_out = data_start_out
        else:
            for i, v in enumerate(rows):
                out_total, ret_total, net = v[10], v[11], v[12]
                order_qty, alloc_qty, deliv_qty = v[14], v[15], v[16]
                # 订单数量为 0 = 该品牌本周没有配送订单，满足率无分母 -> 显示「-」
                nodata = (11, 12) if not order_qty else ()
                write_row(data_start_out + i, v[0], v[1], {
                    3: v[7], 4: v[8], 5: v[9], 6: out_total,
                    7: ret_total, 8: net, 9: _rate(ret_total, out_total),
                    10: round(v[13] / week_days, 2),
                    11: _rate(alloc_qty, order_qty),
                    12: _rate(deliv_qty, order_qty),
                }, rate3_cols=(9,), rate_cols=(11, 12), dec2_cols=(10,),
                    pending=nodata)
            total_row_out = data_start_out + len(rows)

        # 块 2 合计（A:B 合并成标签）
        ws.merge_cells(start_row=total_row_out, start_column=1,
                       end_row=total_row_out, end_column=2)
        tot_nodata = (11, 12) if not tot_order else ()
        write_row(total_row_out, f"合计 Total（{brand_label}）", None, {
            3: tot_retail, 4: tot_whole, 5: tot_req, 6: tot_out,
            7: tot_ret, 8: tot_net, 9: _rate(tot_ret, tot_out),
            10: round(tot_diff_lines / week_days, 2),
            11: _rate(tot_alloc, tot_order),
            12: _rate(tot_deliv, tot_order),
        }, rate3_cols=(9,), rate_cols=(11, 12), dec2_cols=(10,),
            pending=tot_nodata, is_total=True)

        # ---------- 列宽 / 冻结 ----------
        ws.column_dimensions["A"].width = 12
        ws.column_dimensions["B"].width = 24
        ws.column_dimensions["C"].width = 13       # 集装箱数
        ws.column_dimensions["D"].width = 30       # 集装箱号（长清单，自动换行）
        for col in range(5, ncol + 1):
            ws.column_dimensions[get_column_letter(col)].width = 15
        # 冻结品牌两列 + 块 1 标题与表头
        ws.freeze_panes = f"C{data_start_in}"

        # ---------- 口径说明 ----------
        notes = [
            f"注1　数据范围 = {week_start:%Y-%m-%d} ~ {week_end:%Y-%m-%d}（周一至周日），"
            f"按品牌汇总；各仓库（货主）的逐日明细见同工作簿「每周作业监控 Weekly Ops」页（按货主分区条分段）。",
            "注2　Inbound Receiving 按【收货日 imchecksum.sheetdate】归集：Inbound 为订单件数（PO），"
            "Actual received 为实收件数，Difference = 实收 − 订单（负数 = 短收），"
            "Receiving rate = 实收 ÷ 订单。",
            "注3　Inbound Putaway 按【上架作业日 iminstockitem.operatedate】归集："
            "Inbound Received 复用收货段的实收件数（同一口径，不重复取数），Putaway 为实际上架件数，"
            "Difference = 上架 − 实收，putaway rate = 上架 ÷ 实收。上架作业日常晚于收货日，"
            "跨周部分会使周合计出现负数或 >100%，属正常。",
            "注4　块 1（入库）的集装箱数 / 集装箱号取自验收单（imchecksum + imchecksumitem + imimport），"
            "按该验收单的【首次验收日 DATE(MIN(editdate))】落在本周归集，排除 flag=99 作废单；"
            "只统计标准箱号（REGEXP '^[A-Z]{4}[0-9]+$'，非标准箱号如 '0' 或空值不计），"
            "与页「1 集装箱跟踪」的月度箱量同口径。"
            "C 列格式为「已完成 / 总数」，完成 = imimport.flag=100（收货完成）；"
            "D 列中收货完成的箱号标红、未完成保持黑色。"
            "合计行的集装箱数是【跨品牌去重】后的箱号数，不等于各品牌箱数相加"
            "（同一柜子可能装多个品牌的货），因此合计行的箱号列不再重复罗列。",
            "注5　品牌由货主主数据 bmgoodsowner 按 (ownerid, gdid) 关联后取 bmbrand；"
            "商品主数据未设品牌的明细归到「未匹配品牌 Unmapped」一行（编码列显示浅灰「-」），"
            "以保证本页合计恒等于各货主页合计，同时暴露主数据缺口。"
            "某品牌只在部分环节有数据时，其余列显示 0，不是取数失败。",
            "注6　出库（omdeliver，排除 9123005 领用出库单）：零售 = 9123000（含 9123008 配送单）、"
            "批发 = 9123002、领用 = 9123003，数量取 SUM(articleqty)。出库合计 = 零售 + 批发 + 领用。",
            "注7　退货（umuntread，flag <> 99）：门店退货 = 9112000、批发退货 = 9112001、部门领用退回 = 9112003，"
            "数量取 SUM(qty)。退货合计 = 三者之和；净出库 = 出库合计 − 退货合计；"
            "退货率 = 退货合计 ÷ 出库合计（保留 3 位小数）。",
            "注8　日均差异行数 = 本周 dwd_discrepancy 差异明细行数 ÷ 7（自然日固定 7 天，"
            "不剔除无配送的日期；差异明细同时含短发与超发两类）。"
            "分配满足率% = Σ分配数量 ÷ Σ订单数量，配送满足率% = Σ配送数量 ÷ Σ订单数量，"
            "均为件数口径（omexp/omexpitem：订单 orderqty / 分配 locateqty / 配送 realqty），"
            "已排除 6 类非售卖品类（201/202/103/118/120/507）、只取 flag=100 正式单据、"
            "排除 9123005 领用出库单（9123008 并入 9123000），与页「14 配送满足率」同口径。",
            "注9　满足率的日期按单据 LOCATENO 内嵌的配送作业日（第 3~8 位 YYMMDD）归集，"
            "与左侧出库数量列的 omdeliver.sheetdate 略有差异（单据日 vs 配送作业日），"
            "跨周单据会落在不同周次；合计行的两个满足率按「Σ分子 ÷ Σ分母」整体重算，"
            "不是各品牌百分比的简单平均。某品牌本周无配送订单时（分母为 0）显示浅灰「-」，不写 0%。",
        ]
        note_start = total_row_out + 2
        for i, txt in enumerate(notes):
            r = note_start + i
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncol)
            cell = ws.cell(row=r, column=1, value=txt)
            cell.font = FONT_SMALL
            cell.alignment = ALIGN_LEFT
            _w = sum(2 if ord(ch) > 127 else 1 for ch in txt)
            ws.row_dimensions[r].height = 30 if _w > 150 else 18

        ws.sheet_view.showGridLines = False

    WEEKLY_OPS_NAME = "每周作业监控 Weekly Ops"

    def add_weekly_ops_sheet(self, data=None):
        """
        周报页 2：每周作业监控 —— **全部货主合并在同一页**（2026-11-18 合并）。

        以前每个货主一个 sheet（`Weekly Ops W01` / `W02` …），页签数量随货主增长，
        横向对比要来回切页。现在合并为一页：

          行 1         标题（区间 + 货主数）
          行 2~4       三级表头（**只出现一次**；A/B 两列纵向合并）
          之后每货主   深蓝分区条「货主 W01 …」→ 周一~周日 7 行 → Total 行 → 空 1 行
          末尾         注脚 6 条

        列结构（A~X 共 24 列）与合并前完全一致，指标口径不变；冻结 `C5`，
        向下滚动时表头与 Date / Day of Week 两列始终可见，便于纵向比对各货主。

        数据源（sheet_15_weekly_ops.sql，按 Owner_ID × 日）:
          receiving_daily / putaway_daily / picking_daily / outbound_daily

        Args:
            data: weekly_ops 的查询结果字典（本方法只用到上面 4 个 @query）
        """
        ws = self.wb.create_sheet(self.WEEKLY_OPS_NAME)

        # ---------- 统计区间：周一 ~ 周日 ----------
        # 优先用 main 传入的区间（与 SQL 的 WEEKLY_START/END 同源），否则按基准日推算
        week_start, week_end = self._week_range or weekly_range(self.report_date)
        days = [week_start + timedelta(days=i) for i in range(7)]

        d = data if isinstance(data, dict) else {}
        owners = self.weekly_owners(d)

        # ---------- 表头定义（24 列）----------
        col_headers = {
            1: "Date", 2: "Day of Week",
            3: "Inbound\n( Pcs )",
            4: "Actual received\n( Pcs )",
            5: "Difference",
            6: "Inbound Status-\nReceiving rate",
            7: "Inbound\nReceived\n( Pcs )",
            8: "Putaway\n( Pcs )",
            9: "Difference",
            10: "Inbound Status-\nputaway rate",
            11: "WH Order\nPicking\n( Lines )",
            12: "WH Actual\nPicking\n( Lines )",
            13: "Difference",
            14: "Picking\nCompletion\nRate ( Lines )",
            15: "WH Order\nPicking\n( Pcs )",
            16: "WH Actual\nPicking\n( Pcs )",
            17: "Difference",
            18: "Picking\nCompletion\nRate ( Pcs )",
            19: "Outbound -\nBoxes",
            20: "Store\n( Count )",
            21: "Delivery\nComplaint\nCount",
            22: "Head Count",
            23: "Working Hours",
            24: "OT Hours",
        }
        ncol = len(col_headers)

        # 分组区：(起始列, 结束列, 行, 文字)
        groups = [
            (3, 10, 2, "Inbound"),
            (11, 18, 2, "Picking"),
            (19, 21, 2, "Outbound"),
            (22, 24, 2, "Attendance Report"),       # 纵向合并 2~3 行
            (3, 6, 3, "Inbound Receiving"),
            (7, 10, 3, "Inbound Putaway"),
            (11, 14, 3, "WH Order (by Lines)"),
            (15, 18, 3, "WH Order (by Pieces)"),
            (19, 21, 3, "Goods Outbound"),
        ]

        # ---------- 行 1: 标题 ----------
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
        c = ws.cell(row=1, column=1)
        count_label = f"　共 {len(owners)} 个货主" if owners else "　无货主数据"
        c.value = (
            f"每周作业监控 Weekly Operations Monitoring"
            f"（{week_start:%Y-%m-%d} ~ {week_end:%Y-%m-%d}　周一至周日{count_label}）"
        )
        c.font = FONT_TITLE
        c.fill = PatternFill(start_color=COLOR_TITLE_BG, end_color=COLOR_TITLE_BG, fill_type="solid")
        c.alignment = ALIGN_CENTER
        ws.row_dimensions[1].height = 26

        # ---------- 行 2~4: 三级表头（全页只出现一次）----------
        ws.merge_cells("A2:A4")
        ws.merge_cells("B2:B4")
        for col, txt in ((1, "Date"), (2, "Day of Week")):
            cell = ws.cell(row=2, column=col, value=txt)
            cell.font = FONT_HEADER
            cell.fill = PatternFill(start_color=COLOR_SUBHEADER_BG,
                                    end_color=COLOR_SUBHEADER_BG, fill_type="solid")
            cell.alignment = ALIGN_CENTER

        for c1, c2, r, txt in groups:
            if txt == "Attendance Report":
                ws.merge_cells(start_row=2, start_column=c1, end_row=3, end_column=c2)
            else:
                ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
            cell = ws.cell(row=r, column=c1, value=txt)
            cell.font = FONT_HEADER
            # 一级分组（Inbound / Picking / Outbound / Attendance）用深一档的底色
            color = COLOR_HEADER_BG if r == 2 else COLOR_SUBHEADER_BG
            cell.fill = PatternFill(start_color=color, end_color=color, fill_type="solid")
            cell.alignment = ALIGN_CENTER

        # 分组区补边框（合并后只写左上角，其余格需单独描边）
        for r in (2, 3):
            for col in range(1, ncol + 1):
                cell = ws.cell(row=r, column=col)
                cell.border = THIN_BORDER
                if cell.value is None:
                    fill_color = COLOR_HEADER_BG if r == 2 else COLOR_SUBHEADER_BG
                    cell.fill = PatternFill(start_color=fill_color,
                                            end_color=fill_color, fill_type="solid")

        # 第 4 行：具体列名（A/B 两列已被 A2:A4 / B2:B4 纵向合并，跳过）
        for col, txt in col_headers.items():
            if col in (1, 2):
                continue
            cell = ws.cell(row=4, column=col, value=txt)
            cell.font = FONT_HEADER
            cell.fill = PatternFill(start_color=COLOR_SUBHEADER_BG,
                                    end_color=COLOR_SUBHEADER_BG, fill_type="solid")
            cell.alignment = ALIGN_CENTER
            cell.border = THIN_BORDER
        ws.row_dimensions[2].height = 22
        ws.row_dimensions[3].height = 22
        ws.row_dimensions[4].height = 48

        # ---------- 写入工具 ----------
        def rate(a: int, b: int) -> float:
            """比率保留 4 位（Excel 按 0.00% 显示即 % 前 2 位），分母为 0 记 0"""
            return round(a / b, 4) if b else 0.0

        def band(row_idx: int, text: str) -> None:
            """货主分区条：深蓝通栏、左对齐（与页 1 的分区条同一套样式）"""
            ws.merge_cells(start_row=row_idx, start_column=1,
                           end_row=row_idx, end_column=ncol)
            cell = ws.cell(row=row_idx, column=1, value=text)
            cell.font = FONT_DASH_BAND
            cell.fill = FILL_DARK_BLUE
            cell.alignment = ALIGN_LEFT
            ws.row_dimensions[row_idx].height = 22

        def write_row(row_idx: int, label: str, day_label: Optional[str],
                      v: List[int], is_total: bool = False):
            """写一行：A 日期 / B 星期 / C~X 九组指标（Total 行 A:B 已合并，day_label 传 None）"""
            ws.cell(row=row_idx, column=1, value=label)
            if day_label is not None:
                ws.cell(row=row_idx, column=2, value=day_label)

            # 9 个基础量 → 12 个展示列（含 3 个差异 + 4 个比率）
            po, recv, put, pl_o, pl_a, pp_o, pp_a, box, store = v
            values = {
                3: po, 4: recv, 5: recv - po, 6: rate(recv, po),
                7: recv, 8: put, 9: put - recv, 10: rate(put, recv),
                11: pl_o, 12: pl_a, 13: pl_a - pl_o, 14: rate(pl_a, pl_o),
                15: pp_o, 16: pp_a, 17: pp_a - pp_o, 18: rate(pp_a, pp_o),
                19: box, 20: store,
                21: 0,                      # Delivery Complaint Count：无 WMS 数据源
            }
            rate_cols = {6, 10, 14, 18}
            for col, val in values.items():
                cell = ws.cell(row=row_idx, column=col, value=val)
                cell.number_format = "0.00%" if col in rate_cols else "#,##0"

            # 考勤三列：无数据源，写浅灰 "-"
            for col in (22, 23, 24):
                cell = ws.cell(row=row_idx, column=col, value=NO_DATA)
                cell.number_format = "General"
                cell.font = FONT_NODATA

            # 统一样式
            for col in range(1, ncol + 1):
                cell = ws.cell(row=row_idx, column=col)
                if col not in (22, 23, 24):
                    cell.font = FONT_TOTAL if is_total else FONT_DATA
                cell.alignment = ALIGN_CENTER
                cell.border = THIN_BORDER
                if is_total:
                    cell.fill = PatternFill(start_color=COLOR_TOTAL_BG,
                                            end_color=COLOR_TOTAL_BG, fill_type="solid")
            ws.row_dimensions[row_idx].height = 21

        def owner_daily(owner_id: str) -> List[List[int]]:
            """该货主周一~周日 7 行、每行 9 个基础量（无业务的休息日整行 0）"""
            rcv = self._index_by_day(d.get("receiving_daily"), "Receiving_Date", owner_id)
            put = self._index_by_day(d.get("putaway_daily"), "Putaway_Date", owner_id)
            pck = self._index_by_day(d.get("picking_daily"), "Document_Date", owner_id)
            out = self._index_by_day(d.get("outbound_daily"), "Document_Date", owner_id)
            rows = []
            for day in days:
                rows.append([
                    self._num(rcv.get(day), "po_qty"),
                    self._num(rcv.get(day), "receive_qty"),
                    self._num(put.get(day), "putaway_qty"),
                    self._num(pck.get(day), "order_pick_line"),
                    self._num(pck.get(day), "actual_pick_line"),
                    self._num(pck.get(day), "order_pick_qty"),
                    self._num(pck.get(day), "actual_pick_qty"),
                    self._num(out.get(day), "box_count"),
                    self._num(out.get(day), "store_count"),
                ])
            return rows

        # ---------- 各货主分块 ----------
        row = 5
        if not owners:
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)
            cell = ws.cell(row=row, column=1,
                           value="本期无货主作业记录  No owner operations in this week")
            cell.font = FONT_DATA
            cell.alignment = ALIGN_CENTER
            cell.border = THIN_BORDER
            row += 1
        else:
            for oid, oname in owners:
                band(row, f"货主 {oid} {oname}".strip())
                row += 1
                daily = owner_daily(oid)
                total = [sum(r[i] for r in daily) for i in range(9)]
                for i, day in enumerate(days):
                    write_row(row + i, f"{day.day}-{day.strftime('%b')}",
                              day.strftime("%a"), daily[i])
                row += len(days)
                ws.merge_cells(start_row=row, start_column=1,
                               end_row=row, end_column=2)
                write_row(row, "Total", None, total, is_total=True)
                row += 2                        # Total 后留 1 个空行

        # ---------- 列宽 / 冻结 ----------
        ws.column_dimensions["A"].width = 10
        ws.column_dimensions["B"].width = 12
        for col in range(3, ncol + 1):
            ws.column_dimensions[get_column_letter(col)].width = 13
        # 表头 + Date / Day of Week 两列冻结，滚动时始终可见
        ws.freeze_panes = "C5"

        # ---------- 口径说明 ----------
        notes = [
            f"注1　数据范围 = {week_start:%Y-%m-%d} ~ {week_end:%Y-%m-%d}（周一至周日），"
            f"全部 {len(owners)} 个货主合并在本页：深蓝分区条 = 一个货主，其下为周一~周日 + Total；"
            "周日无收发货记录属正常（休息日），故整行显示 0。",
            "注2　Putaway 按【上架作业日 operatedate】归集，与收货日不同步：当天上架的可能是前一天甚至更早收到的货，"
            "所以单日 Putaway 与当日收货量不可直接对比，会出现大额负差异或满足率 >100%；"
            "周合计的 putaway rate 才具可比性。",
            "注3　Picking 完成率可能 >100%，因实际拣货件数 realqty 可超过订单件数 goodsqty（超拣），"
            "按 WMS 原值呈现，不做封顶。",
            "注4　Attendance Report（Head Count / Working Hours / OT Hours）属 HR / 考勤系统，WMS 无数据源，"
            "以浅灰「-」占位；Delivery Complaint Count 属客服 / CRM 系统，当前固定为 0。",
            "注5　Difference 一律为「后者 − 前者」：Actual received − Inbound、Putaway − Inbound Received、"
            "Actual Picking − WH Order，负数表示短收 / 短拣 / 待上架。",
            "注6　某货主若只在部分业务环节有单（如 W04 只有入库、W90 只有拣货/出库），"
            "对应列显示 0 属正常，不是取数失败。",
        ]
        # 最后一块的 Total 之后已经空过 1 行，注脚直接接上，不再多留空行
        note_start = row
        for i, txt in enumerate(notes):
            r = note_start + i
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncol)
            cell = ws.cell(row=r, column=1, value=txt)
            cell.font = FONT_SMALL
            cell.alignment = ALIGN_LEFT
            _w = sum(2 if ord(ch) > 127 else 1 for ch in txt)
            ws.row_dimensions[r].height = 30 if _w > 150 else 18

        ws.sheet_view.showGridLines = False

    # ============================================================
    # 完整报表生成入口
    # ============================================================
    def generate_full_report(
        self,
        sheet_data_map: Optional[Dict] = None,
        report_date=None,
    ) -> str:
        """
        生成完整报表

        Args:
            sheet_data_map: 各 Sheet 的数据字典，键为 sheet_name
            report_date: 报表日期（date 或 datetime）。用于生成文件名，
                         默认取系统当前日期。

        Returns:
            生成的 Excel 文件路径
        """
        self.create_workbook()
        data_map = sheet_data_map or {}
        # 报表基准日期：用于文件名、当月日均计算
        self.report_date = report_date or datetime.now()

        # 先建明细页（总览需要引用其行号/列号），再建说明页与总览页
        # 集装箱跟踪：日报第一个明细页（按验收单 + 品牌，分未完成 / 已完成两段）
        self.add_container_tracking_sheet(data_map.get("container_tracking"))
        self.add_container_sheet(data_map.get("container"))
        self.add_retail_sheet(data_map.get("retail"))
        self.add_wholesale_sheet(data_map.get("wholesale"))
        self.add_requisition_sheet(data_map.get("requisition"))
        self.add_returns_store_sheet(data_map.get("returns_store"))
        self.add_returns_wholesale_sheet(data_map.get("returns_wholesale"))
        self.add_returns_dept_sheet(data_map.get("returns_dept"))
        self.add_inventory_sheet(data_map.get("inventory"))
        self.add_slow_moving_sheet(data_map.get("slow_moving"))
        # 呆滞明细：与页 10 同源（slow_moving 的 @query:slow_moving_detail），
        # 独立成页，单表头 + 连续数据行，不按库龄档分段（2026-11-18 拆分）
        self.add_slow_moving_detail_sheet(data_map.get("slow_moving"))
        self.add_delivery_variance_sheet(data_map.get("delivery_variance"))
        # 配送差异率：源 SQL 为「品牌 × 月份」，本页按「品牌为行、月份为列」（近 12 月）排，分数量/SKU 两块
        self.add_delivery_diff_rate_sheet(data_map.get("delivery_diff_rate"))
        self.add_fill_rate_sheet(data_map.get("fill_rate"))
        self.add_fill_rate_analysis_sheet(data_map.get("fill_rate_analysis"))
        # 品牌配送满足率分析：只按品牌 × 月份聚合，第二块为全品牌折线图
        self.add_brand_fill_rate_sheet(data_map.get("brand_fill_rate"))
        # 周报页只在 data_map 里真有 weekly_ops 时才建：
        #   weekly.include_in_daily = false 时 main.py / gui_app.py 会跳过这条 SQL，
        #   data_map 里没有该键，日报工作簿就不再出现「每周作业监控」页。
        include_weekly = "weekly_ops" in data_map
        if include_weekly:
            self.add_weekly_ops_sheet(data_map.get("weekly_ops"))

        self.add_guide_sheet(include_weekly=include_weekly)
        self.add_overview_sheet(data_map.get("overview"))

        # 说明页、总览页固定排在最前
        front = ["使用说明 Guide", "汇总总览 Overview"]
        ordered = front + [s.title for s in self.wb.worksheets if s.title not in front]
        self.wb._sheets = [self.wb[name] for name in ordered]

        # 文件名
        date_str = (report_date or datetime.now()).strftime("%Y%m%d")
        filename = self.config.get("filename_template", "Logistics_Orders_Inventory_Report_{date}.xlsx").format(date=date_str)

        return self.save(filename)

    # ============================================================
    # 周报（独立工作簿，按货主一页）
    # ============================================================
    def generate_weekly_report(
        self,
        sheet_data_map: Optional[Dict] = None,
        report_date=None,
        filename_template: Optional[str] = None,
        week_range: Optional[tuple] = None,
    ) -> str:
        """
        生成**独立**的周报 Excel。

        页序（2026-11-18 扩充）：
          1 周汇总总览 Overview            （按品牌，一周）
          2 库存 Inventory                 （与日报同源，当前时点快照）
          3 呆滞库存 Slow-moving           （与日报同源）
          4 配送差异率 Delivery Discrepancy（品牌 × 近 12 个月，千分比）
          5 品牌配送满足率分析 Brand Fill Rate（品牌 × 近 12 个月，行口径）
          6 每周作业监控 Weekly Ops        （全部货主合并在一页，周一~周日）

        与日报的关系：周报仍然**不建**说明页 / 日报总览页 / 各明细页，
        但页 2~5 直接复用日报的生成器与同一份 SQL（`sheet_10_inventory` /
        `sheet_11_slow_moving` / `sheet_18_delivery_diff_rate` / `sheet_17_brand_fill_rate`），
        只是页签去掉「9 / 10 / 13 / 16」这类日报页号前缀，避免在周报里被误读成页序。
        这 4 页的时间窗各自独立（库存为当前时点、差异率/满足率为近 12 个月），
        与周报的 {{WEEKLY_START}}~{{WEEKLY_END}} 无关。

        Args:
            sheet_data_map: {"weekly_ops": {...}, "inventory": {...}, "slow_moving": {...},
                             "delivery_diff_rate": {...}, "brand_fill_rate": {...}}
                            缺失的键对应页会以「暂无数据」占位，不会中断整份报表
            report_date: 报表基准日（用于文件名 {date}）
            filename_template: 文件名模板，含 {date} 占位符（基准日 YYYYMMDD）
            week_range: (周一, 周日)；应传 QueryBuilder 的 WEEKLY_START/END，
                保证标题区间与 SQL 过滤条件完全一致。None 时按基准日推算

        Returns:
            生成的 Excel 文件路径
        """
        self.create_workbook()
        data_map = sheet_data_map or {}
        self.report_date = report_date or datetime.now()
        self._week_range = week_range

        # 页 1：周汇总总览（按品牌）
        self.add_weekly_overview_sheet(data_map.get("weekly_ops"))
        # 页 2~5：复用日报生成器，页名去掉日报页号前缀
        self.add_inventory_sheet(data_map.get("inventory"), name=self.WEEKLY_INVENTORY_NAME)
        self.add_slow_moving_sheet(data_map.get("slow_moving"),
                                   name=self.WEEKLY_SLOW_MOVING_NAME)
        self.add_delivery_diff_rate_sheet(data_map.get("delivery_diff_rate"),
                                          name=self.WEEKLY_DIFF_RATE_NAME)
        self.add_brand_fill_rate_sheet(data_map.get("brand_fill_rate"),
                                       name=self.WEEKLY_BRAND_FILL_NAME)
        # 页 6：每周作业监控（全部货主合并在一页）
        self.add_weekly_ops_sheet(data_map.get("weekly_ops"))
        self.wb.active = 0

        date_str = (report_date or datetime.now()).strftime("%Y%m%d")
        template = filename_template or "Weekly_WH_Ops_Report_{date}.xlsx"
        return self.save(template.format(date=date_str))

