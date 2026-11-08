"""
Excel 报表生成模块 — 核心模块
对标 Warehouse_Operations_Dashboard_v83.xlsx 模板结构
"""
import logging
import os
import re
from calendar import monthrange
from datetime import date, datetime, timedelta
from typing import Dict, List, Optional, Any

import openpyxl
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


def last_week_range(base) -> tuple:
    """
    由基准日推算「上周一 ~ 上周日」。

    与 QueryBuilder 的 {{LAST_WEEK_START}} / {{LAST_WEEK_END}} 同口径，
    周报 SQL、Excel 标题、邮件主题三处必须一致，故统一走这个函数。

    Args:
        base: date 或 datetime；为 None 时取当天

    Returns:
        (上周一, 上周日) 均为 date
    """
    if base is None:
        base = datetime.now()
    if isinstance(base, datetime):
        base = base.date()
    start = base - timedelta(days=base.weekday() + 7)
    return start, start + timedelta(days=6)


class ReportGenerator:
    """仓库运营日报 Excel 生成器"""

    def __init__(self, output_dir: str, config: dict):
        self.output_dir = output_dir
        self.config = config
        self.wb = None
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
            include_weekly: 是否包含「⑭ 每周作业监控」这一条说明。
                日报工作簿不含周报页时传 False，避免说明里提到不存在的页；
                过滤后条目编号会自动重排（1..N 连续）。
        """
        ws = self.wb.create_sheet("使用说明 Guide")

        # ================= 行 1: 标题 =================
        ws.merge_cells("A1:C1")
        cell = ws["A1"]
        cell.value = "看板使用说明  Dashboard Guide"
        cell.font = FONT_DASH_TITLE
        cell.fill = FILL_DARK_BLUE
        cell.alignment = ALIGN_CENTER
        ws.row_dimensions[1].height = 33.75

        # ================= 行 2~20: 说明条目 =================
        guides = [
            ["1", "数据维度",
             "全部指标按品牌分行，每行 = 一个品牌；品牌名为空归入「未分类 Unclassified」，排在品牌列表最后。"],
            ["2", "时间口径",
             "列顺序统一为：今日 → 本周 → 上周 → 本月 → 上月（Today / This Week / Last Week / MTD / Last Month）。"
             "零售 / 批发 / 领用三类发货按「配货日期 Allocate_Date」归集（与拣货箱数同口径），其余页面按单据日期 Sheet_Date。"],
            ["3", "① 集装箱跟踪 Container Tracking",
             "数据源为验收单 imchecksum / imchecksumitem + DHA 单 imimport / imimportitem + 品牌维表 bmgoodsowner / bmbrand；"
             "一行 = 一张验收单 × 一个品牌。按单据首次验收日 DATE(MIN(editdate)) 归集滚动 30 天（含当天），排除 flag=99 作废单与货主 W90。"
             "Po单号取验收单备注 note（描述文本，非纯 PO 号）；PO数量 = DHA 单 imimportitem.qty 合计，"
             "验收数量 = 验收明细 checkqty 合计，差异数量 = 二者之差。"
             "第一部分「未完成 INSPECTING」(flag=0) 全部品牌连续显示、不插空白行；"
             "第二部分「已完成 COMPLETED」(flag=100) 按品牌分块，块内自带表头、品牌编码/名称列纵向合并，块间留 1 个空白行。"
             "验收日期显示 yyyy-mm-dd，开始/结束验收时间与关单时间显示 yyyy-mm-dd hh:mm:ss。"
             "第一部分中「未完成且验收日期距报表基准日超过 5 天」的行整行浅红填充 + 深红字（滞留预警），"
             "已完成段不受影响。"],
            ["4", "② 收货 Receiving",
             "五时段：订单数 Orders、SKU数 SKU Count、订单数量 Order Qty、验收数量 Received Qty、差异数量 Diff Qty（= 订单数量 − 验收数量）。"
             "数据源为验收单 imchecksum / imchecksumitem，按验收明细 operatedate 归集（含时分秒，按时段半开区间取值），排除 flag=99 作废单；"
             "SKU数 = 订单×SKU 行数。月度统计按品牌分块转置（同 ③~⑧ 页版式）：A 列品牌合并、块间留空白行、指标作行、C~N 为近 12 个月、O 列年度合计；末块「全品牌小计」取全品牌去重口径。"
             "末列环比与 WoW / MoM 汇总行基于「订单数量」。"],
            ["5", "③ 零售发货 / 月度统计版式",
             "五时段：发货店数、订单数、订单行数、订单数量、实际拣货箱数（黄底加粗）；日期按配货日 Allocate_Date 归集。"
             "月度统计按品牌分块转置：A 列品牌（同一品牌块内纵向合并）、B 列指标为行、C~N 为近 12 个月、O 列为年度合计；各品牌块之间留 1 个空白行；末块「全品牌小计」取全品牌去重口径（去重类指标不可由品牌块相加得到）。"
             "④ 批发 / ⑤ 领用 / ⑥⑦⑧ 退货五页月度统计区统一采用同一版式。"],
            ["6", "④ 批发客户发货",
             "五时段：批发客户数、订单数、订单行数、订单数量、实际拣货箱数（黄底加粗）；日期按配货日 Allocate_Date 归集。"
             "月度统计同 ③ 按品牌分块转置（A 列品牌合并、块间留空白行、末块全品牌小计）。"],
            ["7", "⑤ 领用部门发货",
             "五时段：领用部门数、订单数、订单行数、订单数量、实际拣货箱数（黄底加粗）；日期按配货日 Allocate_Date 归集。"
             "月度统计同 ③ 按品牌分块转置（A 列品牌合并、块间留空白行、末块全品牌小计）。"],
            ["8", "⑥ 退货-门店",
             "五时段：退货门店数、订单数、订单行数、退货数量（无「件数环比」列）。"
             "月度统计同 ③ 按品牌分块转置（A 列品牌合并、块间留空白行、末块全品牌小计）。"],
            ["9", "⑦ 退货-批发客户",
             "五时段：退货批发客户数、订单数、订单行数、退货数量（无「件数环比」列）。"
             "月度统计同 ③ 按品牌分块转置（A 列品牌合并、块间留空白行、末块全品牌小计）。"],
            ["10", "⑧ 退货-领回部门",
             "五时段：领回退回部门数、订单数、订单行数、退货数量（无「件数环比」列）。"
             "月度统计同 ③ 按品牌分块转置（A 列品牌合并、块间留空白行、末块全品牌小计）。"],
            ["11", "口径天数（关键）",
             "黄色格 B23 = 本月已进行天数、B24 = 上月总天数，由程序按报表基准日自动计算；"
             "明细表的「日均」与环比均以这两天数为基准。"],
            ["12", "日均指标",
             "各明细表月度区末行「本月日均」= 本月累计 ÷ 本月已进行天数，用于剔除天数差异后的真实节奏对比。"],
            ["13", "退货汇总",
             "总览页将三类退货按品牌加总为退货合计与退货率，一页看清逆向物流压力。"],
            ["14", "发货箱数",
             "五时段发货箱数均为实际拣货录入（黄底加粗），不由订单数量折算；"
             "日均箱数 = 本月箱数 ÷ 本月已进行天数。"],
            ["15", "⑨ 库存 Inventory",
             "按品牌(分类)分行，品牌名称后为商品品项 Sku_Count（按品牌 COUNT(DISTINCT gdid) 去重）；"
             "7 个存货地各含数量与金额，另加合计数量、合计金额列；"
             "存货地可扩展（在合计列前插入 2 列即可）。"],
            ["16", "⑩ 呆滞库存 Slow-moving",
             "商品品项 Sku_Count 为该品牌 SKU 品项总数；4 档动销 SKU 数："
             "≤30 / 31-90 / 91-180 / >180 天，含各档占比% 与呆滞率；"
             "呆滞率 =（91-180 + >180）÷ 合计。"],
            ["17", "⑪ 配送差异 Delivery Variance",
             "按 Ration_Dif 分三套完整纵向排列：短发 Short（1）/ 超发 Over（2）/ "
             "全部差异 All Variances（1+2，SQL 单独聚合去重指标，与改造前口径一致）；"
             "每套含「品牌 × 五时段」+「月度统计按品牌分块转置」（同 ③ 零售发货页），"
             "月度块 A 列标签为「类型·品牌」组合、块间留空白行、末块为该类型全品牌小计；"
             "4 指标：差异门店数、差异订单数、差异行数、差异数量；无「件数环比」列。"],
            ["18", "⑫ ⑬ 配送满足率 / 满足率分析",
             "满足率 = 配送总量 ÷ 订单总量；分析页为「门店 · 品牌 × 月份」交叉表，月份列与「年度合计」「月均」统一按百分比显示（% 前 2 位小数）。"
             "年度合计 = 12 个月显示值之和，月均 = 有数据月份的平均值，两者与月份列完全对得上。"
             "口径：仅统计 Flag=100 的正式单据，并剔除 6 个物料品类（Category_No 201/202/103/118/120/507：门店用品、非库存赠品样品、GWP、物料、配件、N2）。"
             "交叉表中「-」表示该月无出库记录（无业务），与「0.00%（有单但一件未配送）」不同。"],
            ["19", "⑭ 每周作业监控",
             "独立周报页：行 = 周一~周日 + Total，列 = 入库收货 / 入库上架 / 拣货(按行·按件) / 出库 / 考勤；"
             "数据范围固定为上周一~上周日，与日报的「今日/本周/本月」口径无关。"
             "按货主（Owner_ID）各建一页，页签名为「每周作业监控 Weekly Ops W01」这类形式，标题注明第几页；"
             "某货主只在部分环节有单时对应列显示 0，属正常。"
             "另有同名独立周报文件 Warehouse_Operations_Weekly_*.xlsx 单独发邮件，内容与本页相同。"
             "Putaway 按上架作业日归集（非收货日），故单日会出现负差异或 >100%，周合计才可比；"
             "Picking 完成率可 >100%（超拣）。考勤三列与 Delivery Complaint 无 WMS 数据源，留空/记 0。"],
            ["20", "配色",
             "蓝=到货 绿=零售 橙=批发 紫=领用 红/深橙/紫红=三类退货，看颜色即知业务渠道；"
             "集装箱跟踪页状态列浅黄=未完成、浅绿=已完成；整行浅红=未完成且验收日期超过 5 天（滞留预警）。"],
            ["21", "更新",
             "报表由程序按基准日自动重算，保留黄色合计行与公式，直接覆盖品牌行数据即可；建议更新前备份。"],
        ]

        # 日报工作簿不含周报页时，去掉这一条说明（编号在下面统一重排）
        if not include_weekly:
            guides = [g for g in guides if "每周作业监控" not in str(g[1])]

        for i, row_data in enumerate(guides, start=2):
            for col, val in enumerate(row_data, start=1):
                if col == 1:
                    val = str(i - 1)          # 编号按实际条目重排，保证 1..N 连续
                cell = ws.cell(row=i, column=col, value=val)
                cell.border = BORDER_BF
                if col == 1:
                    cell.font = FONT_DASH_IDX
                    cell.alignment = ALIGN_CENTER
                    cell.fill = FILL_LABEL
                elif col == 2:
                    cell.font = FONT_DASH_LABEL
                    cell.alignment = ALIGN_LEFT
                    cell.fill = FILL_LABEL
                else:
                    cell.font = FONT_DASH_TEXT
                    cell.alignment = ALIGN_LEFT
            # 行高自适应：C 列宽 88，按显示宽度（中文=2）判断，2 行放不下就给 3 行高度
            _txt = str(row_data[2])
            _w = sum(2 if ord(ch) > 127 else 1 for ch in _txt)
            ws.row_dimensions[i].height = 45 if _w > 176 else 30

        # ================= 口径参数（行号按说明条目数动态计算） =================
        pr = 2 + len(guides) + 1          # 说明条目从第 2 行起，空一行后放口径参数
        ws.row_dimensions[pr - 1].height = 21.75
        ws.merge_cells(start_row=pr, start_column=1, end_row=pr, end_column=3)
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
            a = ws.cell(row=i, column=1, value=label)
            a.font = FONT_DASH_LABEL
            a.alignment = Alignment(horizontal="left", vertical="center")
            a.border = BORDER_BF

            b = ws.cell(row=i, column=2, value=value)
            b.font = Font(name="微软雅黑", size=10, bold=True, color="C55A11")
            b.fill = FILL_INPUT
            b.alignment = ALIGN_CENTER
            b.number_format = "#,##0"
            b.border = BORDER_BF

            c = ws.cell(row=i, column=3, value=desc)
            c.font = FONT_DASH_TEXT
            c.alignment = ALIGN_LEFT
            c.border = BORDER_BF
            ws.row_dimensions[i].height = 25.5

        for r in range(pr + 3, pr + 6):
            ws.row_dimensions[r].height = 15

        # 列宽（对齐设计稿）
        ws.column_dimensions["A"].width = 6
        ws.column_dimensions["B"].width = 32
        ws.column_dimensions["C"].width = 88

    # ============================================================
    # Sheet 2: 汇总总览 Overview
    # ============================================================
    # 明细页名称（跨表引用用）
    SH_CONTAINER = "2 收货 Receiving"
    SH_RETAIL = "3 零售发货 Retail"
    SH_WHOLESALE = "4 批发客户发货 Wholesale"
    SH_REQUISITION = "5 领用部门 Requisition"
    SH_RET_STORE = "6 退货(门店) Returns"
    SH_RET_WHOLESALE = "7 退货(批发) Wholesale"
    SH_RET_DEPT = "8 退货(部门) Dept"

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
                      「11 配送差异」在同一页区分不同差异类型；默认空串，其它页不变。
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
            data: {query_name: [rows]}，其中
                  brand_period = 长表（period / brand_code / brand_name / 各指标）
                  monthly_12m  = 按月汇总（month / 各指标）
                  也兼容直接传行列表（按「今日」处理）
            empty_columns: 需留空的指标 key
            show_mom: 是否在最右侧输出「件数环比 PCS MoM %」列。
                      退货类（门店/批发/部门）与配送差异 Sheet 不需要该列，传 False。
            monthly_by_brand: 月度统计区是否按品牌分块并转置（目前「2 收货」~「8 退货(部门)」共 7 页开启）。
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
                      用于「11 配送差异」在同一页纵向排多套；默认 None / 0 时行为不变。
            block_label_prefix: 月度转置块 A 列标签前缀，默认空串。
            record_meta / set_layout: 是否写 _sheet_meta / 设置列宽冻结，默认 True。
        """
        ws = target_ws if target_ws is not None else self.wb.create_sheet(sheet_name)
        ro = row_offset
        r1, r2, r3, r4 = 1 + ro, 2 + ro, 3 + ro, 4 + ro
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

        # ================= 行 3: 一级表头（时段） =================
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

        # ================= 行 4: 二级表头（指标） =================
        for p_key, _label, _color in period_defs:
            for i, m in enumerate(metrics):
                cell = ws.cell(row=r4, column=period_start[p_key] + i, value=m["label"])
                cell.font = FONT_HEADER
                cell.alignment = ALIGN_CENTER
                cell.fill = PatternFill(
                    start_color=COLOR_SUBHEADER_BG, end_color=COLOR_SUBHEADER_BG, fill_type="solid")
                cell.border = THIN_BORDER

        # ================= 行 5+: 数据行 =================
        data_start_row = 5 + ro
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
                ws.freeze_panes = "B5"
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
            ws.freeze_panes = "B5"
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
            sheet_name="6 退货(门店) Returns",
            title="⑥ 退货-门店  Returns (Stores)",
            subtitle="按品牌 · 五维度：今日 / 本周 / 上周 / 本月 / 上月   ｜   月度统计（按品牌分块转置）：A列同品牌合并 · B列指标 · C~N列月份 · O列年度合计；块间留空白行，末块为全品牌小计",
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
            sheet_name="7 退货(批发) Wholesale",
            title="⑦ 退货-批发客户  Returns (Wholesale)",
            subtitle="按品牌 · 五维度：今日 / 本周 / 上周 / 本月 / 上月   ｜   月度统计（按品牌分块转置）：A列同品牌合并 · B列指标 · C~N列月份 · O列年度合计；块间留空白行，末块为全品牌小计",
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
            sheet_name="8 退货(部门) Dept",
            title="⑧ 退货-领回部门  Returns (Dept)",
            subtitle="按品牌 · 五维度：今日 / 本周 / 上周 / 本月 / 上月   ｜   月度统计（按品牌分块转置）：A列同品牌合并 · B列指标 · C~N列月份 · O列年度合计；块间留空白行，末块为全品牌小计",
            metrics=metrics,
            data=data,
            monthly_by_brand=True,
            show_mom=False,  # 退货页不输出「件数环比」列
        )

    def add_delivery_variance_sheet(self, data=None):
        """Sheet 11: 配送差异（短发 / 超发 / 全部差异 三套，各带月度转置区）"""
        sheet_name = "11 配送差异 Delivery Variance"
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
        c = ws.cell(row=1, column=1, value="⑪ 配送差异  Delivery Variance")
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

        # ---------- 三套完整纵向排列，套间留 1 个空白行 ----------
        row_offset = 3
        for g, heading, prefix in GROUPS:
            group_data = {k: split[k][g] for k in QUERY_KEYS}
            self.add_brand_period_sheet(
                sheet_name=sheet_name,
                title=f"配送差异 Delivery Variance ｜ {heading}",
                subtitle=(f"口径：{heading}   ｜   按品牌 · 五维度：今日 / 本周 / 上周 / 本月 / 上月"
                          f"   ｜   月度统计按品牌分块转置（A列 {prefix}·品牌 · B列指标 · "
                          f"C~N月份 · O年度合计；块间留空白行，末块为该类型全品牌小计）"),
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

        # ---------- 整页列宽 / 冻结 ----------
        ws.column_dimensions["A"].width = 26
        ws.column_dimensions["B"].width = 18
        for col in range(3, 16):
            ws.column_dimensions[get_column_letter(col)].width = 13
        ws.freeze_panes = "B3"
        return ws

    # ============================================================
    # 特殊 Sheet: 库存 Inventory
    # ============================================================
    def add_inventory_sheet(self, data=None):
        """Sheet 10: 库存（按品牌 × 存货地透视，数量 + 金额）"""
        ws = self.wb.create_sheet("9 库存 Inventory")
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
        # brands: {brand_id: {"name": 品牌名, "cells": {dept_id: (qty, amount)}}}
        brands: Dict[Any, Dict[str, Any]] = {}
        dept_names: Dict[str, str] = {}
        for r in rows:
            bid = r.get("Brand_ID")
            dept = str(r.get("Department_ID") or "").strip()
            qty = float(r.get("Inventory_Qty") or 0)
            amt = float(r.get("Inventory_Amount") or 0)
            if bid not in brands:
                brands[bid] = {"name": (r.get("Brand_Name") or "").strip(), "cells": {}}
            if dept and dept not in dept_names:
                dept_names[dept] = (r.get("Department_Name") or "").strip()
            prev = brands[bid]["cells"].get(dept)
            brands[bid]["cells"][dept] = (prev[0] + qty, prev[1] + amt) if prev else (qty, amt)

        # 存货地按编码升序，动态生成列
        # 实际库位: 000000 Normal / 000001 Damaged / 000008 Marketing / 000009 Near Expiry
        #           777777 Discrepancy / 888888 lock dept / 999999 Overseas
        depts = sorted(dept_names.keys())
        n_dept = len(depts)
        sku_col = 3                     # C 列：商品品项 Sku_Count
        first_dept_col = 4              # D 列起：各存货地 数量/金额 对
        total_col = first_dept_col + n_dept * 2   # 合计-数量列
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
            ws.merge_cells(start_row=2, start_column=col, end_row=2, end_column=col + 1)
            ws.cell(row=3, column=col, value="数量\nQty")
            ws.cell(row=3, column=col + 1, value="金额\nAmount")
            col += 2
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
                    qty, amt = info["cells"].get(d, (0.0, 0.0))
                    ws.cell(row=row, column=c, value=qty).number_format = "#,##0"
                    ws.cell(row=row, column=c + 1, value=amt).number_format = "#,##0.00"
                    row_qty += qty
                    row_amt += amt
                    c += 2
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
                is_qty = (c == sku_col) or (c == total_col) or (
                    c >= first_dept_col and (c - first_dept_col) % 2 == 0
                )
                cell.number_format = "#,##0" if is_qty else "#,##0.00"

        # ---------- 列宽 / 冻结 ----------
        ws.column_dimensions["A"].width = 12
        ws.column_dimensions["B"].width = 16
        for c in range(3, last_col + 1):
            ws.column_dimensions[get_column_letter(c)].width = 13
        ws.freeze_panes = "C4"

    # ============================================================
    # 特殊 Sheet: 呆滞库存 Slow-moving
    # ============================================================
    def add_slow_moving_sheet(self, data=None):
        """Sheet 11: 呆滞库存"""
        ws = self.wb.create_sheet("10 呆滞库存 Slow-moving")
        ws.append(["呆滞库存  Slow-moving（按品牌 · 动销天数分档）"])
        ws.merge_cells("A1:M1")
        ws["A1"].font = FONT_TITLE
        ws["A1"].fill = PatternFill(start_color=COLOR_TITLE_BG, end_color=COLOR_TITLE_BG, fill_type="solid")
        ws["A1"].alignment = ALIGN_CENTER
        ws.row_dimensions[1].height = 25

        headers = [
            "品牌编码\nBrand Code", "品牌名称\nBrand Name",
            "商品品项\nSku_Count",
            "≤30天\n0-30d", "31-90天\n31-90d", "91-180天\n91-180d", ">180天\n>180d",
            "合计\nTotal", "≤30占比%\n0-30%", "31-90占比%\n31-90%",
            "91-180占比%\n91-180%", ">180占比%\n>180%", "呆滞率%\nSlow Rate"
        ]
        ws.append(headers)
        for c, h in enumerate(headers, 1):
            cell = ws.cell(row=2, column=c, value=h)
            cell.font = FONT_HEADER
            cell.alignment = ALIGN_CENTER
            cell.fill = PatternFill(start_color=COLOR_HEADER_BG, end_color=COLOR_HEADER_BG, fill_type="solid")
            cell.border = THIN_BORDER

        # 品牌数据（真实查询结果）
        rows = self._extract_rows(data, "slow_moving")
        start_row = 3
        if not rows:
            ws.cell(row=start_row, column=1, value="暂无呆滞库存数据")
            ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=13)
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

                ws.cell(row=row, column=1, value=r.get("Brand_ID"))
                ws.cell(row=row, column=2, value=(r.get("Brand_Name") or "").strip())
                # C 列：SQL 返回的 Sku_Count（该品牌 SKU 品项数）
                ws.cell(row=row, column=3,
                        value=int(r.get("Sku_Count") or 0)).number_format = "#,##0"
                for i, v in enumerate([b30, b90, b180, bmore, total], start=4):
                    ws.cell(row=row, column=i, value=v).number_format = "#,##0"
                # 各段占比 = 段数量 / 合计（合计列已右移到 H）
                for c, src in zip(range(9, 13), range(4, 8)):
                    ws.cell(
                        row=row, column=c,
                        value=f"=IF($H{row}=0,0,{get_column_letter(src)}{row}/$H{row})",
                    ).number_format = "0.00%"
                # 呆滞率 = (91-180天 + >180天) / 合计 → (F+G)/H
                ws.cell(
                    row=row, column=13,
                    value=f"=IF($H{row}=0,0,(F{row}+G{row})/$H{row})",
                ).number_format = "0.00%"

                for c in range(1, 14):
                    cell = ws.cell(row=row, column=c)
                    cell.font = FONT_DATA
                    cell.alignment = ALIGN_CENTER
                    cell.border = THIN_BORDER
                row += 1
            total_row = row

        # 合计
        ws.cell(row=total_row, column=1, value="合计 Total")
        ws.merge_cells(f"A{total_row}:B{total_row}")
        if rows:
            # C 列 Sku_Count 与 D~H 分档/合计列一并求和
            for c in range(3, 9):
                col_letter = get_column_letter(c)
                ws.cell(row=total_row, column=c, value=f"=SUM({col_letter}{start_row}:{col_letter}{total_row - 1})")
            # 合计占比按整体计算，而非各行平均
            for c, src in zip(range(9, 13), range(4, 8)):
                src_letter = get_column_letter(src)
                ws.cell(
                    row=total_row, column=c,
                    value=f"=IF($H{total_row}=0,0,{src_letter}{total_row}/$H{total_row})",
                ).number_format = "0.00%"
            ws.cell(
                row=total_row, column=13,
                value=f"=IF($H{total_row}=0,0,(F{total_row}+G{total_row})/$H{total_row})",
            ).number_format = "0.00%"

        for c in range(1, 14):
            cell = ws.cell(row=total_row, column=c)
            cell.font = FONT_TOTAL
            cell.alignment = ALIGN_CENTER
            cell.fill = PatternFill(start_color=COLOR_TOTAL_BG, end_color=COLOR_TOTAL_BG, fill_type="solid")
            cell.border = THIN_BORDER
            if 3 <= c <= 8:
                cell.number_format = "#,##0"

        for c in range(1, 14):
            ws.column_dimensions[get_column_letter(c)].width = 14
        ws.freeze_panes = "C3"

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
            value=(f"按单据首次验收日 Receive_Date 归集 · 滚动 30 天含当天 "
                   f"（{d_start:%Y-%m-%d} ~ {rd:%Y-%m-%d}）   ｜   "
                   "未完成：全部品牌连续显示   ｜   已完成：按品牌分块（块间留空白行）   ｜   "
                   "Po单号取验收单备注 note；排除 flag=99 作废单与货主 W90"),
        )
        cell.font = FONT_SMALL
        cell.alignment = ALIGN_LEFT
        ws.row_dimensions[2].height = 22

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
        row = 3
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

        # ---------- 列宽 / 冻结 ----------
        widths = [12, 20, 14, 22, 44, 18, 13, 21, 21, 21, 13, 13, 13]
        for c, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(c)].width = w
        ws.freeze_panes = "C3"
        return ws

    # ============================================================
    # 特殊 Sheet: 配送满足率 Fill Rate
    # ============================================================
    def add_fill_rate_sheet(self, data=None):
        """Sheet 13: 配送满足率"""
        ws = self.wb.create_sheet("12 配送满足率 Fill Rate")
        ws.append(["⑫ 配送满足率 Fill Rate（按门店 / 品牌 / 月份明细）"])
        ws.merge_cells("A1:J1")
        ws["A1"].font = FONT_TITLE
        ws["A1"].fill = PatternFill(start_color=COLOR_TITLE_BG, end_color=COLOR_TITLE_BG, fill_type="solid")
        ws["A1"].alignment = ALIGN_CENTER
        ws.row_dimensions[1].height = 25

        headers = [
            "门店编码\nStore Code", "门店名称\nStore Name",
            "品牌编码\nBrand Code", "品牌名称\nBrand Name",
            "月份\nMonth", "订单总量\nOrdered", "分配总量\nAllocated",
            "配送总量\nDelivered", "分配满足率%\nAlloc Fill Rate", "配送满足率%\nDeliv Fill Rate"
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
            ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=10)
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
                for c in range(1, 11):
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
            for c in (6, 7, 8):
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
        for c in range(1, 11):
            cell = ws.cell(row=total_row, column=c)
            cell.font = FONT_TOTAL
            cell.alignment = ALIGN_CENTER
            cell.fill = PatternFill(start_color=COLOR_TOTAL_BG, end_color=COLOR_TOTAL_BG, fill_type="solid")
            cell.border = THIN_BORDER
            if c in (6, 7, 8):
                cell.number_format = "#,##0"
            elif c in (9, 10):
                cell.number_format = "0.00%"

        # 列宽 / 冻结
        ws.column_dimensions["A"].width = 12
        ws.column_dimensions["B"].width = 20
        ws.column_dimensions["C"].width = 12
        ws.column_dimensions["D"].width = 16
        ws.column_dimensions["E"].width = 11
        for c in range(6, 11):
            ws.column_dimensions[get_column_letter(c)].width = 14
        ws.freeze_panes = "A3"

    # ============================================================
    # 特殊 Sheet: 配送满足率分析 Fill Rate Analysis
    # ============================================================
    def add_fill_rate_analysis_sheet(self, data=None):
        """Sheet 14: 配送满足率分析（交叉表：门店·品牌 × 月份）"""
        ws = self.wb.create_sheet("13 配送满足率分析 Fill Rate Analysis")

        # 固定列头
        fixed_headers = [
            "门店编码\nStore Code", "门店名称\nStore Name",
            "品牌编码\nBrand Code", "品牌名称\nBrand Name"
        ]
        # 12 个月份列（从当前月往前推11个月，共12个月）
        now = datetime.now()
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

        ws.append(["⑬ 配送满足率分析 Fill Rate Analysis（门店 × 品牌 × 月份交叉）　注：「-」= 该月无出库记录，非满足率 0%"])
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
                    }
                month = row.get("month", "")
                rate = row.get("deliv_fill_rate")
                if month:
                    pivot[key]["months"][month] = rate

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
                # 累加用「显示值」（先按 2 位小数百分比舍入），保证 12 个月相加 = 年度合计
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

                # 年度合计（12 个月求和），按百分比显示、% 前 2 位小数，与月份列同口径
                annual_col = 5 + len(months)
                if non_null:
                    ws.cell(row=current_row, column=annual_col,
                            value=round(sum(month_values), 4)).number_format = "0.00%"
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
    # Sheet 14: 每周作业监控 Weekly Operations Monitoring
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

    @staticmethod
    def _weekly_sheet_name(index: int, owner_id: str) -> str:
        """
        生成 sheet 名：`每周作业监控 Weekly Ops W01`。

        中英文标题 + 货主参数。**不再带 `13-{i}` 编号** —— 独立周报文件里只有周报页，
        编号会让业务方误以为它是某张大表的第 13 项。

        Excel sheet 名上限 31 字符，且不能含 : \\ / ? * [ ]，货主编码一般是
        3 位字母数字，正常不会超；异常长的编码做截断兜底。

        Args:
            index: 第几页（当前只用于调用方排序，页签里不再体现）
            owner_id: 货主编码（W01…）
        """
        base = f"每周作业监控 Weekly Ops {owner_id}".strip()
        for ch in ':\\/?*[]':
            base = base.replace(ch, "_")
        return base[:31]

    def add_weekly_ops_sheets(self, data=None):
        """
        Sheet 14-x: 每周作业监控 —— **按货主（Owner_ID）各建一页**。

        以前 SQL 写死 ownerid='W01'，只出一页；现在 SQL 按 Owner_ID 分组返回，
        这里按 Owner_ID 拆成多个 sheet（W01 / W02 / W03 / W04 / W90 …）。
        数据范围固定为「上周一 ~ 上周日」，与 SQL 里的 {{LAST_WEEK_START}} 同口径。
        """
        d = data if isinstance(data, dict) else {}
        owners = self.weekly_owners(d)
        if not owners:
            # 取数失败时仍建一页占位，避免整份报表缺页
            self._build_weekly_ops_sheet("", "", d, 1, 1)
            return
        for i, (oid, oname) in enumerate(owners, start=1):
            self._build_weekly_ops_sheet(oid, oname, d, i, len(owners))

    def _build_weekly_ops_sheet(self, owner_id: str, owner_name: str, data: dict,
                                index: int, count: int):
        """
        建一页周报：行 = 周一~周日 + Total，列 = 入库/拣货/出库/考勤。

        Args:
            owner_id: 货主编码（W01…）；空串表示无数据占位页
            owner_name: 货主名称
            data: 4 个查询结果（含全部货主，本方法内部按 owner_id 过滤）
            index / count: 第几页 / 共几页（用于 sheet 名与标题）
        """
        ws = self.wb.create_sheet(self._weekly_sheet_name(index, owner_id or "无数据"))

        # ---------- 上周一 ~ 上周日 ----------
        week_start, week_end = last_week_range(self.report_date)
        days = [week_start + timedelta(days=i) for i in range(7)]

        # ---------- 取数（只取当前货主的行）----------
        d = data if isinstance(data, dict) else {}
        owner_key = owner_id or None
        rcv = self._index_by_day(d.get("receiving_daily"), "Receiving_Date", owner_key)
        put = self._index_by_day(d.get("putaway_daily"), "Putaway_Date", owner_key)
        pck = self._index_by_day(d.get("picking_daily"), "Document_Date", owner_key)
        out = self._index_by_day(d.get("outbound_daily"), "Document_Date", owner_key)

        # ---------- 逐日指标 ----------
        # 每行 9 个基础量：PO / 实收 / 上架 / 拣货行(订单,实际) / 拣货件(订单,实际) / 箱数 / 门店数
        daily = []
        for day in days:
            daily.append([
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
        total = [sum(r[i] for r in daily) for i in range(9)]

        # ---------- 表头定义 ----------
        # (列号, 表头文字)；分组区见下方 merge 定义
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
            (1, 2, 2, "Date"),                      # A2:A4 纵向合并
            (3, 10, 2, "Inbound"),
            (11, 18, 2, "Picking"),
            (19, 21, 2, "Outbound"),
            (22, 24, 2, "Attendance Report"),       # V2:X3 纵向合并
            (3, 6, 3, "Inbound Receiving"),
            (7, 10, 3, "Inbound Putaway"),
            (11, 14, 3, "WH Order (by Lines)"),
            (15, 18, 3, "WH Order (by Pieces)"),
            (19, 21, 3, "Goods Outbound"),
        ]

        # ---------- 行 1: 标题 ----------
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
        c = ws.cell(row=1, column=1)
        owner_label = f"货主 {owner_id} {owner_name}".strip() if owner_id else "货主（无数据）"
        page_label = f"　第 {index}/{count} 页" if count > 1 else ""
        # 标题格式：`每周作业监控 Weekly Operations Monitoring　货主 W01 MMS Warehouse（…）`
        # 不带 `13-{i}` 编号（与页签保持一致，见 _weekly_sheet_name）
        c.value = (
            f"每周作业监控 Weekly Operations Monitoring"
            f"　{owner_label}"
            f"（{week_start:%Y-%m-%d} ~ {week_end:%Y-%m-%d}　周一至周日{page_label}）"
        )
        c.font = FONT_TITLE
        c.fill = PatternFill(start_color=COLOR_TITLE_BG, end_color=COLOR_TITLE_BG, fill_type="solid")
        c.alignment = ALIGN_CENTER
        ws.row_dimensions[1].height = 26

        # ---------- 行 2~4: 三级表头 ----------
        # A2:B4 纵向合并（Date / Day of Week）
        ws.merge_cells("A2:A4")
        ws.merge_cells("B2:B4")
        # 分组区横向/纵向合并
        for c1, c2, r, txt in groups:
            if txt == "Attendance Report":
                ws.merge_cells(start_row=2, start_column=c1, end_row=3, end_column=c2)
            elif txt == "Date":
                continue  # 已单独处理
            else:
                ws.merge_cells(start_row=r, start_column=c1, end_row=r, end_column=c2)
            cell = ws.cell(row=r, column=c1, value=txt)

        # 分组标题样式
        for c1, c2, r, txt in groups:
            if txt == "Date":
                cell = ws.cell(row=2, column=1, value="Date")
                cell.font = FONT_HEADER
                cell.fill = PatternFill(start_color=COLOR_SUBHEADER_BG, end_color=COLOR_SUBHEADER_BG, fill_type="solid")
                cell.alignment = ALIGN_CENTER
                cell2 = ws.cell(row=2, column=2, value="Day of Week")
                cell2.font = FONT_HEADER
                cell2.fill = PatternFill(start_color=COLOR_SUBHEADER_BG, end_color=COLOR_SUBHEADER_BG, fill_type="solid")
                cell2.alignment = ALIGN_CENTER
                continue
            cell = ws.cell(row=r, column=c1)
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
                    cell.fill = PatternFill(
                        start_color=COLOR_HEADER_BG if r == 2 else COLOR_SUBHEADER_BG,
                        end_color=COLOR_HEADER_BG if r == 2 else COLOR_SUBHEADER_BG,
                        fill_type="solid",
                    )

        # 第 4 行：具体列名（A/B 两列已被 A2:A4 / B2:B4 纵向合并，跳过）
        for col, txt in col_headers.items():
            if col in (1, 2):
                continue
            cell = ws.cell(row=4, column=col, value=txt)
            cell.font = FONT_HEADER
            cell.fill = PatternFill(start_color=COLOR_SUBHEADER_BG, end_color=COLOR_SUBHEADER_BG, fill_type="solid")
            cell.alignment = ALIGN_CENTER
            cell.border = THIN_BORDER
        ws.row_dimensions[2].height = 22
        ws.row_dimensions[3].height = 22
        ws.row_dimensions[4].height = 48

        # ---------- 数据行 ----------
        def rate(a: int, b: int) -> float:
            """比率保留 4 位（Excel 按 0.00% 显示即 % 前 2 位），分母为 0 记 0"""
            return round(a / b, 4) if b else 0.0

        def write_row(row_idx: int, label: str, day_label: Optional[str], v: List[int], is_total: bool = False):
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
                    cell.fill = PatternFill(start_color=COLOR_TOTAL_BG, end_color=COLOR_TOTAL_BG, fill_type="solid")
            ws.row_dimensions[row_idx].height = 21

        # 周一到周日（固定 7 行，无业务的休息日显示 0）
        for i, day in enumerate(days):
            write_row(
                5 + i,
                f"{day.day}-{day.strftime('%b')}",
                day.strftime("%a"),
                daily[i],
            )

        # Total 行
        total_row = 5 + len(days)
        ws.merge_cells(start_row=total_row, start_column=1, end_row=total_row, end_column=2)
        write_row(total_row, "Total", None, total, is_total=True)

        # ---------- 列宽 / 冻结 ----------
        ws.column_dimensions["A"].width = 10
        ws.column_dimensions["B"].width = 12
        for col in range(3, ncol + 1):
            ws.column_dimensions[get_column_letter(col)].width = 13
        ws.freeze_panes = "C5"

        # ---------- 口径说明 ----------
        owner_desc = f"货主 {owner_id} {owner_name}".strip() if owner_id else "货主（无数据）"
        notes = [
            f"注1　数据范围 = 上周一 ~ 上周日（{week_start:%Y-%m-%d} ~ {week_end:%Y-%m-%d}），{owner_desc}。"
            f"本页只统计该货主；其他货主见同名前缀的其他页。周日无收发货记录属正常（休息日），故整行显示 0。",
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
        note_start = total_row + 2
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
        self.add_delivery_variance_sheet(data_map.get("delivery_variance"))
        self.add_fill_rate_sheet(data_map.get("fill_rate"))
        self.add_fill_rate_analysis_sheet(data_map.get("fill_rate_analysis"))
        # 周报页只在 data_map 里真有 weekly_ops 时才建：
        #   weekly.include_in_daily = false 时 main.py / gui_app.py 会跳过这条 SQL，
        #   data_map 里没有该键，日报工作簿就不再出现「每周作业监控」页。
        include_weekly = "weekly_ops" in data_map
        if include_weekly:
            self.add_weekly_ops_sheets(data_map.get("weekly_ops"))

        self.add_guide_sheet(include_weekly=include_weekly)
        self.add_overview_sheet(data_map.get("overview"))

        # 说明页、总览页固定排在最前
        front = ["使用说明 Guide", "汇总总览 Overview"]
        ordered = front + [s.title for s in self.wb.worksheets if s.title not in front]
        self.wb._sheets = [self.wb[name] for name in ordered]

        # 文件名
        date_str = (report_date or datetime.now()).strftime("%Y%m%d")
        filename = self.config.get("filename_template", "Warehouse_Operations_Daily_{date}.xlsx").format(date=date_str)

        return self.save(filename)

    # ============================================================
    # 周报（独立工作簿，按货主一页）
    # ============================================================
    def generate_weekly_report(
        self,
        sheet_data_map: Optional[Dict] = None,
        report_date=None,
        filename_template: Optional[str] = None,
    ) -> str:
        """
        生成**独立**的周报 Excel（工作簿里只有「每周作业监控」，按货主各一页）。

        与日报完全解耦：不建说明页 / 总览页 / 明细页，也不需要日报的任何数据，
        只吃 weekly_ops 这一份查询结果。

        Args:
            sheet_data_map: {"weekly_ops": {"receiving_daily": [...], ...}}
            report_date: 报表基准日，周区间由它推算（上周一 ~ 上周日）
            filename_template: 文件名模板，含 {date} 占位符（基准日 YYYYMMDD）

        Returns:
            生成的 Excel 文件路径
        """
        self.create_workbook()
        data_map = sheet_data_map or {}
        self.report_date = report_date or datetime.now()

        self.add_weekly_ops_sheets(data_map.get("weekly_ops"))
        self.wb.active = 0

        date_str = (report_date or datetime.now()).strftime("%Y%m%d")
        template = filename_template or "Warehouse_Operations_Weekly_{date}.xlsx"
        return self.save(template.format(date=date_str))

