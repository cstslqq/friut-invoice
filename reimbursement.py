# reimbursement.py
# -*- coding: utf-8 -*-
"""
报销单导出模块 v1.3.1
支持模板：
- standard        标准财务报销单（打印/签字）
- modern          现代明细台账式
- summary_detail  汇总 + 明细双 Sheet 归档
"""

from __future__ import annotations

import re
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from typing import Any, Dict, List, Optional, Sequence, Tuple

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import range_boundaries
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.worksheet.worksheet import Worksheet


CATEGORIES = ["差旅", "交通", "餐饮", "办公", "其他"]
REVIEW_STATUSES = ["未复核", "已复核", "存疑"]

TEMPLATES = [
    (
        "standard",
        "标准财务报销单（推荐打印）",
        "含部门/事由、类别小计、合计与大写金额、审批签字栏，适配 A4 打印",
    ),
    (
        "modern",
        "现代明细台账式",
        "类似原界面，支持自动筛选、冻结窗格，适合电子归档",
    ),
    (
        "summary_detail",
        "汇总 + 明细双表",
        "Sheet1 类别与复核状态汇总；Sheet2 全字段发票明细，适合财务审计追溯",
    ),
]

# ==================== 样式常量 ====================
FONT_NAME = "微软雅黑"

THIN_SIDE = Side(style="thin", color="404040")
BORDER_ALL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

HEADER_FILL = PatternFill("solid", fgColor="4F81BD")
HEADER_FONT = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")

TITLE_FONT = Font(name=FONT_NAME, size=16, bold=True, color="1F2937")
SUBTITLE_FONT = Font(name=FONT_NAME, size=10, color="374151")
BASE_FONT = Font(name=FONT_NAME, size=10, color="1F2937")
BOLD_FONT = Font(name=FONT_NAME, size=10, bold=True, color="1F2937")
TOTAL_FONT = Font(name=FONT_NAME, size=11, bold=True, color="1F2937")

GREEN_FONT = Font(name=FONT_NAME, size=10, bold=True, color="059669")
ORANGE_FONT = Font(name=FONT_NAME, size=10, bold=True, color="B45309")
RED_FONT = Font(name=FONT_NAME, size=10, bold=True, color="C00000")

FILL_GREEN = PatternFill("solid", fgColor="E2EFDA")
FILL_YELLOW = PatternFill("solid", fgColor="FEF3C7")
FILL_LIGHT_BLUE = PatternFill("solid", fgColor="D9E2F3")
FILL_LIGHT_GREY = PatternFill("solid", fgColor="F2F2F2")


# ==================== 基础工具 ====================
def _clean_text(v: Any) -> str:
    if v is None:
        return ""
    s = str(v)
    s = ILLEGAL_CHARACTERS_RE.sub("", s)
    s = s.replace("\r\n", "\n").replace("\r", "\n")
    return s.strip()


def _safe_excel_text(v: Any) -> str:
    s = _clean_text(v)
    # 防止 openpyxl 将以 = 开头的文本当成公式
    if s.startswith("="):
        return "'" + s
    return s


def _parse_decimal(v: Any) -> Decimal:
    if isinstance(v, Decimal):
        d = v
    elif isinstance(v, (int, float)):
        try:
            d = Decimal(str(v))
        except InvalidOperation:
            return Decimal("0.00")
    else:
        s = _clean_text(v).replace(",", "").replace("¥", "").replace("￥", "").strip()
        if not s:
            return Decimal("0.00")
        m = re.search(r"-?\d+(?:\.\d+)?", s)
        if not m:
            return Decimal("0.00")
        try:
            d = Decimal(m.group(0))
        except InvalidOperation:
            return Decimal("0.00")

    if not d.is_finite():
        return Decimal("0.00")
    return d.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


_DATE_RE = re.compile(r"(\d{4})\s*[-/.年]\s*(\d{1,2})\s*[-/.月]\s*(\d{1,2})\s*日?")
_COMPACT_DATE_RE = re.compile(r"^\s*(\d{4})(\d{2})(\d{2})\s*$")


def _parse_date(v: Any) -> Optional[date]:
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    s = _clean_text(v)
    if not s:
        return None
    for regex in (_DATE_RE, _COMPACT_DATE_RE):
        m = regex.search(s)
        if m:
            try:
                y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
                if 1900 <= y <= 2200 and 1 <= mo <= 12 and 1 <= d <= 31:
                    return date(y, mo, d)
            except ValueError:
                pass
    return None


def _date_display(v: Any) -> str:
    d = _parse_date(v)
    if d:
        return d.strftime("%Y-%m-%d")
    return _clean_text(v)


def _strip_invoice_marker(v: Any) -> str:
    s = _clean_text(v)
    s = s.replace("[⚠️长度异常]", "").replace("[⚠长度异常]", "").strip()
    return s


def _has_invoice_anomaly(v: Any) -> bool:
    raw = _clean_text(v)
    if not raw:
        return False
    if "长度异常" in raw or "⚠" in raw:
        return True
    no = _strip_invoice_marker(raw)
    if not no or no in ("—", "-", "识别失败"):
        return False
    if not re.fullmatch(r"[0-9A-Za-z]+", no):
        return True
    # 常见：8/10/12/20 位
    return len(no) not in (8, 10, 12, 20)


# ==================== 费用归类 ====================
def classify_expense(detail: str, other: str = "", category: str = "") -> str:
    """根据明细/备注自动归类；已提供合法类别则保留（允许手动修改）"""
    if category in CATEGORIES:
        return category

    s = f"{detail or ''} {other or ''}".lower()

    rules = [
        (
            "差旅",
            [
                "差旅", "住宿", "酒店", "宾馆", "民宿", "机票", "航空", "民航",
                "行程单", "火车", "铁路", "车次", "高铁", "旅客运输", "客运",
            ],
        ),
        (
            "餐饮",
            [
                "餐饮", "餐费", "食品", "伙食", "茶叶", "咖啡",
                "酒水", "茶饮", "外卖", "餐饮服务",
            ],
        ),
        (
            "交通",
            [
                "运输服务", "交通", "打车", "出租", "网约", "通行", "停车",
                "加油", "燃油", "汽油", "高速", "地铁", "公交",
            ],
        ),
        (
            "办公",
            [
                "办公", "文具", "打印", "复印", "耗材", "墨盒", "硒鼓", "办公用品",
            ],
        ),
    ]

    # 注意：差旅优先，保证 *运输服务*国内航空旅客运输服务 归入差旅
    for cat, kws in rules:
        for kw in kws:
            if kw in s:
                return cat
    return "其他"


# ==================== 人民币大写 ====================
def _convert_four(num: int) -> str:
    digits = "零壹贰叁肆伍陆柒捌玖"
    units = ["", "拾", "佰", "仟"]
    parts: List[str] = []
    zero_flag = False

    for pos in (3, 2, 1, 0):
        d = (num // (10 ** pos)) % 10
        if d == 0:
            if parts:
                zero_flag = True
        else:
            if zero_flag:
                parts.append("零")
                zero_flag = False
            parts.append(digits[d] + units[pos])
    return "".join(parts)


def _convert_integer(num: int) -> str:
    if num == 0:
        return "零"

    big_units = ["", "万", "亿", "兆"]
    groups: List[int] = []
    n = num
    while n > 0:
        groups.append(n % 10000)
        n //= 10000

    parts: List[str] = []
    for i in range(len(groups) - 1, -1, -1):
        g = groups[i]
        if g == 0:
            if parts and not parts[-1].endswith("零"):
                if any(groups[j] != 0 for j in range(i - 1, -1, -1)):
                    parts.append("零")
            continue

        if parts and g < 1000 and not parts[-1].endswith("零"):
            parts.append("零")

        unit = big_units[i] if i < len(big_units) else ""
        parts.append(_convert_four(g) + unit)

    res = "".join(parts)
    res = re.sub(r"零+", "零", res).strip("零")
    return res or "零"


def to_chinese_capital(amount: Any) -> str:
    """人民币金额转大写，使用 Decimal，四舍五入到分"""
    d = _parse_decimal(amount)
    if d == 0:
        return "零元整"

    negative = d < 0
    d = abs(d)

    integer_part = int(d)
    cents = int((d - Decimal(integer_part)) * 100)
    jiao, fen = divmod(cents, 10)

    digits = "零壹贰叁肆伍陆柒捌玖"
    int_cn = _convert_integer(integer_part)
    result = int_cn + "元"

    if jiao == 0 and fen == 0:
        result += "整"
    else:
        if jiao > 0:
            result += digits[jiao] + "角"
        elif integer_part > 0 and fen > 0:
            result += "零"

        if jiao == 0 and fen > 0 and integer_part == 0:
            result += "零"

        if fen > 0:
            result += digits[fen] + "分"
        elif jiao > 0:
            result += "整"

    if negative:
        result = "负" + result
    return result


# ==================== 数据规范化 ====================
def normalize_reimbursement_rows(raw_rows: Sequence[Any]) -> List[Dict[str, Any]]:
    """
    兼容多种输入：
    - dict: invoice_no / invoice_date / amount / detail / category / review_status ...
    - list/tuple: [文件名, 发票号, 日期, 金额, 税号, 明细, 其他, 复核状态]
    - BatchRow NamedTuple（含 .data / .review_status / .is_low_conf）
    """
    normalized: List[Dict[str, Any]] = []

    for item in raw_rows:
        d: Dict[str, Any] = {}

        if isinstance(item, dict):
            d = item
        elif isinstance(item, (list, tuple)):
            vals = list(item)
            d = {
                "filename": vals[0] if len(vals) > 0 else "",
                "invoice_no": vals[1] if len(vals) > 1 else "",
                "invoice_date": vals[2] if len(vals) > 2 else "",
                "amount": vals[3] if len(vals) > 3 else "",
                "tax_no": vals[4] if len(vals) > 4 else "",
                "detail": vals[5] if len(vals) > 5 else "",
                "other": vals[6] if len(vals) > 6 else "",
                "review_status": vals[7] if len(vals) > 7 else "未复核",
            }
        else:
            data = getattr(item, "data", None)
            if data is None:
                continue
            d = {
                "filename": data[0] if len(data) > 0 else "",
                "invoice_no": data[1] if len(data) > 1 else "",
                "invoice_date": data[2] if len(data) > 2 else "",
                "amount": data[3] if len(data) > 3 else "",
                "tax_no": data[4] if len(data) > 4 else "",
                "detail": data[5] if len(data) > 5 else "",
                "other": data[6] if len(data) > 6 else "",
                "review_status": getattr(
                    item,
                    "review_status",
                    data[7] if len(data) > 7 else "未复核",
                ),
                "is_low_conf": getattr(item, "is_low_conf", False),
            }

        def pick(*keys, default=""):
            for k in keys:
                if k in d and d[k] is not None:
                    return d[k]
            return default

        raw_inv = pick("invoice_no", "发票号码/单号", "发票号码", "number")
        inv_no = _strip_invoice_marker(raw_inv)
        inv_anomaly = bool(pick("invoice_anomaly", default=False)) or _has_invoice_anomaly(raw_inv)

        raw_date = pick("invoice_date", "开票日期", "date")
        date_obj = _parse_date(raw_date)
        date_text = _date_display(raw_date)

        raw_amount = pick("amount", "金额", "amount_str")
        amount = _parse_decimal(raw_amount)

        raw_detail = pick("detail", "明细/备注", "details", "摘要")
        raw_other = pick("other", "其他字段", "备注")
        raw_tax = pick("tax_no", "税号")
        raw_file = pick("filename", "文件名")
        raw_status = pick("review_status", "复核状态", "status", default="未复核")
        raw_category = pick("category", "费用类别", "类别")

        review_status = raw_status if raw_status in REVIEW_STATUSES else "未复核"

        detail_text = _clean_text(raw_detail)
        other_text = _clean_text(raw_other)

        if raw_category in CATEGORIES:
            category = raw_category
        else:
            category = classify_expense(detail_text, other_text)

        notes: List[str] = []
        if other_text:
            notes.append(other_text)
        if inv_anomaly:
            notes.append("发票号长度异常")
        if bool(pick("is_low_conf", default=False)):
            notes.append("低置信度")

        normalized.append(
            {
                "invoice_no": inv_no or "—",
                "invoice_date": raw_date,
                "date_obj": date_obj,
                "date_text": date_text,
                "amount": amount,
                "amount_raw": raw_amount,
                "category": category,
                "detail": detail_text,
                "tax_no": _clean_text(raw_tax),
                "filename": _clean_text(raw_file),
                "other": other_text,
                "review_status": review_status,
                "invoice_anomaly": inv_anomaly,
                "is_low_conf": bool(pick("is_low_conf", default=False)),
                "notes": "；".join(notes),
            }
        )

    return normalized


# ==================== Excel 工具 ====================
def _cell_align(horizontal="center", vertical="center", wrap_text=True) -> Alignment:
    return Alignment(horizontal=horizontal, vertical=vertical, wrap_text=wrap_text)


def _style_range(
    ws: Worksheet,
    min_row: int,
    max_row: int,
    min_col: int,
    max_col: int,
    font: Optional[Font] = None,
    fill: Optional[PatternFill] = None,
    alignment: Optional[Alignment] = None,
    border: Optional[Border] = None,
) -> None:
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            cell = ws.cell(row=r, column=c)
            if font is not None:
                cell.font = font
            if fill is not None:
                cell.fill = fill
            if alignment is not None:
                cell.alignment = alignment
            if border is not None:
                cell.border = border


def _write_merged(
    ws: Worksheet,
    range_str: str,
    value: Any,
    font: Optional[Font] = BASE_FONT,
    fill: Optional[PatternFill] = None,
    alignment: Optional[Alignment] = None,
    border: Optional[Border] = None,
) -> None:
    min_col, min_row, max_col, max_row = range_boundaries(range_str)

    # 先设置样式，再合并，兼容性更好
    _style_range(
        ws,
        min_row,
        max_row,
        min_col,
        max_col,
        font=font,
        fill=fill,
        alignment=alignment or _cell_align(),
        border=border,
    )

    ws.merge_cells(range_str)
    cell = ws.cell(row=min_row, column=min_col)

    if isinstance(value, str):
        value = _safe_excel_text(value)
    elif isinstance(value, Decimal):
        value = float(value)

    cell.value = value
    if font is not None:
        cell.font = font
    if fill is not None:
        cell.fill = fill
    if alignment is not None:
        cell.alignment = alignment
    if border is not None:
        cell.border = border


def _set_cell(
    ws: Worksheet,
    row: int,
    col: int,
    value: Any,
    font: Font = BASE_FONT,
    fill: Optional[PatternFill] = None,
    alignment: Optional[Alignment] = None,
    border: Optional[Border] = BORDER_ALL,
    number_format: Optional[str] = None,
    as_text: bool = False,
):
    cell = ws.cell(row=row, column=col)

    if as_text:
        cell.value = _safe_excel_text(value)
        cell.number_format = "@"
    elif isinstance(value, date):
        cell.value = value
        if number_format:
            cell.number_format = number_format
    elif isinstance(value, Decimal):
        cell.value = float(value)
        if number_format:
            cell.number_format = number_format
    elif isinstance(value, str):
        cell.value = _safe_excel_text(value)
        if number_format:
            cell.number_format = number_format
    else:
        cell.value = value
        if number_format:
            cell.number_format = number_format

    cell.font = font
    if fill is not None:
        cell.fill = fill
    cell.alignment = alignment or _cell_align()
    if border is not None:
        cell.border = border
    return cell


def _setup_sheet(ws: Worksheet, landscape: bool = False) -> None:
    ws.sheet_view.showGridLines = False
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape" if landscape else "portrait"

    if ws.sheet_properties.pageSetUpPr is None:
        ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    else:
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_options.horizontalCentered = True

    ws.page_margins.left = 0.4
    ws.page_margins.right = 0.4
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5
    ws.page_margins.header = 0.2
    ws.page_margins.footer = 0.2


def _style_review_cell(cell, status: str) -> None:
    cell.alignment = _cell_align("center", "center", True)
    if status == "已复核":
        cell.font = GREEN_FONT
        cell.fill = FILL_GREEN
    elif status == "存疑":
        cell.font = ORANGE_FONT
        cell.fill = FILL_YELLOW
    else:
        cell.font = BASE_FONT


def _category_summary_text(summary: Dict[str, Any]) -> str:
    parts: List[str] = []
    for cat in CATEGORIES:
        c = summary["categories"][cat]
        if c["count"] > 0:
            parts.append(f"{cat} {c['count']}张 ¥{c['amount']:,.2f}")
    if not parts:
        return "费用类别小计：无"
    return "费用类别小计：" + " ｜ ".join(parts)


def _calc_row_height(text: str, chars_per_line: int = 18, min_h: int = 26, max_h: int = 72) -> int:
    s = str(text or "")
    if not s:
        return min_h
    lines = 0
    for seg in s.split("\n"):
        lines += max(1, (len(seg) + chars_per_line - 1) // chars_per_line)
    return max(min_h, min(max_h, lines * 15 + 8))


# ==================== 模板 1：标准财务报销单 ====================
def _build_template_standard(
    wb: Workbook,
    rows: List[Dict[str, Any]],
    meta: Dict[str, Any],
    summary: Dict[str, Any],
) -> None:
    ws = wb.active
    ws.title = "费用报销单"
    _setup_sheet(ws, landscape=True)

    widths = [6, 13, 23, 10, 34, 14, 10, 16]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    _write_merged(
        ws, "A1:H1", meta["title"],
        font=TITLE_FONT, alignment=_cell_align("center", "center", False)
    )
    ws.row_dimensions[1].height = 34

    _write_merged(
        ws, "A2:B2", f"报销部门：{meta['department'] or '________________'}",
        font=SUBTITLE_FONT, alignment=_cell_align("left", "center", False)
    )
    _write_merged(
        ws, "C2:D2", f"报销人：{meta['operator'] or '________________'}",
        font=SUBTITLE_FONT, alignment=_cell_align("left", "center", False)
    )
    _write_merged(
        ws, "E2:F2", f"制单日期：{meta['date']}",
        font=SUBTITLE_FONT, alignment=_cell_align("left", "center", False)
    )
    _write_merged(
        ws, "G2:H2", f"附件：{len(rows)} 张",
        font=SUBTITLE_FONT, alignment=_cell_align("left", "center", False)
    )

    _write_merged(
        ws, "A3:H3", f"报销事由：{meta['reason'] or meta['title']}",
        font=SUBTITLE_FONT, alignment=_cell_align("left", "center", False)
    )
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 22

    headers = ["序号", "开票日期", "发票号码/单号", "费用类别", "摘要/明细", "金额(元)", "复核状态", "备注"]
    for c, h in enumerate(headers, 1):
        _set_cell(ws, 4, c, h, font=HEADER_FONT, fill=HEADER_FILL, alignment=_cell_align(), border=BORDER_ALL)
    ws.row_dimensions[4].height = 28

    row_idx = 5
    for i, r in enumerate(rows, 1):
        _set_cell(ws, row_idx, 1, i, border=BORDER_ALL)

        date_cell = ws.cell(row=row_idx, column=2)
        if r["date_obj"]:
            date_cell.value = r["date_obj"]
            date_cell.number_format = "yyyy-mm-dd"
        else:
            date_cell.value = _safe_excel_text(r["date_text"] or "")
            date_cell.number_format = "@"
        date_cell.font = BASE_FONT
        date_cell.alignment = _cell_align()
        date_cell.border = BORDER_ALL

        inv_cell = ws.cell(row=row_idx, column=3)
        inv_cell.value = _safe_excel_text(r["invoice_no"])
        inv_cell.number_format = "@"
        inv_cell.alignment = _cell_align("center", "center", True)
        inv_cell.border = BORDER_ALL
        inv_cell.font = RED_FONT if r["invoice_anomaly"] else BASE_FONT

        _set_cell(ws, row_idx, 4, r["category"], border=BORDER_ALL)

        detail_cell = _set_cell(
            ws, row_idx, 5, r["detail"] or "—",
            alignment=_cell_align("left", "center", True),
            border=BORDER_ALL,
        )
        if r["is_low_conf"]:
            detail_cell.font = ORANGE_FONT

        _set_cell(
            ws, row_idx, 6, r["amount"],
            font=BASE_FONT,
            alignment=_cell_align("right", "center", False),
            border=BORDER_ALL,
            number_format="#,##0.00",
        )

        rev_cell = _set_cell(ws, row_idx, 7, r["review_status"], border=BORDER_ALL)
        _style_review_cell(rev_cell, r["review_status"])

        _set_cell(
            ws, row_idx, 8, r["notes"] or "",
            alignment=_cell_align("left", "center", True),
            border=BORDER_ALL,
        )

        h = max(
            _calc_row_height(r["detail"], 18, 28, 72),
            _calc_row_height(r["notes"], 8, 28, 72),
        )
        ws.row_dimensions[row_idx].height = h
        row_idx += 1

    data_end = row_idx - 1

    # 类别小计
    _write_merged(
        ws, f"A{row_idx}:H{row_idx}",
        _category_summary_text(summary),
        font=BASE_FONT,
        fill=FILL_LIGHT_GREY,
        alignment=_cell_align("left", "center", True),
        border=BORDER_ALL,
    )
    ws.row_dimensions[row_idx].height = 22
    row_idx += 1

    # 合计
    total = summary["total_decimal"]
    _write_merged(
        ws, f"A{row_idx}:E{row_idx}", "合计（小写）",
        font=BOLD_FONT, alignment=_cell_align("right", "center", False), border=BORDER_ALL,
    )
    _set_cell(
        ws, row_idx, 6, total,
        font=TOTAL_FONT,
        alignment=_cell_align("right", "center", False),
        border=BORDER_ALL,
        number_format="#,##0.00",
        fill=FILL_LIGHT_BLUE,
    )
    _write_merged(
        ws, f"G{row_idx}:H{row_idx}", f"共 {len(rows)} 张",
        font=BASE_FONT, alignment=_cell_align("left", "center", False), border=BORDER_ALL,
    )
    ws.row_dimensions[row_idx].height = 24
    row_idx += 1

    # 大写
    _write_merged(
        ws, f"A{row_idx}:E{row_idx}", "合计（大写）",
        font=BOLD_FONT, alignment=_cell_align("right", "center", False), border=BORDER_ALL,
    )
    _write_merged(
        ws, f"F{row_idx}:H{row_idx}", summary["capital"],
        font=BOLD_FONT, alignment=_cell_align("left", "center", False), border=BORDER_ALL,
    )
    ws.row_dimensions[row_idx].height = 24
    row_idx += 1

    # 审批栏
    sig_row = row_idx
    _write_merged(
        ws, f"A{sig_row}:B{sig_row}", "报销人：",
        font=BASE_FONT, alignment=_cell_align("left", "center", False), border=BORDER_ALL,
    )
    _write_merged(
        ws, f"C{sig_row}:D{sig_row}", "部门负责人：",
        font=BASE_FONT, alignment=_cell_align("left", "center", False), border=BORDER_ALL,
    )
    _write_merged(
        ws, f"E{sig_row}:F{sig_row}", "财务审核：",
        font=BASE_FONT, alignment=_cell_align("left", "center", False), border=BORDER_ALL,
    )
    _write_merged(
        ws, f"G{sig_row}:H{sig_row}", "出纳/领款人：",
        font=BASE_FONT, alignment=_cell_align("left", "center", False), border=BORDER_ALL,
    )
    ws.row_dimensions[sig_row].height = 38

    ws.print_title_rows = "1:4"
    ws.print_area = f"A1:H{sig_row}"
    ws.freeze_panes = "A5"


# ==================== 模板 2：现代明细台账式 ====================
def _build_template_modern(
    wb: Workbook,
    rows: List[Dict[str, Any]],
    meta: Dict[str, Any],
    summary: Dict[str, Any],
) -> None:
    ws = wb.active
    ws.title = "报销单"
    _setup_sheet(ws, landscape=True)

    widths = [6, 24, 13, 10, 14, 22, 36, 10]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    _write_merged(
        ws, "A1:H1", meta["title"],
        font=TITLE_FONT, alignment=_cell_align("center", "center", False)
    )
    ws.row_dimensions[1].height = 34

    _write_merged(
        ws, "A2:C2", f"制单日期：{meta['date']}",
        font=SUBTITLE_FONT, alignment=_cell_align("left", "center", False)
    )
    _write_merged(
        ws, "D2:E2", f"制单人：{meta['operator'] or '—'}",
        font=SUBTITLE_FONT, alignment=_cell_align("left", "center", False)
    )
    _write_merged(
        ws, "F2:H2", f"部门：{meta['department'] or '—'}    共 {len(rows)} 张",
        font=SUBTITLE_FONT, alignment=_cell_align("left", "center", False)
    )
    _write_merged(
        ws, "A3:H3", _category_summary_text(summary),
        font=BASE_FONT, fill=FILL_LIGHT_GREY,
        alignment=_cell_align("left", "center", True)
    )
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 22

    headers = ["序号", "发票号码/单号", "开票日期", "费用类别", "金额", "税号", "明细/备注", "复核状态"]
    for c, h in enumerate(headers, 1):
        _set_cell(ws, 4, c, h, font=HEADER_FONT, fill=HEADER_FILL, alignment=_cell_align(), border=BORDER_ALL)
    ws.row_dimensions[4].height = 28

    row_idx = 5
    for i, r in enumerate(rows, 1):
        _set_cell(ws, row_idx, 1, i, border=BORDER_ALL)

        inv_cell = ws.cell(row=row_idx, column=2)
        inv_cell.value = _safe_excel_text(r["invoice_no"])
        inv_cell.number_format = "@"
        inv_cell.alignment = _cell_align("center", "center", True)
        inv_cell.border = BORDER_ALL
        inv_cell.font = RED_FONT if r["invoice_anomaly"] else BASE_FONT

        date_cell = ws.cell(row=row_idx, column=3)
        if r["date_obj"]:
            date_cell.value = r["date_obj"]
            date_cell.number_format = "yyyy-mm-dd"
        else:
            date_cell.value = _safe_excel_text(r["date_text"] or "")
            date_cell.number_format = "@"
        date_cell.font = BASE_FONT
        date_cell.alignment = _cell_align()
        date_cell.border = BORDER_ALL

        _set_cell(ws, row_idx, 4, r["category"], border=BORDER_ALL)
        _set_cell(
            ws, row_idx, 5, r["amount"],
            alignment=_cell_align("right", "center", False),
            border=BORDER_ALL,
            number_format="#,##0.00",
        )

        tax_cell = ws.cell(row=row_idx, column=6)
        tax_cell.value = _safe_excel_text(r["tax_no"])
        tax_cell.number_format = "@"
        tax_cell.font = BASE_FONT
        tax_cell.alignment = _cell_align("center", "center", True)
        tax_cell.border = BORDER_ALL

        detail_cell = _set_cell(
            ws, row_idx, 7, r["detail"] or "—",
            alignment=_cell_align("left", "center", True),
            border=BORDER_ALL,
        )
        if r["is_low_conf"]:
            detail_cell.font = ORANGE_FONT

        rev_cell = _set_cell(ws, row_idx, 8, r["review_status"], border=BORDER_ALL)
        _style_review_cell(rev_cell, r["review_status"])

        ws.row_dimensions[row_idx].height = _calc_row_height(r["detail"], 18, 28, 72)
        row_idx += 1

    data_end = row_idx - 1

    # 自动筛选只覆盖表头+数据
    ws.auto_filter.ref = f"A4:H{data_end}"
    ws.freeze_panes = "A5"

    # 合计
    total = summary["total_decimal"]
    _write_merged(
        ws, f"A{row_idx}:D{row_idx}", "合计",
        font=BOLD_FONT, alignment=_cell_align("right", "center", False), border=BORDER_ALL,
    )
    _set_cell(
        ws, row_idx, 5, total,
        font=TOTAL_FONT,
        alignment=_cell_align("right", "center", False),
        border=BORDER_ALL,
        number_format="#,##0.00",
        fill=FILL_LIGHT_BLUE,
    )
    _write_merged(
        ws, f"F{row_idx}:H{row_idx}", f"共 {len(rows)} 张",
        font=BASE_FONT, alignment=_cell_align("left", "center", False), border=BORDER_ALL,
    )
    ws.row_dimensions[row_idx].height = 24
    row_idx += 1

    # 大写
    _write_merged(
        ws, f"A{row_idx}:D{row_idx}", "合计（大写）",
        font=BOLD_FONT, alignment=_cell_align("right", "center", False), border=BORDER_ALL,
    )
    _write_merged(
        ws, f"E{row_idx}:H{row_idx}", summary["capital"],
        font=BOLD_FONT, alignment=_cell_align("left", "center", False), border=BORDER_ALL,
    )
    ws.row_dimensions[row_idx].height = 24
    row_idx += 1

    # 审批栏
    sig_row = row_idx
    _write_merged(
        ws, f"A{sig_row}:B{sig_row}", "报销人：",
        font=BASE_FONT, alignment=_cell_align("left", "center", False), border=BORDER_ALL,
    )
    _write_merged(
        ws, f"C{sig_row}:D{sig_row}", "部门负责人：",
        font=BASE_FONT, alignment=_cell_align("left", "center", False), border=BORDER_ALL,
    )
    _write_merged(
        ws, f"E{sig_row}:F{sig_row}", "财务审核：",
        font=BASE_FONT, alignment=_cell_align("left", "center", False), border=BORDER_ALL,
    )
    _write_merged(
        ws, f"G{sig_row}:H{sig_row}", "出纳：",
        font=BASE_FONT, alignment=_cell_align("left", "center", False), border=BORDER_ALL,
    )
    ws.row_dimensions[sig_row].height = 38

    ws.print_title_rows = "1:4"
    ws.print_area = f"A1:H{sig_row}"


# ==================== 模板 3：汇总 + 明细双表 ====================
def _build_template_summary_detail(
    wb: Workbook,
    rows: List[Dict[str, Any]],
    meta: Dict[str, Any],
    summary: Dict[str, Any],
) -> None:
    # ---------- Sheet1：报销汇总单 ----------
    ws = wb.active
    ws.title = "报销汇总单"
    _setup_sheet(ws, landscape=False)

    widths = [16, 12, 18, 12, 18, 18]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    _write_merged(
        ws, "A1:F1", meta["title"],
        font=TITLE_FONT, alignment=_cell_align("center", "center", False)
    )
    ws.row_dimensions[1].height = 34

    _write_merged(
        ws, "A2:B2", f"报销部门：{meta['department'] or '________'}",
        font=SUBTITLE_FONT, alignment=_cell_align("left", "center", False)
    )
    _write_merged(
        ws, "C2:D2", f"制单人：{meta['operator'] or '________'}",
        font=SUBTITLE_FONT, alignment=_cell_align("left", "center", False)
    )
    _write_merged(
        ws, "E2:F2", f"制单日期：{meta['date']}",
        font=SUBTITLE_FONT, alignment=_cell_align("left", "center", False)
    )
    _write_merged(
        ws, "A3:F3", f"报销事由：{meta['reason'] or meta['title']}",
        font=SUBTITLE_FONT, alignment=_cell_align("left", "center", False)
    )
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 22

    # 一、按费用类别汇总
    row_idx = 4
    _write_merged(
        ws, f"A{row_idx}:F{row_idx}", "一、按费用类别汇总",
        font=BOLD_FONT, fill=FILL_LIGHT_BLUE,
        alignment=_cell_align("left", "center", False), border=BORDER_ALL,
    )
    ws.row_dimensions[row_idx].height = 24
    row_idx += 1

    cat_headers = ["费用类别", "票据张数", "金额小计(元)", "占比", "已复核金额(元)", "说明"]
    for c, h in enumerate(cat_headers, 1):
        _set_cell(ws, row_idx, c, h, font=HEADER_FONT, fill=HEADER_FILL, alignment=_cell_align(), border=BORDER_ALL)
    ws.row_dimensions[row_idx].height = 26
    row_idx += 1

    total = summary["total_decimal"]
    reviewed_total = summary["statuses"]["已复核"]["amount"]

    for cat in CATEGORIES:
        count = summary["categories"][cat]["count"]
        amt = summary["categories"][cat]["amount"]
        reviewed_cat = sum(
            (r["amount"] for r in rows if r["category"] == cat and r["review_status"] == "已复核"),
            Decimal("0.00"),
        )
        pct = (amt / total) if total != 0 else Decimal("0.00")

        _set_cell(ws, row_idx, 1, cat, border=BORDER_ALL)
        _set_cell(ws, row_idx, 2, count, border=BORDER_ALL)
        _set_cell(
            ws, row_idx, 3, amt,
            alignment=_cell_align("right", "center", False),
            border=BORDER_ALL,
            number_format="#,##0.00",
        )
        _set_cell(
            ws, row_idx, 4, float(pct),
            alignment=_cell_align("center", "center", False),
            border=BORDER_ALL,
            number_format="0.00%",
        )
        _set_cell(
            ws, row_idx, 5, reviewed_cat,
            alignment=_cell_align("right", "center", False),
            border=BORDER_ALL,
            number_format="#,##0.00",
        )
        _set_cell(ws, row_idx, 6, "自动归类，可手动调整" if count else "—", border=BORDER_ALL)
        row_idx += 1

    # 类别合计
    _set_cell(ws, row_idx, 1, "合计", font=BOLD_FONT, fill=FILL_LIGHT_GREY, border=BORDER_ALL)
    _set_cell(ws, row_idx, 2, len(rows), font=BOLD_FONT, fill=FILL_LIGHT_GREY, border=BORDER_ALL)
    _set_cell(
        ws, row_idx, 3, total,
        font=TOTAL_FONT, fill=FILL_LIGHT_BLUE,
        alignment=_cell_align("right", "center", False),
        border=BORDER_ALL, number_format="#,##0.00",
    )
    _set_cell(
        ws, row_idx, 4, 1.0 if total != 0 else 0.0,
        font=BOLD_FONT, fill=FILL_LIGHT_GREY,
        alignment=_cell_align("center", "center", False),
        border=BORDER_ALL, number_format="0.00%",
    )
    _set_cell(
        ws, row_idx, 5, reviewed_total,
        font=BOLD_FONT, fill=FILL_LIGHT_GREY,
        alignment=_cell_align("right", "center", False),
        border=BORDER_ALL, number_format="#,##0.00",
    )
    _set_cell(ws, row_idx, 6, "", font=BOLD_FONT, fill=FILL_LIGHT_GREY, border=BORDER_ALL)
    ws.row_dimensions[row_idx].height = 24
    row_idx += 1

    # 二、按复核状态汇总
    row_idx += 1
    _write_merged(
        ws, f"A{row_idx}:F{row_idx}", "二、按复核状态汇总",
        font=BOLD_FONT, fill=FILL_LIGHT_BLUE,
        alignment=_cell_align("left", "center", False), border=BORDER_ALL,
    )
    ws.row_dimensions[row_idx].height = 24
    row_idx += 1

    status_headers = ["复核状态", "票据张数", "金额小计(元)", "占比"]
    for c, h in enumerate(status_headers, 1):
        _set_cell(ws, row_idx, c, h, font=HEADER_FONT, fill=HEADER_FILL, alignment=_cell_align(), border=BORDER_ALL)
    _write_merged(
        ws, f"E{row_idx}:F{row_idx}", "说明",
        font=HEADER_FONT, fill=HEADER_FILL, alignment=_cell_align(), border=BORDER_ALL,
    )
    ws.row_dimensions[row_idx].height = 26
    row_idx += 1

    status_notes = {
        "已复核": "已完成复核，可直接归档",
        "未复核": "待复核",
        "存疑": "需重点核查原始凭证",
    }

    for st in REVIEW_STATUSES:
        count = summary["statuses"][st]["count"]
        amt = summary["statuses"][st]["amount"]
        pct = (amt / total) if total != 0 else Decimal("0.00")

        _set_cell(ws, row_idx, 1, st, border=BORDER_ALL)
        _set_cell(ws, row_idx, 2, count, border=BORDER_ALL)
        _set_cell(
            ws, row_idx, 3, amt,
            alignment=_cell_align("right", "center", False),
            border=BORDER_ALL,
            number_format="#,##0.00",
        )
        _set_cell(
            ws, row_idx, 4, float(pct),
            alignment=_cell_align("center", "center", False),
            border=BORDER_ALL,
            number_format="0.00%",
        )
        _write_merged(
            ws, f"E{row_idx}:F{row_idx}", status_notes[st],
            font=BASE_FONT, alignment=_cell_align("left", "center", True), border=BORDER_ALL,
        )
        row_idx += 1

    # 状态合计
    _set_cell(ws, row_idx, 1, "合计", font=BOLD_FONT, fill=FILL_LIGHT_GREY, border=BORDER_ALL)
    _set_cell(ws, row_idx, 2, len(rows), font=BOLD_FONT, fill=FILL_LIGHT_GREY, border=BORDER_ALL)
    _set_cell(
        ws, row_idx, 3, total,
        font=TOTAL_FONT, fill=FILL_LIGHT_BLUE,
        alignment=_cell_align("right", "center", False),
        border=BORDER_ALL, number_format="#,##0.00",
    )
    _set_cell(
        ws, row_idx, 4, 1.0 if total != 0 else 0.0,
        font=BOLD_FONT, fill=FILL_LIGHT_GREY,
        alignment=_cell_align("center", "center", False),
        border=BORDER_ALL, number_format="0.00%",
    )
    _write_merged(
        ws, f"E{row_idx}:F{row_idx}", "",
        font=BOLD_FONT, fill=FILL_LIGHT_GREY, border=BORDER_ALL,
    )
    ws.row_dimensions[row_idx].height = 24
    row_idx += 1

    # 金额大写
    _write_merged(
        ws, f"A{row_idx}:B{row_idx}", "金额大写",
        font=BOLD_FONT, alignment=_cell_align("right", "center", False), border=BORDER_ALL,
    )
    _write_merged(
        ws, f"C{row_idx}:F{row_idx}", summary["capital"],
        font=BOLD_FONT, alignment=_cell_align("left", "center", False), border=BORDER_ALL,
    )
    ws.row_dimensions[row_idx].height = 26
    row_idx += 1

    # 审批签字
    sig1 = row_idx
    _write_merged(
        ws, f"A{sig1}:B{sig1}", "报销人：",
        font=BASE_FONT, alignment=_cell_align("left", "center", False), border=BORDER_ALL,
    )
    _write_merged(
        ws, f"C{sig1}:D{sig1}", "部门负责人：",
        font=BASE_FONT, alignment=_cell_align("left", "center", False), border=BORDER_ALL,
    )
    _write_merged(
        ws, f"E{sig1}:F{sig1}", "财务审核：",
        font=BASE_FONT, alignment=_cell_align("left", "center", False), border=BORDER_ALL,
    )
    ws.row_dimensions[sig1].height = 36

    sig2 = sig1 + 1
    _write_merged(
        ws, f"A{sig2}:B{sig2}", "出纳：",
        font=BASE_FONT, alignment=_cell_align("left", "center", False), border=BORDER_ALL,
    )
    _write_merged(
        ws, f"C{sig2}:D{sig2}", "领款人：",
        font=BASE_FONT, alignment=_cell_align("left", "center", False), border=BORDER_ALL,
    )
    _write_merged(
        ws, f"E{sig2}:F{sig2}", "总经理/负责人：",
        font=BASE_FONT, alignment=_cell_align("left", "center", False), border=BORDER_ALL,
    )
    ws.row_dimensions[sig2].height = 36

    ws.print_title_rows = "1:3"
    ws.print_area = f"A1:F{sig2}"
    ws.freeze_panes = "A4"

    # ---------- Sheet2：发票明细 ----------
    ws2 = wb.create_sheet("发票明细")
    _setup_sheet(ws2, landscape=True)

    widths2 = [6, 24, 13, 10, 14, 22, 36, 10, 24, 18]
    for i, w in enumerate(widths2, 1):
        ws2.column_dimensions[get_column_letter(i)].width = w

    _write_merged(
        ws2, "A1:J1", f"{meta['title']} - 发票明细",
        font=TITLE_FONT, alignment=_cell_align("center", "center", False)
    )
    ws2.row_dimensions[1].height = 34

    _write_merged(
        ws2, "A2:J2",
        f"制单日期：{meta['date']} ｜ 制单人：{meta['operator'] or '—'} ｜ "
        f"部门：{meta['department'] or '—'} ｜ 共 {len(rows)} 张",
        font=SUBTITLE_FONT, alignment=_cell_align("left", "center", False)
    )
    ws2.row_dimensions[2].height = 22

    headers2 = [
        "序号", "发票号码/单号", "开票日期", "费用类别", "金额(元)",
        "税号", "明细/备注", "复核状态", "文件名", "备注/异常",
    ]
    for c, h in enumerate(headers2, 1):
        _set_cell(ws2, 3, c, h, font=HEADER_FONT, fill=HEADER_FILL, alignment=_cell_align(), border=BORDER_ALL)
    ws2.row_dimensions[3].height = 28

    row_idx = 4
    for i, r in enumerate(rows, 1):
        _set_cell(ws2, row_idx, 1, i, border=BORDER_ALL)

        inv_cell = ws2.cell(row=row_idx, column=2)
        inv_cell.value = _safe_excel_text(r["invoice_no"])
        inv_cell.number_format = "@"
        inv_cell.alignment = _cell_align("center", "center", True)
        inv_cell.border = BORDER_ALL
        inv_cell.font = RED_FONT if r["invoice_anomaly"] else BASE_FONT

        date_cell = ws2.cell(row=row_idx, column=3)
        if r["date_obj"]:
            date_cell.value = r["date_obj"]
            date_cell.number_format = "yyyy-mm-dd"
        else:
            date_cell.value = _safe_excel_text(r["date_text"] or "")
            date_cell.number_format = "@"
        date_cell.font = BASE_FONT
        date_cell.alignment = _cell_align()
        date_cell.border = BORDER_ALL

        _set_cell(ws2, row_idx, 4, r["category"], border=BORDER_ALL)
        _set_cell(
            ws2, row_idx, 5, r["amount"],
            alignment=_cell_align("right", "center", False),
            border=BORDER_ALL,
            number_format="#,##0.00",
        )

        tax_cell = ws2.cell(row=row_idx, column=6)
        tax_cell.value = _safe_excel_text(r["tax_no"])
        tax_cell.number_format = "@"
        tax_cell.font = BASE_FONT
        tax_cell.alignment = _cell_align("center", "center", True)
        tax_cell.border = BORDER_ALL

        detail_cell = _set_cell(
            ws2, row_idx, 7, r["detail"] or "—",
            alignment=_cell_align("left", "center", True),
            border=BORDER_ALL,
        )
        if r["is_low_conf"]:
            detail_cell.font = ORANGE_FONT

        rev_cell = _set_cell(ws2, row_idx, 8, r["review_status"], border=BORDER_ALL)
        _style_review_cell(rev_cell, r["review_status"])

        _set_cell(
            ws2, row_idx, 9, r["filename"],
            alignment=_cell_align("left", "center", True),
            border=BORDER_ALL,
        )
        _set_cell(
            ws2, row_idx, 10, r["notes"],
            alignment=_cell_align("left", "center", True),
            border=BORDER_ALL,
        )

        h = max(
            _calc_row_height(r["detail"], 18, 28, 72),
            _calc_row_height(r["notes"], 9, 28, 72),
            _calc_row_height(r["filename"], 12, 28, 72),
        )
        ws2.row_dimensions[row_idx].height = h
        row_idx += 1

    data_end2 = row_idx - 1
    ws2.auto_filter.ref = f"A3:J{data_end2}"
    ws2.freeze_panes = "A4"

    # 明细合计
    _write_merged(
        ws2, f"A{row_idx}:D{row_idx}", "合计",
        font=BOLD_FONT, alignment=_cell_align("right", "center", False), border=BORDER_ALL,
    )
    _set_cell(
        ws2, row_idx, 5, total,
        font=TOTAL_FONT,
        alignment=_cell_align("right", "center", False),
        border=BORDER_ALL,
        number_format="#,##0.00",
        fill=FILL_LIGHT_BLUE,
    )
    _write_merged(
        ws2, f"F{row_idx}:J{row_idx}",
        f"人民币大写：{summary['capital']} ｜ 共 {len(rows)} 张",
        font=BOLD_FONT, alignment=_cell_align("left", "center", False), border=BORDER_ALL,
    )
    ws2.row_dimensions[row_idx].height = 26

    ws2.print_title_rows = "1:3"
    ws2.print_area = f"A1:J{row_idx}"


# ==================== 对外 API ====================
def export_reimbursement(
    file_path: str,
    rows: Sequence[Any],
    title: str = "费用报销单",
    operator: str = "",
    department: str = "",
    reason: str = "",
    template: str = "standard",
) -> Dict[str, Any]:
    """
    导出报销单 Excel。
    返回 summary：
      count / total(float) / total_decimal / capital / template / categories / statuses
    """
    normalized = normalize_reimbursement_rows(rows)

    meta = {
        "title": _clean_text(title) or "费用报销单",
        "operator": _clean_text(operator),
        "department": _clean_text(department),
        "reason": _clean_text(reason),
        "date": datetime.now().strftime("%Y-%m-%d"),
    }

    total = sum((r["amount"] for r in normalized), Decimal("0.00"))
    valid_templates = {t[0] for t in TEMPLATES}
    tmpl = template if template in valid_templates else "standard"

    summary: Dict[str, Any] = {
        "count": len(normalized),
        "total": float(total),
        "total_decimal": total,
        "capital": to_chinese_capital(total),
        "template": tmpl,
        "categories": {cat: {"count": 0, "amount": Decimal("0.00")} for cat in CATEGORIES},
        "statuses": {st: {"count": 0, "amount": Decimal("0.00")} for st in REVIEW_STATUSES},
    }

    for r in normalized:
        cat = r["category"] if r["category"] in CATEGORIES else "其他"
        st = r["review_status"] if r["review_status"] in REVIEW_STATUSES else "未复核"
        summary["categories"][cat]["count"] += 1
        summary["categories"][cat]["amount"] += r["amount"]
        summary["statuses"][st]["count"] += 1
        summary["statuses"][st]["amount"] += r["amount"]

    wb = Workbook()
    if tmpl == "summary_detail":
        _build_template_summary_detail(wb, normalized, meta, summary)
    elif tmpl == "modern":
        _build_template_modern(wb, normalized, meta, summary)
    else:
        _build_template_standard(wb, normalized, meta, summary)

    wb.save(file_path)
    return summary