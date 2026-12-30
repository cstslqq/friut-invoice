# structurer.py
import re
from html.parser import HTMLParser
from typing import Dict, List, Optional, Tuple


class TableHTMLParser(HTMLParser):
    def __init__(self):
        super().__init__()
        self.rows = []
        self.current_row = None
        self.current_cell = None
        self.in_cell = False

    def handle_starttag(self, tag, attrs):
        if tag == "tr":
            self.current_row = []
        elif tag in ("td", "th") and self.current_row is not None:
            self.in_cell = True
            self.current_cell = []

    def handle_endtag(self, tag):
        if tag in ("td", "th") and self.in_cell:
            self.current_row.append("".join(self.current_cell).strip())
            self.in_cell = False
            self.current_cell = None
        elif tag == "tr" and self.current_row is not None:
            self.rows.append(self.current_row)
            self.current_row = None

    def handle_data(self, data):
        if self.in_cell:
            self.current_cell.append(data)


def html_table_to_rows(html: str):
    parser = TableHTMLParser()
    parser.feed(html)
    return [r for r in parser.rows if any(c.strip() for c in r)]


def validate_format(name, value):
    """真伪初筛：检查长度是否符合常规规范"""
    if not value:
        return value
    val_str = str(value).strip()
    if name in ("发票号码", "发票号码/单号"):
        if len(val_str) not in [8, 10, 12, 20]:
            return f"{val_str} [⚠️长度异常]"
    elif name == "税号":
        if len(val_str) not in [15, 18, 20]:
            return f"{val_str} [⚠️长度异常]"
    return val_str


# ================= v1.3.2 字段级提取函数 =================

def _score_by_text(lines, target: str) -> float:
    """从 lines 里找到包含 target 的项并返回其 score（无则 1.0）"""
    if not target:
        return 1.0
    t_str = str(target)
    for l in lines:
        if isinstance(l, dict):
            if t_str in str(l.get("text", "")):
                try:
                    return float(l.get("score", 1.0))
                except Exception:
                    return 1.0
    return 1.0


def _looks_like_amount(s: str) -> bool:
    if not s:
        return False
    plain = s.replace(",", "").strip()
    if not plain:
        return False
    try:
        v = float(plain)
        return 0 <= v < 1e9
    except ValueError:
        return False


def extract_invoice_no(text: str) -> Optional[str]:
    m = re.search(r"(?:发票号码|票据号码|No)[.\s:]*([0-9]{8,25})", text, re.IGNORECASE)
    return m.group(1).strip() if m else None


def extract_invoice_code(text: str) -> Optional[str]:
    m = re.search(r"发票代码[:：]?\s*(\d{10,12})", text)
    return m.group(1) if m else None


def extract_date(text: str) -> Optional[str]:
    m = re.search(
        r"(?:开票日期|日期)[\s:]*(\d{4}[-年/.]\d{1,2}[-月/.]\d{1,2})日?",
        text,
    )
    if m:
        s = m.group(1)
        if not s.endswith("日") and "年" in s:
            s += "日"
        return s
    return None


def extract_amount(text: str) -> Optional[str]:
    """优先价税合计、次选小写、兜底全文最大金额"""
    # 1. 价税合计 / 合计金额
    m = re.search(r"(?:价税合计|合计金额|金额合计)[^\d¥]*¥?\s*([\d,]+(?:\.\d{1,2})?)", text)
    if m:
        val = m.group(1).rstrip(".").strip()
        if _looks_like_amount(val):
            return val
    # 2. 小写
    m = re.search(r"小写[^\d¥]*¥?\s*([\d,]+(?:\.\d{1,2})?)", text)
    if m:
        val = m.group(1).rstrip(".").strip()
        if _looks_like_amount(val):
            return val
    # 3. 兜底：全文最大金额
    cands = re.findall(r"[\d,]+\.\d{2}", text)
    if cands:
        try:
            valid = [c for c in cands if len(c.replace(",", "")) < 12]
            if valid:
                return max(valid, key=lambda x: float(x.replace(",", "")))
        except ValueError:
            pass
    return None


def extract_tax_no(text: str) -> Optional[str]:
    m = re.search(r"(?:纳税人识别号|统一社会信用代码|税号)[\s:/]*([0-9A-Z]{15,20})", text)
    return m.group(1) if m else None


def extract_invoice_type(text: str) -> str:
    """基于全文关键词判定发票类型；从具体到宽泛匹配"""
    t = text.replace(" ", "")

    if "电子发票" in t and "增值税专用发票" in t:
        return "电子发票（增值税专用发票）"
    if "电子发票" in t and "普通发票" in t:
        return "电子发票（普通发票）"
    if "增值税专用发票" in t:
        return "增值税专用发票"
    if "增值税普通发票" in t:
        return "增值税普通发票"
    if "铁路" in t and ("客票" in t or "车票" in t or "电子客票" in t):
        return "铁路客票"
    if "航空运输电子客票行程单" in t:
        return "航空运输电子客票行程单"
    if ("航空" in t or "民航" in t) and "运输" in t and "电子客票" in t:
        return "航空运输电子客票行程单"
    if "出租" in t and "汽车" in t:
        return "出租汽车发票"
    if "通用机打发票" in t or "通用发票" in t:
        return "通用机打发票"
    return "其他"


def _clean_company(s: str) -> str:
    s = str(s).strip()
    s = re.split(r"\s+(?:纳税人|统一社会|地址|电话|开户行|税号|销售方)", s)[0]
    return s[:40].strip()


def extract_seller_name(text: str) -> Optional[str]:
    """销售方名称（优先销售方信息块，其次通用名称+公司后缀）"""
    m = re.search(r"销售方[^\n]{0,20}?名称[^\n:：]{0,5}[:：]\s*([^\n]{2,40})", text)
    if m:
        return _clean_company(m.group(1))
    m = re.search(r"销方名称[:：]\s*([^\n]{2,40})", text)
    if m:
        return _clean_company(m.group(1))
    m = re.search(
        r"名称[:：]\s*([^\n]{2,40}?(?:公司|厂|店|中心|事务所|经营部|商城|超市|饭店|酒店|商行|批发部))",
        text,
    )
    if m:
        return _clean_company(m.group(1))
    return None


def extract_details(text: str) -> List[str]:
    matches = re.findall(r"(\*[^\n*]+\*[^\n]{1,30})", text)
    if matches:
        return list(dict.fromkeys(matches))[:2]
    return []


def extract_amount_consistency(text: str):
    """返回 (金额不含税, 税额, 价税合计)，用于一致性校验"""
    amt = tax = total = None
    m = re.search(r"金额(?!税合计|合计)[^\d¥]*¥?\s*([\d,]+\.\d{2})", text)
    if m:
        try:
            amt = float(m.group(1).replace(",", ""))
        except ValueError:
            pass
    m = re.search(r"税额[^\d¥]*¥?\s*([\d,]+\.\d{2})", text)
    if m:
        try:
            tax = float(m.group(1).replace(",", ""))
        except ValueError:
            pass
    m = re.search(r"价税合计[^\d¥]*¥?\s*([\d,]+\.\d{2})", text)
    if m:
        try:
            total = float(m.group(1).replace(",", ""))
        except ValueError:
            pass
    return amt, tax, total


def structure_text_detailed(lines):
    """v1.3.2 主入口：返回 (pairs, field_scores, flags)"""
    if not lines:
        return [], {}, {}

    text_lines = [l["text"] if isinstance(l, dict) else l for l in lines]
    full_text = "\n".join(text_lines)
    text = (
        full_text.replace("：", ":")
        .replace("（", "(")
        .replace("）", ")")
        .replace("￥", "¥")
    )

    pairs: List[Tuple[str, str]] = []
    details: List[str] = []
    field_scores: Dict[str, float] = {}
    flags: Dict[str, object] = {}

    # 1. 发票号码
    no = extract_invoice_no(text)
    if no:
        pairs.append(("发票号码/单号", validate_format("发票号码/单号", no)))
        field_scores["发票号码/单号"] = _score_by_text(lines, no)

    # 2. 发票代码（专票）
    code = extract_invoice_code(text)
    if code:
        pairs.append(("发票代码", code))
        field_scores["发票代码"] = _score_by_text(lines, code)

    # 3. 发票类型
    itype = extract_invoice_type(text)
    pairs.append(("发票类型", itype))
    field_scores["发票类型"] = 1.0

    # 4. 开票日期
    date_str = extract_date(text)
    if date_str:
        pairs.append(("开票日期", date_str))
        field_scores["开票日期"] = _score_by_text(lines, date_str[:4])

    # 5. 金额
    amt = extract_amount(text)
    if amt:
        pairs.append(("金额", amt))
        field_scores["金额"] = _score_by_text(lines, amt)

    # 6. 税号
    tax_no = extract_tax_no(text)
    if tax_no:
        pairs.append(("税号", validate_format("税号", tax_no)))
        field_scores["税号"] = _score_by_text(lines, tax_no)

    # 7. 销方名称
    seller = extract_seller_name(text)
    if seller:
        pairs.append(("销方名称", seller))
        field_scores["销方名称"] = _score_by_text(lines, seller[:6])

    # 8. 明细
    detail_list = extract_details(text)
    if detail_list:
        details.extend(detail_list)

    # 9. 特殊：火车票 / 航空
    if not no:
        train_no = re.search(r"([GDCZTK]\d{1,4})", text)
        if train_no:
            details.append(f"车次:{train_no.group(1)}")
        seat = re.search(r"(\d+车\d+[A-Z]?号)", text)
        if seat:
            details.append(f"座位:{seat.group(1)}")

    flight_no = re.search(
        r"(?:航班号|MU|CZ|CA|HU|ZH|MF|3U|SC)\s*[:：]?\s*([A-Z0-9]{2}\d{3,4})", text
    )
    if flight_no:
        details.append(f"航班号:{flight_no.group(1)}")

    # 10. 联系方式
    phone = re.search(r"(?<!\d)(1[3-9]\d{9})(?!\d)", text)
    if phone:
        pairs.append(("手机", phone.group(1)))
    tel = re.search(r"(?<!\d)(0\d{2,3}[-—]?\d{7,8})(?!\d)", text)
    if tel:
        pairs.append(("电话", tel.group(1)))
    email = re.search(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}", text)
    if email:
        pairs.append(("邮箱", email.group(0)))

    # 11. 金额一致性校验
    a, t, total = extract_amount_consistency(text)
    if a is not None and t is not None and total is not None:
        if abs(a + t - total) > 0.02:
            details.append("金额校验不一致")
            flags["amount_suspicious"] = True

    if details:
        pairs.append(("明细/备注", " | ".join(details)))

    # 12. 兜底
    if not pairs:
        candidates = [
            l.strip() for l in text_lines[:6]
            if 1 < len(l.strip()) <= 20 and not re.search(r"[\d@]", l)
        ]
        if candidates:
            pairs.append(("疑似姓名/标题", candidates[0]))
        if len(candidates) > 1:
            pairs.append(("疑似公司/职位", candidates[1]))

    if not pairs:
        pairs = [("识别文本", l) for l in text_lines if l.strip()]

    return pairs, field_scores, flags


def structure_text(lines):
    """向后兼容的签名：返回 list of (key, value)"""
    pairs, _, _ = structure_text_detailed(lines)
    return pairs