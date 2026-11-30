import re
from html.parser import HTMLParser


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


INVOICE_PATTERNS = {
    "发票号码": r"(?:发票号码|票据号码|No[.:]?)\s*[:：]?\s*(\d{8,20})",
    "开票日期": r"(?:开票日期|日期)\s*[:：]?\s*(\d{4}[-年/]\d{1,2}[-月/]\d{1,2})",
    "金额": r"(?:价税合计|合计金额|小写|金额)\s*[:：]?\s*[¥￥]?\s*([\d,]+\.\d{2})",
    "税号": r"(?:纳税人识别号|税号|统一社会信用代码)\s*[:：]?\s*([0-9A-Z]{15,20})",
}

PHONE_RE = re.compile(r"(?<!\d)(1[3-9]\d{9})(?!\d)")
EMAIL_RE = re.compile(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}")
TEL_RE = re.compile(r"(?<!\d)(0\d{2,3}[-—]?\d{7,8})(?!\d)")


def structure_text(lines):
    full = "\n".join(lines)
    pairs = []

    for name, pat in INVOICE_PATTERNS.items():
        m = re.search(pat, full)
        if m:
            pairs.append((name, m.group(1)))

    phone = PHONE_RE.search(full)
    if phone:
        pairs.append(("手机", phone.group(1)))
    tel = TEL_RE.search(full)
    if tel:
        pairs.append(("电话", tel.group(1)))
    email = EMAIL_RE.search(full)
    if email:
        pairs.append(("邮箱", email.group(0)))

    if not pairs:
        candidates = [
            l.strip() for l in lines[:6]
            if 1 < len(l.strip()) <= 20 and not re.search(r"[\d@]", l)
        ]
        if candidates:
            pairs.append(("疑似姓名/标题", candidates[0]))
        if len(candidates) > 1:
            pairs.append(("疑似公司/职位", candidates[1]))

    if not pairs:
        pairs = [("识别文本", l) for l in lines if l.strip()]

    return pairs