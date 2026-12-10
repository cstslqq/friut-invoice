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


def structure_text(lines):
    # 兼容 dict 格式
    text_lines = [l["text"] if isinstance(l, dict) else l for l in lines]
    full_text = "\n".join(text_lines)
    
    # 预处理：统一全角半角标点，移除多余空格，方便正则匹配
    text = full_text.replace("：", ":").replace("（", "(").replace("）", ")").replace("￥", "¥")
    
    pairs = []

    # 1. 提取发票号码 (支持 8-25 位，允许跨行)
    # 兼容：发票号码: 12345678 / No 12345678
    m_no = re.search(r"(?:发票号码|票据号码|No)[.\s:]*([0-9]{8,25})", text, re.IGNORECASE)
    if m_no:
        pairs.append(("发票号码", m_no.group(1).strip()))

    # 2. 提取开票日期 (允许跨行，兼容年月日)
    # 兼容：开票日期: 2023年09月21日 / 2023-09-21
    m_date = re.search(r"(?:开票日期|日期)[\s:]*(\d{4}[-年/.]\d{1,2}[-月/.]\d{1,2})日?", text)
    if m_date:
        date_str = m_date.group(1)
        # 如果缺少“日”，自动补齐，方便 Excel 识别
        if not date_str.endswith("日") and "年" in date_str:
            date_str += "日"
        pairs.append(("开票日期", date_str))

    # 3. 提取金额 (重点优化)
    # 优先匹配：小写: ¥2790.00 或 价税合计... ¥2790.00
    m_amount = re.search(r"(?:小写|价税合计)[^\d¥]*¥?\s*([\d,]+\.\d{2})", text)
    if m_amount:
        pairs.append(("金额", m_amount.group(1)))
    else:
        # 兜底策略：如果没匹配到“小写”，直接抓取全文所有金额格式的数字，取最大的那个（通常就是价税合计）
        amounts = re.findall(r"([\d,]+\.\d{2})", text)
        if amounts:
            try:
                # 去掉逗号转浮点数比较
                valid_amounts = [a for a in amounts if len(a) < 12]
                if valid_amounts:
                    max_amount = max(valid_amounts, key=lambda x: float(x.replace(",", "")))
                    pairs.append(("金额", max_amount))
            except ValueError:
                pass

    # 4. 提取税号 (统一社会信用代码)
    # 兼容：纳税人识别号: 91320000766259185N / 统一社会信用代码/纳税人识别号: xxx
    m_tax = re.search(r"(?:纳税人识别号|统一社会信用代码|税号)[\s:/]*([0-9A-Z]{15,20})", text)
    if m_tax:
        pairs.append(("税号", m_tax.group(1)))

    # 5. 提取常规联系方式 (名片等)
    phone = re.search(r"(?<!\d)(1[3-9]\d{9})(?!\d)", text)
    if phone:
        pairs.append(("手机", phone.group(1)))
    tel = re.search(r"(?<!\d)(0\d{2,3}[-—]?\d{7,8})(?!\d)", text)
    if tel:
        pairs.append(("电话", tel.group(1)))
    email = re.search(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}", text)
    if email:
        pairs.append(("邮箱", email.group(0)))

    # 6. 如果什么都没识别到，兜底展示文本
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

    return pairs