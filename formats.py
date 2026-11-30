import csv
import io


def _escape_md_cell(s):
    return str(s).replace("|", "\\|").replace("\n", " ")


def to_markdown(rows):
    if not rows:
        return ""
    header = rows[0]
    body = rows[1:] if len(rows) > 1 else []
    lines = [
        "| " + " | ".join(_escape_md_cell(c) for c in header) + " |",
        "| " + " | ".join("---" for _ in header) + " |",
    ]
    for r in body:
        padded = list(r) + [""] * (len(header) - len(r))
        lines.append("| " + " | ".join(_escape_md_cell(c) for c in padded[:len(header)]) + " |")
    return "\n".join(lines)


def to_csv(rows):
    buf = io.StringIO()
    writer = csv.writer(buf)
    writer.writerows(rows)
    return buf.getvalue().strip()


def to_plain(rows):
    return "\n".join("\t".join(str(c) for c in r) for r in rows)