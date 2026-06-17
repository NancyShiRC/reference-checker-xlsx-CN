#!/usr/bin/env python3
"""Export the Reference Checker audit table from Markdown to XLSX.

Usage:
  python scripts/export_audit_xlsx.py report.md report.xlsx

The script reads the first Markdown table whose header starts with "Ref" and
ensures the rightmost column is "Main Issue / Suggested Fix 中文翻译".
"""

from __future__ import annotations

import argparse
import csv
from io import StringIO
from pathlib import Path
import re
import sys


CHINESE_FIX_HEADER = "Main Issue / Suggested Fix 中文翻译"
ENGLISH_FIX_HEADER = "Main Issue / Suggested Fix"


def fallback_chinese_fix(text: str) -> str:
    """Return a concise Chinese equivalent for common audit issue/fix wording.

    This is a deterministic fallback for legacy Markdown reports that do not
    already contain the Chinese translation column. It is not intended to
    replace model-authored translation in the final Markdown report.
    """
    text = (text or "").strip()
    if not text:
        return ""

    exact = {
        "No issue identified.": "未发现问题。",
        "No issue identified; DOI not required as sole Chinese verification basis but is present.": "未发现问题；中文文献不应仅以 DOI 作为唯一核查依据，本条已提供 DOI。",
        "Conference abstract; keep supplement/article number format.": "会议摘要；建议保留增刊和摘要/文章编号格式。",
        "Conference abstract; keep supplement/abstract number.": "会议摘要；建议保留增刊和摘要编号。",
        "Conference abstract; keep article/abstract number.": "会议摘要；建议保留文章号或摘要编号。",
        "Conference abstract; J/OL is acceptable.": "会议摘要；按 J/OL 格式著录可以接受。",
        "Conference abstract; J/OL or supplement format is appropriate.": "会议摘要；可按 J/OL 或期刊增刊格式著录。",
        "Conference late-breaking abstract; keep LBA number.": "Late-breaking 会议摘要；建议保留 LBA 编号。",
        "Electronic journal article; J/OL format acceptable.": "电子期刊文章；按 J/OL 格式著录可以接受。",
        "Newer article; retain DOI and full page range.": "较新的文章；建议保留 DOI 和完整页码范围。",
        "Newer article; retain DOI and page range.": "较新的文章；建议保留 DOI 和页码范围。",
        "Chinese original title may be preferred if target style requires Chinese references.": "如果目标格式要求中文参考文献，建议优先使用中文原题名。",
    }
    if text in exact:
        return exact[text]

    # Preserve existing Chinese text when the cell is already fully Chinese.
    if re.search(r"[\u4e00-\u9fff]", text) and not re.search(r"[A-Za-z]{4,}", text):
        return text

    replacements = [
        (
            r"^Online-ahead/early record lacks volume/pages in submitted citation; acceptable as J/OL if no final volume/pages yet\.$",
            "在线优先发表/早期记录目前缺少卷期或页码；如尚未分配最终卷期页码，可暂按 J/OL 著录。",
        ),
        (
            r"^Add ISBN/.+ if available; confirm publisher catalogue or CSCO official source before final submission\.$",
            "如可获得，建议补充 ISBN 和版次；投稿前请通过出版社目录或 CSCO 官方来源确认。",
        ),
        (
            r"^Add ISBN/.+ if available; confirm publisher catalogue or CACA official source\.$",
            "如可获得，建议补充 ISBN 和版次；请通过出版社目录或 CACA 官方来源确认。",
        ),
        (
            r"^URL has trailing query .+; before submission open official page and simplify/stabilize URL if possible\.$",
            "URL 末尾含有多余查询参数；投稿前建议打开官方页面核对，并尽量改为更稳定、简洁的官方链接。",
        ),
        (
            r"^DOI appears likely available for this Ann Oncol article; add DOI after publisher/PubMed confirmation\.$",
            "该 Annals of Oncology 文章很可能已有 DOI；建议经出版社页面或 PubMed 确认后补充 DOI。",
        ),
        (
            r"^Submitted citation lacks volume/supplement/page or article location\. Add final supplement/page/article details if available\.$",
            "当前著录缺少卷、增刊、页码或文章位置编号；如已有最终出版信息，建议补充增刊、页码或文章编号。",
        ),
        (
            r"^Topic is ovarian cancer rather than gastric/GEJ; bibliographic fields are internally consistent, but confirm relevance to manuscript context\.$",
            "该文献主题为卵巢癌而非胃癌/胃食管结合部癌；书目信息内部一致，但建议确认其与正文论述的相关性。",
        ),
    ]
    for pattern, translated in replacements:
        if re.match(pattern, text):
            return translated

    if re.search(r"[\u4e00-\u9fff]", text):
        return text
    return "需人工翻译/确认：" + text


def split_markdown_row(row: str) -> list[str]:
    row = row.strip()
    if row.startswith("|"):
        row = row[1:]
    if row.endswith("|"):
        row = row[:-1]

    # Parse escaped pipes conservatively.
    cells: list[str] = []
    buf: list[str] = []
    escaped = False
    for char in row:
        if escaped:
            buf.append(char)
            escaped = False
        elif char == "\\":
            escaped = True
            buf.append(char)
        elif char == "|":
            cells.append("".join(buf).strip())
            buf = []
        else:
            buf.append(char)
    cells.append("".join(buf).strip())
    return cells


def is_separator(row: list[str]) -> bool:
    return all(re.fullmatch(r":?-{3,}:?", cell.strip()) for cell in row)


def extract_audit_table(markdown: str) -> tuple[list[str], list[list[str]]]:
    lines = markdown.splitlines()
    for index, line in enumerate(lines):
        if not line.lstrip().startswith("|"):
            continue
        header = split_markdown_row(line)
        if not header or header[0] != "Ref":
            continue
        if index + 1 >= len(lines):
            continue
        separator = split_markdown_row(lines[index + 1])
        if not is_separator(separator):
            continue

        rows: list[list[str]] = []
        for data_line in lines[index + 2 :]:
            if not data_line.lstrip().startswith("|"):
                break
            row = split_markdown_row(data_line)
            if len(row) < len(header):
                row.extend([""] * (len(header) - len(row)))
            rows.append(row[: len(header)])
        return header, rows
    raise ValueError("No audit table found. Expected a Markdown table starting with a Ref column.")


def normalize_columns(header: list[str], rows: list[list[str]]) -> tuple[list[str], list[list[str]]]:
    if CHINESE_FIX_HEADER in header:
        idx = header.index(CHINESE_FIX_HEADER)
        if idx != len(header) - 1:
            header = header[:idx] + header[idx + 1 :] + [CHINESE_FIX_HEADER]
            rows = [row[:idx] + row[idx + 1 :] + [row[idx] if idx < len(row) else ""] for row in rows]
        return header, rows

    header.append(CHINESE_FIX_HEADER)
    english_idx = header.index(ENGLISH_FIX_HEADER) if ENGLISH_FIX_HEADER in header else None
    for row in rows:
        source = row[english_idx] if english_idx is not None and english_idx < len(row) else ""
        row.append(fallback_chinese_fix(source))
    return header, rows


def write_xlsx(path: Path, header: list[str], rows: list[list[str]]) -> None:
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.utils import get_column_letter
    except ImportError as exc:
        raise RuntimeError("openpyxl is required to write .xlsx files. Install openpyxl or use an environment that provides it.") from exc

    wb = Workbook()
    ws = wb.active
    ws.title = "Reference Audit"
    ws.append(header)
    for row in rows:
        ws.append(row)

    header_fill = PatternFill("solid", fgColor="D9EAF7")
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = header_fill
        cell.alignment = Alignment(wrap_text=True, vertical="top")

    widths = {
        "A": 8,
        "B": 42,
        "C": 28,
        "D": 34,
        "E": 10,
        "F": 34,
        "G": 28,
        "H": 16,
        "I": 16,
        "J": 14,
        "K": 48,
        "L": 48,
    }
    for idx, _name in enumerate(header, start=1):
        letter = get_column_letter(idx)
        ws.column_dimensions[letter].width = widths.get(letter, 24)
    for row in ws.iter_rows():
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def write_csv_fallback(path: Path, header: list[str], rows: list[list[str]]) -> None:
    with path.open("w", encoding="utf-8-sig", newline="") as handle:
        writer = csv.writer(handle)
        writer.writerow(header)
        writer.writerows(rows)


def main(argv: list[str]) -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("markdown_report", type=Path)
    parser.add_argument("xlsx_output", type=Path)
    parser.add_argument("--csv-fallback", type=Path, help="Optional CSV path to write if XLSX export fails.")
    args = parser.parse_args(argv)

    markdown = args.markdown_report.read_text(encoding="utf-8")
    header, rows = extract_audit_table(markdown)
    header, rows = normalize_columns(header, rows)
    try:
        write_xlsx(args.xlsx_output, header, rows)
    except Exception:
        if not args.csv_fallback:
            raise
        write_csv_fallback(args.csv_fallback, header, rows)
        raise
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
