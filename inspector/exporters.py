"""Report exporters: Excel, Word and CSV."""
from __future__ import annotations

import csv
import getpass
import re
from datetime import datetime
from typing import List, Sequence

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from . import APP_NAME, COMPANY, __version__
from .analysis import compute_stats
from .models import Comment, ScanResult

BRAND_HEX = "004F9F"
HEADERS = ["No", "Page", "Reviewer", "Type", "Status", "Comment", "Marked Text", "Reply To", "Date"]

# Characters Excel/XML refuse to store.
_ILLEGAL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


MAX_CELL_CHARS = 32000                          # Excel cells hold at most 32,767 characters


def clean_text(value: str) -> str:
    """Remove control characters and cap the length so one huge annotation cannot break or stall an export."""
    value = _ILLEGAL.sub("", value or "")
    if len(value) > MAX_CELL_CHARS:
        value = value[:MAX_CELL_CHARS] + " [truncated]"
    return value


_SEPARATORS = frozenset(";,\t\r\n|")
_INVISIBLE = frozenset("\u200b\u200c\u200d\u2060\ufeff\u00ad")   # zero-width characters and BOM / soft hyphen
_QUOTES = frozenset("\"'")                                  # may sit between a separator and a formula character
_FORMULA_CHARS = frozenset("=+-@\uff1d\uff0b\uff0d\uff20")   # ASCII and full-width forms


def _csv_safe(value):
    """Neutralise spreadsheet formula prefixes in untrusted text (CSV injection).

    A formula character ('=', '+', '-', '@') is defused with a leading apostrophe when it starts the value or
    follows a separator that a spreadsheet may split on (';' is the list separator in many regional settings),
    optionally after spaces or quotes. One linear pass, so long inputs cost O(n).
    """
    if not isinstance(value, str):
        return value
    value = clean_text(value)
    out, at_start, first = [], True, True
    for ch in value:
        if at_start and ch in _FORMULA_CHARS:
            out.append("'")
            at_start = False
        elif ch in _SEPARATORS:
            at_start = True
        elif at_start and not (ch.isspace() or ch in _QUOTES or ch in _INVISIBLE):
            at_start = False
        out.append(ch)
    result = "".join(out)
    if value.startswith(("\t", "\r")) and not result.startswith("'"):
        result = "'" + result
    return result


def _literal(cell):
    """Force an openpyxl cell to be stored as literal text, never as a formula."""
    if isinstance(cell.value, str):
        cell.data_type = "s"


def current_user() -> str:
    try:
        return getpass.getuser()
    except Exception:
        return "unknown"


def _row(c: Comment) -> list:
    return [
        c.no, c.page, c.author, c.kind, c.status, c.content, c.excerpt,
        f"#{c.reply_to}" if c.reply_to else "", c.modified or c.created,
    ]


# --------------------------------------------------------------------------- Excel
def export_excel(result: ScanResult, comments: Sequence[Comment], path: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Review Log"

    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    head_fill = PatternFill("solid", start_color=BRAND_HEX, end_color=BRAND_HEX)
    reply_fill = PatternFill("solid", start_color="F2F7FC", end_color="F2F7FC")

    ws.append(HEADERS)
    for col, _ in enumerate(HEADERS, start=1):
        cell = ws.cell(row=1, column=col)
        cell.fill = head_fill
        cell.font = Font(bold=True, color="FFFFFF", name="Calibri", size=11)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    ws.row_dimensions[1].height = 24

    for c in comments:
        values = [clean_text(v) if isinstance(v, str) else v for v in _row(c)]
        ws.append(values)
        row = ws.max_row
        for col in range(1, len(HEADERS) + 1):
            cell = ws.cell(row=row, column=col)
            _literal(cell)
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=True,
                                       horizontal="center" if col in (1, 2, 5, 8) else "left")
            if c.is_reply:
                cell.fill = reply_fill
        ws.cell(row=row, column=9).number_format = "dd/mm/yyyy hh:mm"

    for col, width in enumerate([6, 7, 20, 16, 12, 60, 36, 10, 17], start=1):
        ws.column_dimensions[get_column_letter(col)].width = width

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(HEADERS))}{max(ws.max_row, 1)}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "1:1"

    _summary_sheet(wb, result, comments)
    wb.save(path)


def _summary_sheet(wb: Workbook, result: ScanResult, comments: Sequence[Comment]) -> None:
    ws = wb.create_sheet("Summary")
    stats = compute_stats(comments)
    ws["A1"] = f"{COMPANY} - Engineering Document Review"
    ws["A1"].font = Font(bold=True, size=14, color=BRAND_HEX)
    rows = [
        ("File", result.filename),
        ("PDF pages", result.page_count),
        ("Generated", datetime.now().strftime("%d %B %Y, %H:%M")),
        ("Generated by", current_user()),
        ("Total entries", stats.total),
        ("Replies", stats.replies),
        ("Reviewers", stats.reviewers),
        ("Top reviewer", f"{stats.top_reviewer} ({stats.top_reviewer_count})"),
        ("Busiest page", f"{stats.busiest_page} ({stats.busiest_page_count})" if stats.busiest_page else "-"),
    ]
    for i, (k, v) in enumerate(rows, start=3):
        ws.cell(row=i, column=1, value=k).font = Font(bold=True)
        ws.cell(row=i, column=2, value=clean_text(v) if isinstance(v, str) else v)
        _literal(ws.cell(row=i, column=2))

    start = len(rows) + 5
    ws.cell(row=start, column=1, value="Comments per reviewer").font = Font(bold=True, color=BRAND_HEX)
    counts: dict = {}
    for c in comments:
        counts[c.author] = counts.get(c.author, 0) + 1
    for i, (name, n) in enumerate(sorted(counts.items(), key=lambda kv: -kv[1]), start=start + 1):
        ws.cell(row=i, column=1, value=clean_text(name))
        _literal(ws.cell(row=i, column=1))
        ws.cell(row=i, column=2, value=n)
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 40


# --------------------------------------------------------------------------- CSV
def export_csv(comments: Sequence[Comment], path: str) -> None:
    """UTF-8 with BOM so Excel opens accents/symbols correctly."""
    with open(path, "w", newline="", encoding="utf-8-sig") as fh:
        writer = csv.writer(fh, quoting=csv.QUOTE_ALL)
        writer.writerow(HEADERS)
        for c in comments:
            row = _row(c)
            row[-1] = c.date_text if (c.modified or c.created) else ""
            writer.writerow([_csv_safe(v) for v in row])


# --------------------------------------------------------------------------- Word
def _shade(cell, hex_color: str) -> None:
    props = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    props.append(shd)


def _repeat_header(row) -> None:
    props = row._tr.get_or_add_trPr()
    flag = OxmlElement("w:tblHeader")
    flag.set(qn("w:val"), "true")
    props.append(flag)


def _no_split(row) -> None:
    props = row._tr.get_or_add_trPr()
    props.append(OxmlElement("w:cantSplit"))


def _page_number_field(paragraph) -> None:
    run = paragraph.add_run("Page ")
    run.font.size = Pt(8)
    for kind, text in (("begin", None), (None, "PAGE"), ("end", None)):
        r = paragraph.add_run()
        r.font.size = Pt(8)
        if kind:
            fld = OxmlElement("w:fldChar")
            fld.set(qn("w:fldCharType"), kind)
            r._r.append(fld)
        else:
            instr = OxmlElement("w:instrText")
            instr.set(qn("xml:space"), "preserve")
            instr.text = text
            r._r.append(instr)


def export_word(result: ScanResult, comments: Sequence[Comment], path: str) -> None:
    doc = Document()
    section = doc.sections[0]
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width, section.page_height = section.page_height, section.page_width
    section.left_margin = section.right_margin = Cm(1.5)
    section.top_margin = section.bottom_margin = Cm(1.8)

    header = section.header.paragraphs[0]
    header.text = f"{COMPANY} - Engineering Document Review"
    header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    for run in header.runs:
        run.font.size = Pt(9)
        run.font.color.rgb = RGBColor(0x00, 0x4F, 0x9F)
    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _page_number_field(footer)

    title = doc.add_heading("PDF Comment Inspection Report", 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    stats = compute_stats(comments)
    meta = doc.add_table(rows=0, cols=2)
    meta.alignment = WD_TABLE_ALIGNMENT.LEFT
    for key, value in [
        ("File name", result.filename),
        ("PDF pages", str(result.page_count)),
        ("Generated by", current_user()),
        ("Date", datetime.now().strftime("%d %B %Y, %H:%M")),
        ("Total entries", f"{stats.total} ({stats.replies} replies)"),
        ("Reviewers", str(stats.reviewers)),
    ]:
        cells = meta.add_row().cells
        cells[0].width, cells[1].width = Cm(4), Cm(12)
        cells[0].text, cells[1].text = key, clean_text(value)
        cells[0].paragraphs[0].runs[0].bold = True
    doc.add_paragraph()

    headers = ["No", "Page", "Reviewer", "Type", "Status", "Comment Detail", "Date"]
    widths = [1.1, 1.3, 3.2, 2.6, 2.2, 12.0, 3.0]
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    table.autofit = False
    head = table.rows[0]
    _repeat_header(head)
    for i, text in enumerate(headers):
        cell = head.cells[i]
        cell.width = Cm(widths[i])
        cell.text = text
        _shade(cell, BRAND_HEX)
        para = cell.paragraphs[0]
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = para.runs[0]
        run.bold = True
        run.font.size = Pt(9)
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for c in comments:
        row = table.add_row()
        _no_split(row)
        detail = clean_text(c.content)
        if c.excerpt:
            detail = f"“{clean_text(c.excerpt)}”\n{detail}"
        if c.is_reply:
            detail = f"↳ Reply to #{c.reply_to}: {detail}"
        values = [str(c.no), str(c.page), clean_text(c.author), clean_text(c.kind),
                  c.status if c.status != "None" else "", detail, c.date_text]
        for i, value in enumerate(values):
            cell = row.cells[i]
            cell.width = Cm(widths[i])
            cell.text = value
            if c.is_reply:
                _shade(cell, "F2F7FC")
            for para in cell.paragraphs:
                if i in (0, 1, 4):
                    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                for run in para.runs:
                    run.font.size = Pt(9)

    doc.core_properties.title = "PDF Comment Inspection Report"
    doc.core_properties.author = current_user()
    doc.core_properties.comments = f"{APP_NAME} {__version__}"
    doc.save(path)
