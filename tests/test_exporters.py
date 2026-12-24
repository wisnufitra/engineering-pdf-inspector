import re
import csv

from docx import Document
from openpyxl import load_workbook

from inspector.exporters import clean_text, export_csv, export_excel, export_word
from inspector.models import Comment
from inspector.scanner import scan_pdf


def test_clean_text_strips_control_chars():
    assert clean_text("a\x00b\x0bc\nd\te") == "abc\nd\te"


def test_excel_export(sample_pdf, tmp_path):
    result = scan_pdf(sample_pdf)
    evil = Comment(no=99, page=1, author="X\x01", kind="Note", content="bad\x00char")
    out = tmp_path / "r.xlsx"
    export_excel(result, result.comments + [evil], str(out))
    wb = load_workbook(out)
    assert wb.sheetnames == ["Review Log", "Summary"]
    ws = wb["Review Log"]
    assert ws.max_row == len(result.comments) + 2
    assert ws.freeze_panes == "A2"
    assert ws.cell(row=ws.max_row, column=6).value == "badchar"


def test_word_export(sample_pdf, tmp_path):
    result = scan_pdf(sample_pdf)
    out = tmp_path / "r.docx"
    export_word(result, result.comments, str(out))
    doc = Document(out)
    table = doc.tables[1]
    assert len(table.rows) == len(result.comments) + 1
    assert any("Reply to" in r.cells[5].text for r in table.rows)


def test_csv_export(sample_pdf, tmp_path):
    result = scan_pdf(sample_pdf)
    out = tmp_path / "r.csv"
    export_csv(result.comments, str(out))
    with open(out, encoding="utf-8-sig", newline="") as fh:
        rows = list(csv.reader(fh))
    assert rows[0][0] == "No" and len(rows) == len(result.comments) + 1


def test_formula_injection_is_neutralised(tmp_path):
    from inspector.models import ScanResult
    evil = Comment(no=1, page=1, author="=HYPERLINK(\"http://x\")", kind="Note",
                   content="=cmd|' /C calc'!A0")
    result = ScanResult(path="x.pdf", page_count=1, comments=[evil])
    xlsx, csv_path = tmp_path / "e.xlsx", tmp_path / "e.csv"
    export_excel(result, [evil], str(xlsx))
    export_csv([evil], str(csv_path))
    cell = load_workbook(xlsx)["Review Log"].cell(row=2, column=6)
    assert cell.data_type == "s" and cell.value.startswith("=")
    with open(csv_path, encoding="utf-8-sig", newline="") as fh:
        row = list(csv.reader(fh))[1]
    assert row[5].startswith("'=") and row[2].startswith("'=")


def test_csv_separator_cannot_start_a_formula_cell():
    from inspector.exporters import _csv_safe
    for raw in ("ok;=cmd|' /C calc'!A0", "a,=1+1", "x\t=SUM(A1)", "line\n@HYPERLINK(1)", "plain text", "5 - 3"):
        out = _csv_safe(raw)
        for part in re.split(r"[;,\t\r\n|]", out):
            assert not part.lstrip().startswith(("=", "+", "@")) or part.lstrip().startswith("'"), (raw, out)
    assert _csv_safe("plain text") == "plain text"
