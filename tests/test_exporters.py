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


def test_csv_separator_cannot_start_a_formula_cell(tmp_path):
    import csv, time
    from inspector.exporters import _csv_safe, export_csv
    payloads = ["ok;=cmd|' /C calc'!A0", "a,=1+1", "x\t=SUM(A1)", "line\n@HYPERLINK(1)", 'ok;"=1+1;x', "ok; '=1", "=1+1",
                "  =1", "plain text", "5 - 3"]
    for raw in payloads:
        out = _csv_safe(raw)
        for part in re.split(r"[;,\t\r\n|]", out):
            stripped = part.lstrip(" \"'")
            starts_formula = stripped[:1] in ("=", "+", "@") and not part.lstrip(" \"").startswith("'")
            assert not starts_formula, (raw, out)
    assert _csv_safe("plain text") == "plain text"
    # parse the real file with a ';' delimiter, as a Indonesian-locale spreadsheet would
    from inspector.models import Comment
    c = Comment(no=1, page=1, author="A", kind="Text", content='ok;"=1+1;x', created="", modified="", status="", excerpt="",
                reply_to=None, rect=(0, 0, 1, 1), xref=1, has_text=True)
    path = tmp_path / "x.csv"; export_csv([c], str(path))
    with open(path, encoding="utf-8-sig", newline="") as fh:
        for row in csv.reader(fh, delimiter=";"):
            for cell in row:
                assert not cell.lstrip(' "').startswith(("=", "+", "@")) or cell.lstrip(' "').startswith("'"), cell


def test_csv_safe_is_linear_and_capped():
    import time
    from inspector.exporters import _csv_safe, MAX_CELL_CHARS
    t0 = time.perf_counter()
    _csv_safe("\t" * 200_000 + "x"); _csv_safe("; " * 100_000)
    assert time.perf_counter() - t0 < 2.0
    assert len(_csv_safe("a" * 100_000)) <= MAX_CELL_CHARS + 20


def test_unicode_space_and_invisible_prefixes_are_neutralised():
    from inspector.exporters import _csv_safe
    for raw in ("\u00a0=1+1", "\u3000=1+1", "\u200b=1+1", "\ufeff=cmd", "ok;\u00a0=1", "ok;\u3000@SUM(1)", "\uff1d1+1", "ok;\u200b\"=1"):
        out = _csv_safe(raw)
        assert "'" in out and out.index("'") < max(out.find("="), out.find("@"), out.find("\uff1d"), 0) + 1, (raw, out)
        assert "'=" in out or "'@" in out or "'\uff1d" in out, (raw, out)
