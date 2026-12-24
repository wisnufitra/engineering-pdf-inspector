import threading
from datetime import datetime

import pytest

from inspector.scanner import PasswordRequired, PDFScanError, parse_pdf_date, scan_pdf


def test_parse_pdf_date_variants():
    assert parse_pdf_date("D:20240102101500+07'00'") == datetime(2024, 1, 2, 10, 15, 0)
    assert parse_pdf_date("D:20240103090000Z") == datetime(2024, 1, 3, 9, 0, 0)
    assert parse_pdf_date("D:2024") == datetime(2024, 1, 1)
    assert parse_pdf_date("") is None
    assert parse_pdf_date("garbage") is None
    assert parse_pdf_date("D:20241345000000") is None


def test_scan_counts_and_order(sample_pdf):
    result = scan_pdf(sample_pdf)
    assert result.page_count == 3
    texts = [c.content for c in result.comments]
    # popups / links never appear, state marker folded into its parent
    assert not any("Popup" in c.kind for c in result.comments)
    assert "Check tag number" in texts
    page1 = [c for c in result.comments if c.page == 1 and not c.is_reply]
    ys = [c.rect[1] for c in page1]
    assert ys == sorted(ys), "top-level comments must read top-to-bottom"
    assert [c.no for c in result.comments] == list(range(1, len(result.comments) + 1))


def test_reply_follows_parent_and_state_is_folded(sample_pdf):
    result = scan_pdf(sample_pdf)
    by_text = {c.content: c for c in result.comments}
    parent = by_text["Upper note"]
    reply = by_text["Agreed, fixing"]
    assert reply.reply_to == parent.no
    assert reply.no == parent.no + 1
    assert parent.status == "Accepted"
    assert len(result.comments) == len({c.xref for c in result.comments})
    assert all(c.content != "" for c in result.comments)


def test_markup_excerpt_and_no_text_placeholder(sample_pdf):
    result = scan_pdf(sample_pdf)
    hl = next(c for c in result.comments if c.content == "Check tag number")
    assert "Pump" in hl.excerpt
    rect = next(c for c in result.comments if c.kind == "Rectangle")
    assert rect.has_text is False
    assert "no comment text" in rect.content


def test_freetext_content(sample_pdf):
    result = scan_pdf(sample_pdf)
    ft = next(c for c in result.comments if "Free text" in c.content)
    assert ft.page == 2 and ft.author == "Sari"


def test_empty_pdf(empty_pdf):
    assert scan_pdf(empty_pdf).comments == []


def test_password_flow(encrypted_pdf):
    with pytest.raises(PasswordRequired):
        scan_pdf(encrypted_pdf)
    with pytest.raises(PasswordRequired):
        scan_pdf(encrypted_pdf, password="wrong")
    result = scan_pdf(encrypted_pdf, password="letmein")
    assert [c.author for c in result.comments] == ["Budi"]


def test_invalid_file(tmp_path):
    bad = tmp_path / "bad.pdf"
    bad.write_bytes(b"not a pdf at all")
    with pytest.raises(PDFScanError):
        scan_pdf(str(bad))


def test_progress_and_cancel(sample_pdf):
    seen = []
    scan_pdf(sample_pdf, progress=lambda d, t: seen.append((d, t)))
    assert seen == [(1, 3), (2, 3), (3, 3)]
    stop = threading.Event()
    stop.set()
    result = scan_pdf(sample_pdf, cancel=stop)
    assert result.cancelled and result.comments == []


def test_markup_excerpt_returns_whole_words_only(tmp_path):
    import pymupdf
    doc = pymupdf.open()
    page = doc.new_page()
    page.insert_text((72, 100), "alpha bravo charlie delta", fontsize=12)
    words = page.get_text("words")
    bravo = next(w for w in words if w[4] == "bravo")
    # highlight covers only the middle of "bravo" - the whole word must still be returned
    rect = pymupdf.Rect(bravo[0] + 3, bravo[1], bravo[2] - 3, bravo[3])
    annot = page.add_highlight_annot(rect)
    annot.set_info(title="T", content="check")
    annot.update()
    path = tmp_path / "w.pdf"
    doc.save(path)
    doc.close()
    assert [c.excerpt for c in scan_pdf(str(path)).comments] == ["bravo"]
