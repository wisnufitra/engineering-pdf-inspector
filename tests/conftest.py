import sys
from pathlib import Path

import pymupdf
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))


@pytest.fixture
def sample_pdf(tmp_path):
    """3-page PDF with notes, a highlight with marked text, a reply and a state."""
    doc = pymupdf.open()
    for _ in range(3):
        doc.new_page()
    p1, p2 = doc[0], doc[1]
    p1.insert_text((72, 100), "Pump P-101 discharge line", fontsize=12)
    p2.insert_text((72, 100), "Second page", fontsize=12)

    # page 1: lower note first, then upper note -> must be sorted top to bottom
    low = p1.add_text_annot((300, 400), "Lower note")
    low.set_info(title="Budi", subject="Sticky Note",
                 creationDate="D:20240102101500+07'00'")
    low.update()
    up = p1.add_text_annot((300, 120), "Upper note")
    up.set_info(title="Sari", subject="Sticky Note",
                creationDate="D:20240103090000Z")
    up.update()

    # highlight over the inserted text, with a comment
    hits = p1.search_for("Pump P-101")
    hl = p1.add_highlight_annot(hits)
    hl.set_info(title="Budi", content="Check tag number", subject="Highlight")
    hl.update()

    # reply to "Upper note" + review state on it
    reply = p1.add_text_annot((320, 130), "Agreed, fixing")
    reply.set_info(title="Andi")
    reply.update()
    doc.xref_set_key(reply.xref, "IRT", f"{up.xref} 0 R")
    state = p1.add_text_annot((330, 140), "")
    state.set_info(title="Andi")
    state.update()
    doc.xref_set_key(state.xref, "IRT", f"{up.xref} 0 R")
    doc.xref_set_key(state.xref, "State", "(Accepted)")

    # page 2: a free text annotation and a markup without text
    ft = p2.add_freetext_annot(pymupdf.Rect(100, 200, 300, 250), "Free text remark")
    ft.set_info(title="Sari")
    ft.update()
    sq = p2.add_rect_annot(pymupdf.Rect(50, 300, 120, 340))
    sq.set_info(title="Sari", subject="Rectangle")
    sq.update()

    out = tmp_path / "sample.pdf"
    doc.save(out)
    doc.close()
    return str(out)


@pytest.fixture
def encrypted_pdf(tmp_path):
    doc = pymupdf.open()
    page = doc.new_page()
    note = page.add_text_annot((100, 100), "secret note")
    note.set_info(title="Budi")
    note.update()
    out = tmp_path / "locked.pdf"
    doc.save(out, encryption=pymupdf.PDF_ENCRYPT_AES_256,
             owner_pw="owner", user_pw="letmein")
    doc.close()
    return str(out)


@pytest.fixture
def empty_pdf(tmp_path):
    doc = pymupdf.open()
    doc.new_page()
    out = tmp_path / "empty.pdf"
    doc.save(out)
    doc.close()
    return str(out)
