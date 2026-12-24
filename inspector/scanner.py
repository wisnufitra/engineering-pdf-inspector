"""PDF annotation scanner.

Pure logic (no GUI imports) so it can be tested and reused from scripts.
"""
from __future__ import annotations

import re
import warnings
from datetime import datetime, timedelta, timezone
from typing import Callable, Dict, List, Optional

import pymupdf

from .models import STATUS_NONE, Comment, ScanResult

# PyMuPDF annotation type ids that never carry review information.
SKIP_TYPES = {
    pymupdf.PDF_ANNOT_LINK,
    pymupdf.PDF_ANNOT_POPUP,
    pymupdf.PDF_ANNOT_WIDGET,
}
TEXT_MARKUP_TYPES = {
    pymupdf.PDF_ANNOT_HIGHLIGHT,
    pymupdf.PDF_ANNOT_UNDERLINE,
    pymupdf.PDF_ANNOT_SQUIGGLY,
    pymupdf.PDF_ANNOT_STRIKE_OUT,
}
MAX_EXCERPT = 500

ProgressCallback = Callable[[int, int], None]


class PDFScanError(Exception):
    """The PDF could not be opened or read."""


class PasswordRequired(PDFScanError):
    """The PDF is encrypted and needs a (correct) password."""


_DATE_RE = re.compile(
    r"^(?:D:)?(\d{4})(\d{2})?(\d{2})?(\d{2})?(\d{2})?(\d{2})?"
    r"(?:([Zz+\-])(?:(\d{2})'?(?:(\d{2})'?)?)?)?"
)


def parse_pdf_date(value: Optional[str]) -> Optional[datetime]:
    """Parse a PDF date string (``D:YYYYMMDDHHmmSS+HH'mm'``) into a datetime."""
    if not value:
        return None
    match = _DATE_RE.match(value.strip())
    if not match:
        return None
    year, month, day, hour, minute, second, sign, tz_h, tz_m = match.groups()
    try:
        parsed = datetime(
            int(year), int(month or 1), int(day or 1),
            int(hour or 0), int(minute or 0), int(second or 0),
        )
    except ValueError:
        return None
    if sign in ("+", "-"):
        offset = timedelta(hours=int(tz_h or 0), minutes=int(tz_m or 0))
        tz = timezone(offset if sign == "+" else -offset)
        parsed = parsed.replace(tzinfo=tz)
    elif sign in ("Z", "z"):
        parsed = parsed.replace(tzinfo=timezone.utc)
    # Display in the author's local clock time: drop tzinfo, keep wall clock.
    return parsed.replace(tzinfo=None)


def _key_value(doc: "pymupdf.Document", xref: int, key: str) -> tuple[str, str]:
    try:
        return doc.xref_get_key(xref, key)
    except Exception:
        return ("null", "null")


def _reply_target(doc, xref: int) -> Optional[int]:
    """xref of the annotation this one replies to (the /IRT entry), if any."""
    kind, value = _key_value(doc, xref, "IRT")
    if kind == "xref":
        try:
            return int(value.split()[0])
        except (ValueError, IndexError):
            return None
    return None


def _review_state(doc, xref: int) -> Optional[str]:
    kind, value = _key_value(doc, xref, "State")
    if kind in ("string", "name") and value:
        return value.strip("()/ ") or None
    return None


OVERLAP_MIN = 0.05  # a word belongs to a markup when >= 5 % of its area lies under it (whole words only)


def _words_in_rect(words, rect) -> str:
    """Words (from a cached ``page.get_text("words")``) that lie under ``rect``."""
    picked = []
    for w in words:
        width, height = w[2] - w[0], w[3] - w[1]
        if width <= 0 or height <= 0:
            continue
        ix = min(w[2], rect.x1) - max(w[0], rect.x0)
        iy = min(w[3], rect.y1) - max(w[1], rect.y0)
        if ix > 0 and iy > 0 and (ix * iy) / (width * height) >= OVERLAP_MIN:
            picked.append(w)
    picked.sort(key=lambda w: (w[5], w[6], w[7]))          # block, line, word number = reading order
    return " ".join(w[4] for w in picked)


def _marked_text(words, annot) -> str:
    """Text underneath a highlight / underline / strike-out annotation."""
    try:
        verts = annot.vertices or []
        pieces: List[str] = []
        for i in range(0, len(verts) - 3, 4):
            text = _words_in_rect(words, pymupdf.Quad(verts[i:i + 4]).rect)
            if text:
                pieces.append(text)
        excerpt = " ".join(pieces)
    except Exception:
        return ""
    if len(excerpt) > MAX_EXCERPT:
        excerpt = excerpt[: MAX_EXCERPT - 1] + "…"
    return excerpt


def _content_of(page, annot, info: Dict[str, str]) -> str:
    content = (info.get("content") or "").strip()
    if content:
        return content
    popup_xref = getattr(annot, "popup_xref", 0)
    if popup_xref:
        try:
            popup = page.load_annot(popup_xref)
            if popup is not None:
                content = (popup.info.get("content") or "").strip()
        except Exception:
            content = ""
    if not content and annot.type[0] == pymupdf.PDF_ANNOT_FREE_TEXT:
        try:
            content = page.get_textbox(annot.rect).strip()
        except Exception:
            content = ""
    return content


class _Raw:
    """Intermediate record before final numbering."""

    __slots__ = ("comment", "xref", "parent_xref", "sort_key")

    def __init__(self, comment: Comment, xref: int, parent_xref: Optional[int], sort_key):
        self.comment = comment
        self.xref = xref
        self.parent_xref = parent_xref
        self.sort_key = sort_key


def scan_pdf(
    path: str,
    password: Optional[str] = None,
    progress: Optional[ProgressCallback] = None,
    cancel=None,
) -> ScanResult:
    """Extract every review comment from ``path``.

    ``progress(done_pages, total_pages)`` is called after each page.
    ``cancel`` is any object with ``is_set()`` (e.g. ``threading.Event``).
    Replies are placed directly after their parent and review-state
    annotations (Accepted/Rejected/...) are folded into the parent's status.
    """
    try:
        doc = pymupdf.open(path)
    except Exception as exc:
        raise PDFScanError(f"Cannot open this file as a PDF: {exc}") from exc

    try:
        if doc.needs_pass:
            if not password:
                raise PasswordRequired("This PDF is password protected.")
            if not doc.authenticate(password):
                raise PasswordRequired("Incorrect password.")

        total = doc.page_count
        raws: List[_Raw] = []
        states: Dict[int, str] = {}   # parent xref -> latest review state
        cancelled = False

        for page_index in range(total):
            if cancel is not None and cancel.is_set():
                cancelled = True
                break
            page = doc[page_index]
            words_cache: List = []          # page text is extracted once, only if a markup needs it
            for annot in page.annots() or []:
                type_id = annot.type[0]
                if type_id in SKIP_TYPES:
                    continue

                xref = annot.xref
                info = annot.info
                parent = _reply_target(doc, xref)
                state = _review_state(doc, xref)
                content = _content_of(page, annot, info)

                # A pure review-state marker ("Accepted" etc.) has no comment
                # text of its own: fold it into the parent's status.
                if parent is not None and state and not content:
                    states[parent] = state
                    continue

                with warnings.catch_warnings():     # Highlight has no /Rect: benign
                    warnings.simplefilter("ignore")
                    rect = tuple(round(v, 2) for v in annot.rect)
                kind = (info.get("subject") or "").strip() or annot.type[1]
                excerpt = ""
                if type_id in TEXT_MARKUP_TYPES:
                    if not words_cache:
                        words_cache.append(page.get_text("words"))
                    excerpt = _marked_text(words_cache[0], annot)
                has_text = bool(content)
                if not has_text:
                    content = f"[{kind} - no comment text]"

                comment = Comment(
                    no=0,
                    page=page_index + 1,
                    author=(info.get("title") or "").strip() or "Unknown",
                    kind=kind,
                    content=content,
                    created=parse_pdf_date(info.get("creationDate")),
                    modified=parse_pdf_date(info.get("modDate")),
                    status=state or STATUS_NONE,
                    excerpt=excerpt,
                    rect=rect,
                    xref=xref,
                    has_text=has_text,
                )
                # top-to-bottom, then left-to-right (PyMuPDF origin is top-left)
                raws.append(_Raw(comment, xref, parent,
                                 (page_index, round(rect[1], 1), rect[0])))

            if progress is not None:
                progress(page_index + 1, total)

        comments = _order_and_number(raws, states)
        title = (doc.metadata or {}).get("title", "") or ""
        return ScanResult(path=path, page_count=total, comments=comments,
                          title=title, cancelled=cancelled)
    finally:
        doc.close()


def _order_and_number(raws: List[_Raw], states: Dict[int, str]) -> List[Comment]:
    """Sort top-level comments by position, place replies under their parent."""
    by_xref = {r.xref: r for r in raws}
    children: Dict[int, List[_Raw]] = {}
    roots: List[_Raw] = []
    for raw in raws:
        if raw.parent_xref is not None and raw.parent_xref in by_xref \
                and raw.parent_xref != raw.xref:
            children.setdefault(raw.parent_xref, []).append(raw)
        else:
            roots.append(raw)

    roots.sort(key=lambda r: r.sort_key)
    epoch = datetime.min
    ordered: List[Comment] = []
    number_of: Dict[int, int] = {}

    def visit(raw: _Raw, seen: set) -> None:
        if raw.xref in seen:           # defensive: circular /IRT chains
            return
        seen.add(raw.xref)
        comment = raw.comment
        comment.no = len(ordered) + 1
        number_of[raw.xref] = comment.no
        if raw.parent_xref in number_of:
            comment.reply_to = number_of[raw.parent_xref]
        if raw.xref in states and comment.status == STATUS_NONE:
            comment.status = states[raw.xref]
        ordered.append(comment)
        kids = sorted(children.get(raw.xref, []),
                      key=lambda r: (r.comment.created or epoch, r.xref))
        for kid in kids:
            visit(kid, seen)

    seen: set = set()
    for root in roots:
        visit(root, seen)
    # Anything left over belongs to a broken cycle: still list it.
    for raw in raws:
        if raw.xref not in seen:
            visit(raw, seen)
    return ordered
