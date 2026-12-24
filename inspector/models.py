"""Plain data structures shared by the scanner, analysis, exporters and UI."""
from __future__ import annotations

from dataclasses import dataclass, field
from datetime import datetime
from typing import List, Optional, Tuple

STATUS_NONE = "None"
STATUS_LABELS = {
    "None": "None",
    "Accepted": "Accepted",
    "Rejected": "Rejected",
    "Cancelled": "Cancelled",
    "Completed": "Completed",
    "Marked": "Marked",
    "Unmarked": "Unmarked",
}


@dataclass
class Comment:
    """One PDF annotation (or a reply to one)."""

    no: int                      # 1-based running number in the review log
    page: int                    # 1-based page number
    author: str
    kind: str                    # annotation subject / type name, e.g. "Highlight"
    content: str
    created: Optional[datetime] = None
    modified: Optional[datetime] = None
    status: str = STATUS_NONE    # review state set by the reader (Accepted, ...)
    excerpt: str = ""            # text underneath a highlight/underline/strike-out
    reply_to: Optional[int] = None   # `no` of the parent comment, if this is a reply
    rect: Optional[Tuple[float, float, float, float]] = None  # x0, y0, x1, y1 (PDF pt)
    xref: int = 0
    has_text: bool = True        # False for pure graphics (no typed comment)

    @property
    def is_reply(self) -> bool:
        return self.reply_to is not None

    @property
    def date_text(self) -> str:
        when = self.modified or self.created
        return when.strftime("%d/%m/%Y %H:%M") if when else "-"


@dataclass
class ScanResult:
    path: str
    page_count: int
    comments: List[Comment] = field(default_factory=list)
    title: str = ""
    cancelled: bool = False

    @property
    def filename(self) -> str:
        import os

        return os.path.basename(self.path)


@dataclass
class Stats:
    total: int = 0
    replies: int = 0
    reviewers: int = 0
    top_reviewer: str = "-"
    top_reviewer_count: int = 0
    busiest_page: Optional[int] = None
    busiest_page_count: int = 0
    pages_with_comments: int = 0
