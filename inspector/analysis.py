"""Statistics, filtering and sorting over a list of comments."""
from __future__ import annotations

from collections import Counter
from dataclasses import dataclass, field
from typing import Iterable, List, Optional, Set

from .models import Comment, Stats

SORT_OPTIONS = ("Document order", "Page", "Reviewer", "Type", "Newest first", "Oldest first")


def compute_stats(comments: Iterable[Comment]) -> Stats:
    items = list(comments)
    stats = Stats(total=len(items))
    if not items:
        return stats
    authors = Counter(c.author for c in items)
    pages = Counter(c.page for c in items)
    stats.replies = sum(1 for c in items if c.is_reply)
    stats.reviewers = len(authors)
    stats.top_reviewer, stats.top_reviewer_count = authors.most_common(1)[0]
    stats.busiest_page, stats.busiest_page_count = pages.most_common(1)[0]
    stats.pages_with_comments = len(pages)
    return stats


@dataclass
class Filters:
    query: str = ""
    author: Optional[str] = None
    kind: Optional[str] = None
    status: Optional[str] = None
    pages: Optional[Set[int]] = None
    only_with_text: bool = False
    sort: str = SORT_OPTIONS[0]

    def is_active(self) -> bool:
        return bool(self.query or self.author or self.kind or self.status
                    or self.pages or self.only_with_text)


def parse_page_filter(text: str, max_page: int = 10 ** 6) -> Optional[Set[int]]:
    """Parse '3, 5-8' into {3,5,6,7,8}. Empty text -> None (no filter).

    Raises ValueError on malformed input.
    """
    text = (text or "").strip()
    if not text:
        return None
    result: Set[int] = set()
    for part in text.replace(";", ",").split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            lo_s, hi_s = (p.strip() for p in part.split("-", 1))
            lo, hi = int(lo_s), int(hi_s)
            if lo > hi:
                lo, hi = hi, lo
            result.update(range(max(lo, 1), min(hi, max_page) + 1))
        else:
            value = int(part)
            if 1 <= value <= max_page:
                result.add(value)
    return result


def _matches(c: Comment, f: Filters, needle: str) -> bool:
    if f.author and c.author != f.author:
        return False
    if f.kind and c.kind != f.kind:
        return False
    if f.status and c.status != f.status:
        return False
    if f.pages is not None and c.page not in f.pages:
        return False
    if f.only_with_text and not c.has_text:
        return False
    if needle:
        haystack = f"{c.content}\n{c.author}\n{c.kind}\n{c.excerpt}\n{c.status}\n{c.page}".lower()
        if needle not in haystack:
            return False
    return True


def apply_filters(comments: Iterable[Comment], f: Filters) -> List[Comment]:
    needle = f.query.strip().lower()
    result = [c for c in comments if _matches(c, f, needle)]
    return sort_comments(result, f.sort)


def sort_comments(comments: List[Comment], mode: str) -> List[Comment]:
    from datetime import datetime

    low = datetime.min
    if mode == "Page":
        return sorted(comments, key=lambda c: (c.page, c.no))
    if mode == "Reviewer":
        return sorted(comments, key=lambda c: (c.author.lower(), c.no))
    if mode == "Type":
        return sorted(comments, key=lambda c: (c.kind.lower(), c.no))
    if mode == "Newest first":
        return sorted(comments, key=lambda c: (c.modified or c.created or low), reverse=True)
    if mode == "Oldest first":
        return sorted(comments, key=lambda c: (c.modified or c.created or low))
    return sorted(comments, key=lambda c: c.no)


def distinct(comments: Iterable[Comment], attr: str) -> List[str]:
    return sorted({getattr(c, attr) for c in comments}, key=str.lower)
