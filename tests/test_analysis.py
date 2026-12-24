import pytest

from inspector.analysis import Filters, apply_filters, compute_stats, parse_page_filter
from inspector.scanner import scan_pdf


@pytest.fixture
def comments(sample_pdf):
    return scan_pdf(sample_pdf).comments


def test_stats(comments):
    s = compute_stats(comments)
    assert s.total == len(comments)
    assert s.replies == 1
    assert s.busiest_page == 1
    assert compute_stats([]).top_reviewer == "-"


def test_filters(comments):
    assert all(c.author == "Sari" for c in apply_filters(comments, Filters(author="Sari")))
    assert all(c.page == 2 for c in apply_filters(comments, Filters(pages={2})))
    assert {c.content for c in apply_filters(comments, Filters(query="TAG NUMBER"))} == {"Check tag number"}
    assert all(c.has_text for c in apply_filters(comments, Filters(only_with_text=True)))
    assert apply_filters(comments, Filters(query="zzz-none")) == []
    # marked text is searchable too
    assert apply_filters(comments, Filters(query="pump p-101"))


def test_sorting(comments):
    by_page = apply_filters(comments, Filters(sort="Page"))
    assert [c.page for c in by_page] == sorted(c.page for c in comments)
    by_name = apply_filters(comments, Filters(sort="Reviewer"))
    names = [c.author.lower() for c in by_name]
    assert names == sorted(names)


def test_parse_page_filter():
    assert parse_page_filter("") is None
    assert parse_page_filter("3, 5-7") == {3, 5, 6, 7}
    assert parse_page_filter("7-5") == {5, 6, 7}
    assert parse_page_filter("1-100", max_page=3) == {1, 2, 3}
    with pytest.raises(ValueError):
        parse_page_filter("abc")
