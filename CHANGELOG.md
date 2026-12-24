# Changelog

## 2.0.1
**Security**
- CSV export now also neutralises formula prefixes that follow a separator (`;`, `,`, tab, newline, `|`) inside a value, and quotes every field. The check is a single linear pass (no regex), and text is capped at 32,000 characters per cell (Excel allows 32,767). Unicode spaces, zero-width characters and full-width `= + - @` are treated like ASCII ones.

## 2.0.0
Complete rewrite on a tested, modular foundation.

**Fixed**
- GUI was updated from a worker thread (random freezes/crashes); scanning now reports through a queue.
- Popup, Link and form-widget annotations are filtered explicitly in the scanner, so the result no longer depends on
  which annotation types a given PyMuPDF release happens to yield from `page.annots()`.
- Excel export crashed on comments containing control characters.
- List was capped at 100 rows; it now shows every comment (virtualised `Treeview`).
- `os.getlogin()` could raise in some sessions; replaced with a safe fallback.
- Password-protected PDFs are now supported instead of failing generically.

**Added**
- Reply threads and review status (Accepted/Rejected/Completed...), shown under their parent.
- Marked text excerpt for highlight / underline / strike-out annotations.
- Filters: reviewer, type, status, page ranges (`1-3, 7`), "comments only", plus sorting.
- Detail panel with page preview that outlines the selected comment.
- Drag & drop, recent files, cancel button, keyboard shortcuts, Light/Dark/System theme.
- CSV export, Excel summary sheet, Word report with repeating header, page numbers and column widths.
- Export only the current filter.
- Automated test suite (`pytest`).

**Changed**
- Code split into `inspector/` package (scanner, analysis, exporters, UI); entry point is `main.py`.
- UI is English only. `pandas` dependency removed.
