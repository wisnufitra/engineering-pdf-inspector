# Engineering Document Inspector

Desktop tool that extracts every review comment from an engineering PDF (P&ID, loop drawings,
wiring diagrams ...) into a searchable dashboard and exports it as a formal report.
Built for the Engineering Department at **PT Yokogawa Indonesia**.

## Features

- **Deep scan** of all annotations: sticky notes, free text, highlights, underlines, strike-outs, shapes, stamps.
- **Reply threads & review status** (Accepted / Rejected / Completed ...) grouped under the parent comment.
- **Marked text**: shows the text under a highlight/underline/strike-out.
- **Filter & sort** by keyword, reviewer, type, status, page range (`1-3, 7`), "comments only".
- **Detail panel** with page preview and the selected comment outlined in red.
- **Reports**: Excel (log + summary sheet), Word (formal landscape report), CSV. Export all or only the current filter.
- Password-protected PDFs, drag & drop, recent files, Light / Dark / System theme.

Shortcuts: `Ctrl+O` open · `Ctrl+F` search · `Esc` clear filters · double-click or `Ctrl+C` copy comment.

## Run from source

Requires Python 3.10+.

```bash
git clone https://github.com/wisnufitra/engineering-pdf-inspector.git
cd engineering-pdf-inspector
pip install -r requirements.txt
python main.py
```

## Tests

```bash
pip install -r requirements-dev.txt
python -m pytest
```

## Build the Windows executable

```bash
pip install -r requirements-dev.txt
pyinstaller YokogawaInspector.spec --noconfirm
# result: dist/YokogawaInspector.exe
```

## Project layout

```
main.py                 entry point
inspector/
  scanner.py            PDF annotation extraction (no GUI imports)
  analysis.py           statistics, filtering, sorting
  exporters.py          Excel / Word / CSV
  settings.py           theme + recent files (stored in %APPDATA%)
  ui/                   CustomTkinter interface
assets/                 logo
tests/                  pytest suite
```


## Benchmark

`tools/benchmark_gui.py` drives the real application window over a folder of PDFs and records the time of each step
(open and scan, preview, filter, three exports). The result file holds anonymous ids and numbers only.

```bash
python tools/benchmark_gui.py "path/to/pdf/folder" --out results.csv --repeats 3
```

## Privacy

All processing is local. The tool has no network component, and exports are written only where you choose.

## License and citation

Released under the [MIT License](LICENSE). Citation details are in [CITATION.cff](CITATION.cff).
Third-party logos in `assets/` belong to their owners and are not covered by the license.

## Author

**Wisnu Fitra Rachman** - Electronics Instrumentation student, Politeknik Teknologi Nuklir Indonesia;
intern at PT Yokogawa Indonesia (Project Engineer Division).

*Disclaimer: developed for internal productivity enhancement and educational purposes.*
