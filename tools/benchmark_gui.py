"""Unattended end-to-end benchmark that drives the real application window.

For every PDF it performs, with the real GUI code paths and in this order:
  open + scan + fill the table  ->  select first row (page preview)  ->  apply a filter
  ->  export Excel  ->  export Word  ->  export CSV  ->  close document
and records the wall-clock time of each step.

Privacy: the CSV only holds anonymous ids (D001...) and numbers - no file names, no comment text.
Exports are written to a temporary folder and deleted immediately after each document.

Resumable: re-run the same command and finished documents are skipped.
Start it, leave the laptop alone (sleep is blocked while it runs).

Example:
    python tools/benchmark_gui.py "C:/path/to/PDF folder" --out results.csv --repeats 3
    python tools/benchmark_gui.py "C:/path/to/PDF folder" --out results.csv --map private_map.json --exclude D082
"""
from __future__ import annotations

import argparse
import csv
import ctypes
import gc
import json
import os
import shutil
import statistics
import sys
import tempfile
import time
import traceback
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

FIELDS = ["id", "status", "pages", "size_mb", "comments", "repeats", "t_open_scan_s", "t_preview_s",
          "t_filter_s", "t_xlsx_s", "t_docx_s", "t_csv_s", "t_total_s", "manual_opt_min", "manual_typ_min",
          "manual_cons_min", "rss_mb", "note"]
# Manual-effort model: minutes = overhead + per_comment * N  (an empty document still costs 0.26 min to check).
# Calibrated on the author's experience; replace with stopwatch data when available.
# Fitted to nine documents of retrospective clean-time records (lower 95% limit, fit, upper 95% limit); see the paper.
MANUAL_MODEL = {"manual_opt_min": (0.0, 0.89), "manual_typ_min": (18.0, 1.045), "manual_cons_min": (39.5, 1.20)}


def manual_estimates(n_comments: int) -> dict:
    return {k: round(a + b * n_comments if n_comments else 0.26, 1) for k, (a, b) in MANUAL_MODEL.items()}


def summarise(csv_path: Path, wall_seconds: float | None = None) -> str:
    """Totals over every finished document in the CSV."""
    with open(csv_path, encoding="utf-8", newline="") as fh:
        rows = [r for r in csv.DictReader(fh) if r["status"] == "ok"]
    if not rows:
        return "No successful documents yet."
    app_s = sum(float(r["t_total_s"]) for r in rows)
    scan_s = sum(float(r["t_open_scan_s"]) for r in rows)
    comments = sum(int(r["comments"]) for r in rows)
    pages = sum(int(r["pages"]) for r in rows)
    lines = [f"Documents: {len(rows)}   pages: {pages}   comments: {comments}",
             f"Application time (open+scan+preview+filter+3 exports): {app_s / 60:.1f} min "
             f"(scan only: {scan_s / 60:.1f} min, median {statistics.median(float(r['t_open_scan_s']) for r in rows):.2f} s/doc)"]
    for key, label in (("manual_opt_min", "lower 95% limit"), ("manual_typ_min", "fitted"), ("manual_cons_min", "upper 95% limit")):
        total = sum(float(r[key]) for r in rows)
        lines.append(f"Estimated manual, {label:12s}: {total / 60:7.1f} h   -> {total * 60 / app_s:6.0f}x slower than the app")
    if wall_seconds:
        lines.append(f"Wall-clock time of this run: {wall_seconds / 60:.1f} min")
    return "\n".join(lines)
ES_CONTINUOUS, ES_SYSTEM_REQUIRED, ES_DISPLAY_REQUIRED = 0x80000000, 0x1, 0x2


def keep_awake(on: bool) -> None:
    if os.name == "nt":
        flags = ES_CONTINUOUS | ((ES_SYSTEM_REQUIRED | ES_DISPLAY_REQUIRED) if on else 0)
        ctypes.windll.kernel32.SetThreadExecutionState(flags)


def collect_pdfs(root: Path, mapping: str | None, exclude: set[str]) -> dict[str, str]:
    if mapping:
        items = json.loads(Path(mapping).read_text(encoding="utf-8"))
        return {k: v for k, v in items.items() if k not in exclude}
    pdfs = sorted(str(p) for p in root.rglob("*.pdf") if p.parent != root)   # skip loose files in the root
    return {f"D{i:03d}": p for i, p in enumerate(pdfs, 1) if f"D{i:03d}" not in exclude}


def pump(app, until, timeout: float) -> bool:
    end = time.perf_counter() + timeout
    while time.perf_counter() < end:
        app.update()
        if until():
            return True
        time.sleep(0.005)
    return False


def rss_mb() -> str:
    try:
        import psutil
        return f"{psutil.Process().memory_info().rss / 1e6:.0f}"
    except Exception:
        return ""


def run_once(app, path: str, tmp: Path, timeout: float) -> dict:
    """One full pass over a document. Returns step timings (seconds) and facts."""
    out = {}
    t_start = time.perf_counter()

    t0 = time.perf_counter()
    app.load_pdf(path)
    ok = pump(app, lambda: app.result is not None and not app._scanning, timeout)
    if not ok or app.result is None:
        raise RuntimeError("scan did not finish (timeout, password or unreadable PDF)")
    out["t_open_scan_s"] = time.perf_counter() - t0
    out["pages"] = app.result.page_count
    out["comments"] = len(app.result.comments)

    if app.result.comments:
        # page preview of the first comment
        first = app.tree.get_children()[0]
        t0 = time.perf_counter()
        app.tree.selection_set(first)
        app.tree.event_generate("<<TreeviewSelect>>")
        pump(app, lambda: app._preview_image is not None, 60)
        out["t_preview_s"] = time.perf_counter() - t0

        # filter: page 1 only
        t0 = time.perf_counter()
        app.entry_pages.insert(0, "1")
        app._apply_filters()
        app.update()
        out["t_filter_s"] = time.perf_counter() - t0
        app.clear_filters()
        app.update()

        for kind, key, ext in (("excel", "t_xlsx_s", ".xlsx"), ("word", "t_docx_s", ".docx"), ("csv", "t_csv_s", ".csv")):
            target = tmp / f"export{ext}"
            app._bench_target = str(target)
            t0 = time.perf_counter()
            app.export(kind)
            app.update()
            out[key] = time.perf_counter() - t0
            if not target.exists() or target.stat().st_size == 0:
                raise RuntimeError(f"{kind} export produced no file")
            target.unlink()

    app.close_document()
    app.update()
    out["t_total_s"] = time.perf_counter() - t_start
    return out


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("root", help="folder containing the PDFs (searched recursively)")
    ap.add_argument("--out", default="gui_benchmark.csv")
    ap.add_argument("--repeats", type=int, default=3, help="passes per document; the median is recorded")
    ap.add_argument("--limit", type=int, default=0, help="only the first N documents (for a quick trial)")
    ap.add_argument("--timeout", type=float, default=600, help="seconds allowed for one scan")
    ap.add_argument("--map", help="JSON {id: path} to reuse existing anonymous ids")
    ap.add_argument("--summary-only", action="store_true", help="just print totals of an existing --out CSV")
    ap.add_argument("--exclude", nargs="*", default=[], help="ids to skip")
    args = ap.parse_args()

    if args.summary_only:
        print(summarise(Path(args.out)))
        return 0
    docs = collect_pdfs(Path(args.root), args.map, set(args.exclude))
    out_path = Path(args.out)
    done = set()
    if out_path.exists():
        with open(out_path, encoding="utf-8", newline="") as fh:
            done = {row["id"] for row in csv.DictReader(fh)}
    todo = [(k, v) for k, v in docs.items() if k not in done]
    if args.limit:
        todo = todo[: args.limit]
    print(f"{len(docs)} documents, {len(done)} already done, {len(todo)} to run. Do not touch the laptop.")

    import inspector.ui.app as app_module
    from inspector.settings import Settings
    from tkinter import filedialog, messagebox

    tmp = Path(tempfile.mkdtemp(prefix="insp_bench_"))
    notes: list[str] = []
    # Replace the native dialogs so nothing waits for a human; exports go to `tmp`.
    filedialog.asksaveasfilename = lambda **kw: app._bench_target
    messagebox.askyesno = lambda *a, **k: False                      # "open the file now?" -> no
    messagebox.showinfo = lambda *a, **k: None
    messagebox.showwarning = lambda *a, **k: notes.append("warning")
    messagebox.showerror = lambda *a, **k: notes.append("error-dialog")
    app_module.ask_password = lambda *a, **k: (notes.append("password") or None)

    keep_awake(True)
    app = app_module.InspectorApp(Settings(tmp / "settings.json"))
    app._bench_target = ""
    app.attributes("-topmost", True)
    app.update()

    new_file = not out_path.exists()
    fh = open(out_path, "a", encoding="utf-8", newline="")
    writer = csv.DictWriter(fh, fieldnames=FIELDS)
    if new_file:
        writer.writeheader()
        fh.flush()

    started = time.perf_counter()
    try:
        for n, (doc_id, path) in enumerate(todo, 1):
            row = {"id": doc_id, "repeats": args.repeats, "size_mb": round(os.path.getsize(path) / 1e6, 2)}
            passes, notes[:] = [], []
            try:
                for _ in range(args.repeats):
                    passes.append(run_once(app, path, tmp, args.timeout))
                    gc.collect()
                for key in ("t_open_scan_s", "t_preview_s", "t_filter_s", "t_xlsx_s", "t_docx_s", "t_csv_s", "t_total_s"):
                    vals = [p[key] for p in passes if key in p]
                    if vals:
                        row[key] = round(statistics.median(vals), 3)
                row["pages"], row["comments"] = passes[0]["pages"], passes[0]["comments"]
                row["status"] = "ok"
            except KeyboardInterrupt:
                raise
            except Exception as exc:                                 # never stop the whole run for one file
                row["status"] = "fail"
                row["note"] = type(exc).__name__ + (":" + ",".join(sorted(set(notes))) if notes else "")
                try:
                    app.close_document()
                    app._scanning = False
                except Exception:
                    pass
                traceback.print_exc(file=sys.stderr)
            if row["status"] == "ok":
                row.update(manual_estimates(row["comments"]))
            row["rss_mb"] = rss_mb()
            writer.writerow(row)
            fh.flush()
            elapsed = time.perf_counter() - started
            eta = elapsed / n * (len(todo) - n)
            print(f"[{n}/{len(todo)}] {doc_id} {row['status']:4s} comments={row.get('comments', '-')} "
                  f"scan={row.get('t_open_scan_s', '-')}s  elapsed {elapsed / 60:.1f} min, ~{eta / 60:.1f} min left", flush=True)
    except KeyboardInterrupt:
        print("Stopped by user - progress is saved; run the same command to resume.")
    finally:
        fh.close()
        keep_awake(False)
        try:
            app.destroy()
        except Exception:
            pass
        shutil.rmtree(tmp, ignore_errors=True)
    print("\n=== SUMMARY ===")
    print(summarise(out_path, time.perf_counter() - started))
    print(f"Results: {out_path.resolve()}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
