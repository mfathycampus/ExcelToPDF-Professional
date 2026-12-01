"""Visual regression check: compare the PDFs the program produces today with reference images.

    python tools/visual_check.py baseline   # convert every fixture, store page images as references
    python tools/visual_check.py compare    # convert again, compare, write build/visual_report/index.html

References live in tests/visual/baseline/<engine>/ (not in git: fonts and engine versions differ
between machines, so references are made and compared on the same build machine).
A page differs when more than --threshold of its pixels change visibly; the page count must match.
Exit code: 0 same, 1 differences, 2 no references yet.
"""
from __future__ import annotations

import argparse
import html
import os
import shutil
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))
sys.path.insert(0, str(ROOT / "tools"))

import pymupdf  # noqa: E402

BASE = ROOT / "tests" / "visual" / "baseline"
REPORT = ROOT / "build" / "visual_report"
DPI = 50
PIXEL_DELTA = 48          # grey-level change that counts as visible


def render(pdf: Path) -> list[pymupdf.Pixmap]:
    with pymupdf.open(pdf) as doc:
        return [p.get_pixmap(dpi=DPI, colorspace=pymupdf.csGRAY) for p in doc]


def changed_ratio(a: pymupdf.Pixmap, b: pymupdf.Pixmap) -> float:
    if (a.width, a.height) != (b.width, b.height):
        return 1.0
    sa, sb = a.samples, b.samples
    try:
        import numpy as np
        da = np.frombuffer(sa, dtype=np.uint8).astype(np.int16)
        db = np.frombuffer(sb, dtype=np.uint8).astype(np.int16)
        return float((abs(da - db) > PIXEL_DELTA).mean())
    except ImportError:
        diff = sum(1 for x, y in zip(sa, sb) if abs(x - y) > PIXEL_DELTA)
        return diff / max(1, len(sa))


def convert_all(engine: str, out: Path) -> dict[str, Path]:
    import make_fixtures
    from x2p.models import JobOptions
    from x2p.pipeline import Converter
    fx = out / "fixtures"
    paths = make_fixtures.build(fx)
    pdfs = {}
    for src in paths:
        pdf = out / f"{src.stem}.pdf"
        opts = JobOptions(engine=engine, doc_title=src.stem, allow_failed_output=True)
        try:
            Converter().convert(src, pdf, opts, overwrite=True)
        except Exception as exc:  # noqa: BLE001 - a fixture that is rejected has no pages
            print(f"  {src.name}: {type(exc).__name__}")
        if pdf.exists():
            pdfs[src.stem] = pdf
    return pdfs


def engines() -> list[str]:
    from x2p.engines import engine_status
    return [n for n, ok in engine_status().items() if ok]


def baseline(args) -> int:
    for engine in args.engines or engines():
        target = BASE / engine
        shutil.rmtree(target, ignore_errors=True)
        target.mkdir(parents=True)
        with tempfile.TemporaryDirectory() as tmp:
            for name, pdf in convert_all(engine, Path(tmp)).items():
                for i, pix in enumerate(render(pdf)):
                    pix.save(str(target / f"{name}_p{i + 1:03d}.png"))
        print(f"{engine}: references in {target}")
    return 0


def compare(args) -> int:
    if not BASE.exists():
        print("no references: run `python tools/visual_check.py baseline` first")
        return 2
    shutil.rmtree(REPORT, ignore_errors=True)
    REPORT.mkdir(parents=True)
    rows, failed = [], 0
    for engine in args.engines or engines():
        ref_dir = BASE / engine
        if not ref_dir.exists():
            continue
        with tempfile.TemporaryDirectory() as tmp:
            pdfs = convert_all(engine, Path(tmp))
            names = sorted({p.name.rsplit("_p", 1)[0] for p in ref_dir.glob("*.png")} | set(pdfs))
            for name in names:
                refs = sorted(ref_dir.glob(f"{name}_p*.png"))
                pages = render(pdfs[name]) if name in pdfs else []
                if len(refs) != len(pages):
                    failed += 1
                    rows.append((engine, name, "-", f"pages {len(refs)} -> {len(pages)}", None, None))
                    continue
                for i, (ref, pix) in enumerate(zip(refs, pages), 1):
                    r = changed_ratio(pymupdf.Pixmap(str(ref)), pix)
                    if r > args.threshold:
                        failed += 1
                        new = REPORT / f"{engine}_{name}_p{i:03d}_new.png"
                        old = REPORT / f"{engine}_{name}_p{i:03d}_ref.png"
                        pix.save(str(new))
                        shutil.copy(ref, old)
                        rows.append((engine, name, i, f"{r:.2%} changed", old.name, new.name))
    page = ["<!doctype html><meta charset=utf-8><title>Visual check</title>",
            "<style>body{font:14px system-ui;margin:16px}img{max-width:45vw;border:1px solid #ccc}"
            "td{vertical-align:top;padding:6px}</style>",
            f"<h1>Visual check: {'no differences' if not rows else f'{failed} difference(s)'}</h1><table>"]
    for engine, name, pg, what, old, new in rows:
        imgs = f"<td><img src='{old}'></td><td><img src='{new}'></td>" if old else "<td></td><td></td>"
        page.append(f"<tr><td>{html.escape(engine)}<br>{html.escape(name)}<br>page {pg}<br>{what}</td>{imgs}</tr>")
    page.append("</table>")
    (REPORT / "index.html").write_text("\n".join(page), encoding="utf-8")
    print(f"{failed} difference(s); report: {REPORT / 'index.html'}")
    return 1 if failed else 0


def main() -> int:
    os.environ.setdefault("X2P_FIXED_DATE", "2000-01-01")   # the page header date must not differ
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("action", choices=["baseline", "compare"])
    ap.add_argument("--engine", dest="engines", action="append", choices=["libreoffice", "excel"])
    ap.add_argument("--threshold", type=float, default=0.004, help="changed-pixel ratio per page (0.4%%)")
    a = ap.parse_args()
    return baseline(a) if a.action == "baseline" else compare(a)


if __name__ == "__main__":
    raise SystemExit(main())
