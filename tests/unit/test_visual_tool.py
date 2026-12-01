"""The visual regression tool must see a real change and ignore an identical page."""
import sys
from pathlib import Path

import pymupdf

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "tools"))
import visual_check  # noqa: E402


def _pdf(path, text, extra=None):
    with pymupdf.open() as d:
        page = d.new_page(width=595, height=842)
        page.insert_text((72, 100), text, fontsize=12)
        if extra:
            page.draw_rect(pymupdf.Rect(100, 300, 400, 500), fill=(0, 0, 0))
        d.save(path)
    return visual_check.render(path)[0]


def test_changed_ratio(tmp_path):
    a = _pdf(tmp_path / "a.pdf", "Place Name  Percentage  Title")
    same = _pdf(tmp_path / "b.pdf", "Place Name  Percentage  Title")
    moved = _pdf(tmp_path / "c.pdf", "Place Name  Percentage  Title", extra=True)
    assert visual_check.changed_ratio(a, same) == 0.0
    assert visual_check.changed_ratio(a, moved) > 0.05          # a block of changed content
