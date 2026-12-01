"""Microsoft Excel worker (optional engine, Windows only). Standalone; uses pywin32.

Usage: python excel_worker.py job.json result.json

Safety: a private Excel instance (DispatchEx), macros force-disabled, links not updated,
events off, the workbook is a temporary working copy closed without saving.
"""
import json
import math
import sys
import traceback
from pathlib import Path

PAPER = {"Letter": 1, "Legal": 5, "A3": 8, "A4": 9, "A5": 11}
PAPER_PT = {"Letter": (612, 792), "Legal": (612, 1008), "A3": (842, 1191), "A4": (595, 842), "A5": (420, 595)}


def pdf_page_size(path):
    try:
        import pymupdf
        with pymupdf.open(str(path)) as d:
            if d.page_count:
                r = d[0].rect
                return r.width, r.height
    except Exception:
        pass
    return None


def paper_matches(size, paper):
    want = PAPER_PT.get(paper or "")
    if not size or not want:
        return True
    return abs(min(size) - want[0]) <= 3 and abs(max(size) - want[1]) <= 3


def printer_candidates():
    """Installed printers as Excel names them ("Name on Ne02:"); PDF printers first. Excel exports
    through the active printer's driver, and some drivers (or an unreachable network printer)
    ignore the requested paper size; the switch affects this private Excel instance only."""
    try:
        import winreg
        k = winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows NT\CurrentVersion\Devices")
    except OSError:
        return []
    out, i = [], 0
    while True:
        try:
            name, value, _ = winreg.EnumValue(k, i)
        except OSError:
            break
        i += 1
        port = str(value).split(",")[-1]
        if port and port.lower() != "nul:":
            out.append("%s on %s" % (name, port))
    out.sort(key=lambda n: (0 if n.startswith("Adobe PDF") else 1 if "PDF" in n else 2))
    return out


def export_sheet(xl, ws, plan, out, state):
    """Export; if the PDF paper differs from the plan, retry through other printers once per job."""
    ws.ExportAsFixedFormat(Type=0, Filename=str(out), Quality=0, IncludeDocProperties=True,
                           IgnorePrintAreas=False, OpenAfterPublish=False)
    paper = None if plan.get("keep_original") else plan.get("paper")
    if not paper or paper_matches(pdf_page_size(out), paper) or state.get("no_better_printer"):
        return None
    original = xl.ActivePrinter
    for name in printer_candidates():
        if name in state.setdefault("tried", set()) or name == original:
            continue
        state["tried"].add(name)
        try:
            xl.ActivePrinter = name
            apply_plan(xl, ws, plan)
            ws.ExportAsFixedFormat(Type=0, Filename=str(out), Quality=0, IncludeDocProperties=True,
                                   IgnorePrintAreas=False, OpenAfterPublish=False)
        except Exception:
            continue
        if paper_matches(pdf_page_size(out), paper):
            state["printer"] = name
            return None
    state["no_better_printer"] = True
    try:
        xl.ActivePrinter = original
        apply_plan(xl, ws, plan)
        ws.ExportAsFixedFormat(Type=0, Filename=str(out), Quality=0, IncludeDocProperties=True,
                               IgnorePrintAreas=False, OpenAfterPublish=False)
    except Exception:
        pass
    size = pdf_page_size(out)
    return [round(size[0]), round(size[1])] if size else None
XL_CONSTANTS, XL_FORMULAS, XL_VISIBLE = 2, -4123, 12
MM_TO_PT = 72 / 25.4


def write_markers(ws, endnotes):
    """Appendix markers, one COM call per contiguous run of a column (not per cell)."""
    import re
    by_col = {}
    for addr, marker in endnotes:
        m = re.match(r"([A-Z]+)(\d+)$", addr)
        if m:
            by_col.setdefault(m.group(1), {})[int(m.group(2))] = marker
    for letter, cells in by_col.items():
        for a, b in _runs(cells):
            ws.Range("%s%d:%s%d" % (letter, a, letter, b)).Value = tuple((cells[r],) for r in range(a, b + 1))


def apply_plan(xl, ws, plan):
    if plan.get("keep_original"):
        return
    for letter, chars in (plan.get("col_widths") or {}).items():
        ws.Columns(letter).ColumnWidth = min(255.0, float(chars))
    write_markers(ws, plan.get("endnotes") or [])
    for rng in plan.get("wrap_ranges") or []:
        ws.Range(rng).WrapText = True
    for rng_addr, side in plan.get("align_ranges") or []:
        ws.Range(rng_addr).HorizontalAlignment = -4152 if side == "right" else -4131
    hs = plan.get("header_style")
    if hs:
        rng = ws.Range(hs["range"])
        rng.WrapText = True
        rng.HorizontalAlignment = -4108      # xlCenter
        rng.VerticalAlignment = -4108
        if hs.get("format"):
            rng.Font.Bold = True
            rng.Interior.Color = 217 + 225 * 256 + 242 * 65536   # RGB(217, 225, 242)
    for block in plan.get("autofit_rows") or []:
        ws.Range(block).Rows.AutoFit()
    # manual breaks BEFORE the page setup: ResetAllPageBreaks resets Zoom/FitToPages
    breaks, col_breaks = plan.get("row_breaks") or [], plan.get("col_breaks") or []
    if breaks or col_breaks:
        ws.ResetAllPageBreaks()
        for r in breaks:
            ws.HPageBreaks.Add(Before=ws.Rows(int(r)))
        for c in col_breaks:
            ws.VPageBreaks.Add(Before=ws.Columns(int(c)))
    ps = ws.PageSetup
    try:
        xl.PrintCommunication = False
    except Exception:
        pass
    try:
        try:
            ps.PaperSize = PAPER.get(plan.get("paper") or "A4", 9)
        except Exception:
            pass  # printer driver may not offer this size; verification reports the result
        ps.Orientation = 2 if plan.get("orientation") == "landscape" else 1
        if plan.get("mode") == "manual" and plan.get("margins_mm"):
            top, bottom, left, right = plan["margins_mm"]
            ps.TopMargin, ps.BottomMargin = top * MM_TO_PT, bottom * MM_TO_PT
            ps.LeftMargin, ps.RightMargin = left * MM_TO_PT, right * MM_TO_PT
        if plan.get("scale"):
            ps.Zoom = int(plan["scale"])
        elif plan.get("fit_width") or plan.get("fit_height"):
            ps.Zoom = False
            ps.FitToPagesWide = int(plan["fit_width"]) if plan.get("fit_width") else False
            ps.FitToPagesTall = int(plan["fit_height"]) if plan.get("fit_height") else False
        ps.CenterHorizontally = bool(plan.get("center_horizontally"))
        if plan.get("print_gridlines"):
            ps.PrintGridlines = True
        ph = plan.get("page_header")
        if ph:
            def hf(t):   # "&9 " = 9 pt; the space keeps a leading digit out of the size code
                return "&9 " + str(t).replace("&", "&&")
            ps.RightHeader = hf(ph.get("right", ""))
            ps.LeftHeader = hf(ph.get("left", ""))
        if plan.get("print_headings"):
            ps.PrintHeadings = True
        ps.Order = 2 if plan.get("page_order") == "over" else 1   # xlOverThenDown / xlDownThenOver
        if plan.get("title_rows"):
            a, b = plan["title_rows"].split(":")
            ps.PrintTitleRows = "$%s:$%s" % (a, b)
        if plan.get("title_cols"):
            a, b = plan["title_cols"].split(":")
            ps.PrintTitleColumns = "$%s:$%s" % (a, b)
    finally:
        try:
            xl.PrintCommunication = True
        except Exception:
            pass


def split_chunks(text, size):
    out, i = [], 0
    while i < len(text):
        j = min(len(text), i + size)
        if j < len(text):
            k = max(text.rfind(" ", i + size // 2, j), text.rfind("\n", i + size // 2, j))
            if k > i:
                j = k + 1
        out.append(text[i:j])
        i = j
    return out or [""]


def assemble_cards(headers, records, key_idx, spec):
    """records: [(source_row, [displayed strings])] -> (rows, bold_row_indexes)"""
    rows, bold = [], []
    for n, (src_row, vals) in enumerate(records, 1):
        title = "[%d]" % n
        if key_idx is not None and vals[key_idx].strip():
            title += "  %s: %s" % (headers[key_idx], vals[key_idx])
        title += "  \u00b7  %s %d" % (spec["row_label"], src_row)
        bold.append(len(rows))
        rows.append([title, ""])
        for h, v in zip(headers, vals):
            if not v.strip():
                continue
            chunks = split_chunks(v, spec["chunk"])
            rows.append([h, chunks[0]])
            rows.extend(["", c] for c in chunks[1:])
        rows.append(["", ""])
    return rows, bold


def unique_name(wb, name):
    names = {wb.Sheets(i).Name for i in range(1, wb.Sheets.Count + 1)}
    base, k = name, 2
    while name in names:
        name = "%s %d" % (base[:28], k)
        k += 1
    return name


def build_cards(wb, source, spec):
    src = wb.Sheets(source)
    r0, r1, c0, c1 = spec["first_row"], spec["last_row"], spec["first_col"], spec["last_col"]
    cols = spec.get("visible_cols") or [c for c in range(c0, c1 + 1) if not src.Columns(c).Hidden]
    hidden = set(spec.get("hidden_rows") or [])
    hr = spec.get("header_row")
    head = src.Range(src.Cells(hr, c0), src.Cells(hr, c1)).Value2 if hr else None
    head = head[0] if isinstance(head, tuple) else (head,)
    headers = [(str(head[c - c0]) if hr and head[c - c0] is not None else "") or col_letter(c) for c in cols]
    data = src.Range(src.Cells(r0, c0), src.Cells(r1, c1)).Value2
    if not isinstance(data, tuple):
        data = ((data,),)
    # numbers/dates as displayed: one TEXT(column, format) evaluation per column, not per cell
    shown = {}
    for c in cols:
        if not any(row[c - c0] is not None and not isinstance(row[c - c0], str) for row in data):
            continue
        addr = "%s%d:%s%d" % (col_letter(c), r0, col_letter(c), r1)
        try:
            fmt = src.Range(addr).NumberFormatLocal
            res = _flat(src.Evaluate('=TEXT(%s,"%s")' % (addr, str(fmt).replace('"', '""')))) \
                if isinstance(fmt, str) else None
        except Exception:
            res = None
        if res is not None and len(res) == r1 - r0 + 1 and all(isinstance(x, str) for x in res):
            shown[c] = res
    records = []
    for i, row in enumerate(data):
        r = r0 + i
        if r in hidden:
            continue
        vals = []
        for c in cols:
            v = row[c - c0]
            if v is None:
                vals.append("")
            elif isinstance(v, str):
                vals.append(v)
            elif c in shown:
                vals.append(shown[c][i])
            else:  # mixed formats in the column: ask the cell (rare)
                vals.append(str(src.Cells(r, c).Text))
        if any(x.strip() for x in vals):
            records.append((r, vals))
    key_idx = cols.index(spec["key_col"]) if spec.get("key_col") in cols else None
    rows, bold = assemble_cards(headers, records, key_idx, spec)
    ws = wb.Worksheets.Add(After=wb.Sheets(wb.Sheets.Count))
    ws.Name = unique_name(wb, spec["sheet_name"])
    rng = ws.Range(ws.Cells(1, 1), ws.Cells(len(rows), 2))
    rng.NumberFormat = "@"
    rng.Value = tuple(tuple(r) for r in rows)
    for i, w in enumerate(spec["widths"], 1):
        ws.Columns(i).ColumnWidth = w
    rng.WrapText = True
    rng.VerticalAlignment = -4160
    rng.Font.Size = 10
    ws.Range(ws.Cells(1, 1), ws.Cells(len(rows), 1)).Font.Bold = True
    # card titles: shade many rows per COM call (a Range address is limited to 255 characters)
    batch = []
    for b in bold + [None]:
        if b is not None:
            batch.append("A%d:B%d" % (b + 1, b + 1))
        if batch and (b is None or len(",".join(batch)) > 200):
            ws.Range(",".join(batch)).Interior.Color = 0xF7EBDD  # BGR
            batch = []
    if spec.get("rtl"):
        ws.DisplayRightToLeft = True
    rng.Rows.AutoFit()
    return ws.Name


def create_appendix(wb, name, spec):
    """Extra sheet holding the long texts. Cells are formatted as text ("@") before
    writing, so no value can be interpreted as a formula or a number."""
    ws = wb.Worksheets.Add(After=wb.Sheets(wb.Sheets.Count))
    ws.Name = name
    rows = spec["rows"]
    ncols = len(rows[0])
    rng = ws.Range(ws.Cells(1, 1), ws.Cells(len(rows), ncols))
    rng.NumberFormat = "@"
    rng.Value = tuple(tuple(str(v) for v in r) for r in rows)
    for i, w in enumerate(spec["widths"], 1):
        ws.Columns(i).ColumnWidth = w
    rng.WrapText = True
    rng.VerticalAlignment = -4160  # top
    rng.Font.Size = 10
    for r in spec.get("bold_rows") or []:
        ws.Range(ws.Cells(r + 1, 1), ws.Cells(r + 1, ncols)).Font.Bold = True
    if spec.get("rtl"):
        ws.DisplayRightToLeft = True
    rng.Rows.AutoFit()
    return ws


def _runs(rows):
    """Sorted row numbers -> contiguous (first, last) runs."""
    out = []
    for r in sorted(rows):
        if out and r == out[-1][1] + 1:
            out[-1][1] = r
        else:
            out.append([r, r])
    return out


def _flat(values):
    if not isinstance(values, tuple):
        return [values]
    return [row[0] if isinstance(row, tuple) else row for row in values]


def collect_texts(ws, max_cells, max_slow=1500):
    """Displayed text of every visible non-empty cell, plus the cells showing ###.

    COM calls are expensive (about 0.1 s each on some machines), so nothing is read cell by
    cell: strings come from one bulk Value2 read per area; numbers, dates and errors from one
    TEXT(range, number format) evaluation per contiguous run of a column; ### is checked with a
    single .Text call on the longest value of each run (if it fits, the shorter ones fit)."""
    try:
        rng = ws.Range(ws.PageSetup.PrintArea) if ws.PageSetup.PrintArea else ws.UsedRange
    except Exception:
        rng = ws.UsedRange
    parts = []
    for typ in (XL_CONSTANTS, XL_FORMULAS):
        try:
            sc = rng.SpecialCells(typ)
            sc = sc.SpecialCells(XL_VISIBLE)
            parts.append(sc)
        except Exception:
            continue  # "No cells were found"
    texts, numeric = [], {}
    for p in parts:
        for area in p.Areas:
            r0, c0 = area.Row, area.Column
            vals = area.Value2
            if not isinstance(vals, tuple):
                vals = ((vals,),)
            for i, row in enumerate(vals):
                for j, v in enumerate(row):
                    if v is None:
                        continue
                    if isinstance(v, str):
                        if v.strip():
                            texts.append([col_letter(c0 + j) + str(r0 + i), v])
                    else:
                        numeric.setdefault(c0 + j, []).append(r0 + i)
    sampled = False
    if max_cells and len(texts) > max_cells:
        s2 = int(math.ceil(len(texts) / float(max_cells)))
        texts, sampled = texts[::s2], True
    hashes, slow_left = [], max_slow
    for c, rows in numeric.items():
        letter = col_letter(c)
        for a, b in _runs(rows):
            addr = "%s%d:%s%d" % (letter, a, letter, b)
            shown = None
            try:
                fmt = ws.Range(addr).NumberFormatLocal
                if isinstance(fmt, str):
                    res = _flat(ws.Evaluate('=TEXT(%s,"%s")' % (addr, fmt.replace('"', '""'))))
                    if len(res) == b - a + 1 and all(isinstance(x, str) for x in res):
                        shown = res
            except Exception:
                shown = None
            if shown is None:   # mixed formats in the run: per-cell reads, budgeted
                shown = []
                for r in range(a, b + 1):
                    if slow_left <= 0:
                        sampled = True
                        shown.append("")
                        continue
                    slow_left -= 1
                    shown.append(str(ws.Cells(r, c).Text or ""))
            # ### check: the widest value of the run, as the sheet really displays it
            longest = max(range(len(shown)), key=lambda k: len(shown[k]))
            real = str(ws.Cells(a + longest, c).Text or "")
            if real.strip() and set(real.strip()) == {"#"}:
                for k, t in enumerate(shown):       # every value at least that long is hidden
                    if len(t) >= len(shown[longest]) - 1:
                        hashes.append(letter + str(a + k))
                    elif t.strip():
                        texts.append([letter + str(a + k), t])
                continue
            if real.strip() and real.strip() != shown[longest].strip():
                shown[longest] = real               # e.g. General shortened to the column width
            for k, t in enumerate(shown):
                if t.strip():
                    texts.append([letter + str(a + k), t])
    return texts, sampled, hashes


def col_letter(n):
    s = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        s = chr(65 + rem) + s
    return s


def main(job_path, result_path):
    job = json.loads(Path(job_path).read_text(encoding="utf-8"))
    result = {"ok": False, "sheets": [], "engine_version": ""}
    xl = wb = None
    try:
        import pythoncom
        import win32com.client
        pythoncom.CoInitialize()
        xl = win32com.client.DispatchEx("Excel.Application")
        xl.Visible = False
        xl.DisplayAlerts = False
        xl.ScreenUpdating = False
        xl.EnableEvents = False
        xl.AskToUpdateLinks = False
        xl.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
        result["engine_version"] = "Microsoft Excel %s" % xl.Version
        wb = xl.Workbooks.Open(str(Path(job["input"]).resolve()), UpdateLinks=0, ReadOnly=False,
                               IgnoreReadOnlyRecommended=True, Notify=False, AddToMru=False)
        out_dir = Path(job["out_dir"])
        printer_state = {}
        for i, spec in enumerate(job["sheets"]):
            r = {"name": spec["name"], "pdf": None, "error": None, "texts": [], "sampled": False,
                 "hash_cells": []}
            try:
                target = spec["name"]
                if spec.get("create_appendix"):
                    create_appendix(wb, spec["name"], spec["create_appendix"])
                if (spec["plan"] or {}).get("cards"):
                    target = build_cards(wb, spec["name"], spec["plan"]["cards"])
                ws = wb.Sheets(target)
                if ws.Visible != -1:
                    ws.Visible = -1
                apply_plan(xl, ws, spec["plan"])
                out = out_dir / ("sheet_%03d.pdf" % i)
                try:
                    r["paper_mismatch"] = export_sheet(xl, ws, spec["plan"] or {}, out, printer_state)
                except Exception as exc:
                    sys.stderr.write("export %d: %s\n" % (i, exc))
                    r["error"] = "nothing_to_print"
                if out.exists() and out.stat().st_size > 0:
                    r["pdf"] = str(out)
                    r["error"] = None
                is_grid = getattr(ws, "UsedRange", None) is not None and ws.Type == -4167
                if job.get("collect_text", True) and is_grid:
                    r["texts"], r["sampled"], r["hash_cells"] = collect_texts(
                        ws, job.get("max_text_cells", 30000), job.get("max_slow_cells", 1500))
            except Exception as exc:
                r["error"] = r["error"] or "sheet_export_failed"
                sys.stderr.write("sheet %d: %s\n" % (i, type(exc).__name__))
            result["sheets"].append(r)
        result["ok"] = True
    except Exception:
        result["error"] = "engine_failed"
        traceback.print_exc()
    finally:
        try:
            if wb is not None:
                wb.Close(SaveChanges=False)
        except Exception:
            pass
        try:
            if xl is not None:
                xl.Quit()
        except Exception:
            pass
        Path(result_path).write_text(json.dumps(result, ensure_ascii=False), encoding="utf-8")


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
