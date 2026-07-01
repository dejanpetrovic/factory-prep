"""factory_harvest.py — read the 4 sources, surgically write the 3 data tabs in each
of the 10 factory workbooks. Uses xlsx_surgery so charts/drawings/tables/formulas in
those big workbooks are preserved untouched."""
from __future__ import annotations
import logging
from pathlib import Path
import openpyxl
import xlsx_surgery as X

log = logging.getLogger("factory")

# Column maps (source Processing cols == target factory cols):
#   sales_working-USA:  A=SKU  I=AQ  M=MEIBORG  Q=MGF  Y=HUMBLE
SW_USA_COLS = [1, 9, 13, 17, 25]
#   sales_working-CA:   A=SKU  I=KTS  M=SMARTPLAY
SW_CA_COLS  = [1, 9, 13]

# The 10 factory workbooks. Each gets pending + sales_working-USA (+ sales_working-CA
# where it exists — solid_surface has no Canada tab, and surgical_write skips it).
FACTORY_FILES = [
    "tubs_working.xlsx", "shower_doors_working.xlsx", "bases_working.xlsx",
    "solid_surface_working.xlsx", "sunshine_working.xlsx", "hoods_working.xlsx",
    "shower_walls_working.xlsx", "mirrors_working.xlsx", "ranges_working.xlsx",
    "smart_toilets_working.xlsx",
]


def _read_cols(ws, cols, start_row):
    """Read the given columns from start_row down to the last non-empty row in col A."""
    out = {c: [] for c in cols}
    for row in ws.iter_rows(min_row=start_row, min_col=1, max_col=max(cols), values_only=True):
        if row[0] in (None, ""):          # stop at first empty SKU
            break
        for c in cols:
            out[c].append(row[c - 1] if c - 1 < len(row) else None)
    return out


def _read_pending(path, start_row):
    """Read a pending 'orders flow' file: cols A-D from start_row to first empty A."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb.active                        # 'orders flow - usa' / 'orders flow - ca'
    rows = []
    for row in ws.iter_rows(min_row=start_row, min_col=1, max_col=4, values_only=True):
        if row[0] in (None, ""):
            break
        rows.append([row[c] for c in range(4)])
    wb.close()
    return rows


def build_updates(pending_usa, pending_can, proc_usa, proc_can):
    """Read all 4 sources and produce the sheet_updates dict + a small summary."""
    # pending tab: USA (from row 6) stacked on top of CANADA (from row 4), cols A-D
    pend_rows = _read_pending(pending_usa, 6) + _read_pending(pending_can, 4)
    pend = {c + 1: [r[c] for r in pend_rows] for c in range(4)}

    wbU = openpyxl.load_workbook(proc_usa, read_only=True, data_only=True)
    sw_usa = _read_cols(wbU["sales_working"], SW_USA_COLS, 2)
    wbU.close()

    wbC = openpyxl.load_workbook(proc_can, read_only=True, data_only=True)
    sw_ca = _read_cols(wbC["sales_working"], SW_CA_COLS, 2)
    wbC.close()

    updates = {
        "pending":           {"start_row": 2, "writes": pend},
        "sales_working-USA": {"start_row": 2, "writes": sw_usa},
        "sales_working-CA":  {"start_row": 2, "writes": sw_ca},
    }
    summary = {"pending": len(pend_rows), "usa_skus": len(sw_usa[1]), "ca_skus": len(sw_ca[1])}
    return updates, summary


def write_factory(src_path: Path, dst_path: Path, updates) -> list:
    """Apply the surgical write to one factory workbook. Returns which sheets changed."""
    written = X.surgical_write(str(src_path), str(dst_path), updates)
    log.info("%s -> updated %d tabs", src_path.name, len(written))
    return written
