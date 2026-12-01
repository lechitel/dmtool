"""Excel report: Summary, FieldStats, one FI03-style sheet per table pair, Extra-in-target, Columns."""
from __future__ import annotations

import datetime as dt

import pandas as pd
import xlsxwriter

from .compare import NOMATCH, TableResult

MAX_ROWS = 1_000_000
AUTO_DIFF_ABOVE = 200_000
AUTO_DIFF_CELLS = 3_000_000


def _sheet_name(base: str, used: set) -> str:
    name = "".join(ch for ch in base if ch not in "[]:*?/\\")[:31]
    i = 2
    while name.casefold() in used:
        suffix = f"_{i}"
        name = name[:31 - len(suffix)] + suffix
        i += 1
    used.add(name.casefold())
    return name


def _write_frame(ws, df: pd.DataFrame, top: int, header_fmt, widths=True):
    for j, c in enumerate(df.columns):
        ws.write(top, j, c, header_fmt)
        ws.write_column(top + 1, j, df[c].tolist())
        if widths:
            ws.set_column(j, j, min(40, max(10, len(str(c)) + 2)))
    if len(df.columns):
        ws.autofilter(top, 0, top + len(df), len(df.columns) - 1)
    ws.freeze_panes(top + 1, 0)


def write_report(path: str, obj: str, info: dict, results: list[TableResult], report_rows: str = "AUTO"):
    wb = xlsxwriter.Workbook(path, {"constant_memory": False, "strings_to_numbers": False,
                                    "strings_to_formulas": False, "strings_to_urls": False})
    hdr = wb.add_format({"bold": True, "bg_color": "#305496", "font_color": "#FFFFFF", "border": 1})
    bold = wb.add_format({"bold": True})
    title = wb.add_format({"bold": True, "font_size": 14})
    red = wb.add_format({"bg_color": "#FFC7CE", "font_color": "#9C0006"})
    green = wb.add_format({"bg_color": "#C6EFCE", "font_color": "#006100"})
    amber = wb.add_format({"bg_color": "#FFEB9C", "font_color": "#9C5700"})
    pct = wb.add_format({"num_format": "0.0%"})
    cnt = wb.add_format({"bold": True, "font_color": "#9C0006"})
    used: set = set()

    # ---------------- Summary
    ws = wb.add_worksheet(_sheet_name("Summary", used))
    ws.write(0, 0, f"Reconciliation {obj} - {info.get('DESCRIPTION', '')}", title)
    ws.write(1, 0, f"Generated {dt.datetime.now():%Y-%m-%d %H:%M}")
    cols = ["Table pair", "Status", "Mode", "Key", "Source rows", "Source in scope", "Source duplicate keys",
            "Target rows", "Target in scope", "Target duplicate keys", "Migrated", "NOT migrated",
            "Extra in target", "Fully matching", "With differences", "Migrated %", "Fully matching %",
            "Source files", "Target files"]
    for j, c in enumerate(cols):
        ws.write(3, j, c, hdr)
    for i, r in enumerate(results, start=4):
        base = r.migrated + r.not_migrated
        diff = r.migrated - r.full_match
        status = r.message if not r.ok else ("OK" if not (r.not_migrated or diff) else "DIFFERENCES")
        row = [r.pair.name, status, r.pair.mode, "+".join(r.key_fields), r.src_rows, r.src_scope, r.src_dups,
               r.tgt_rows, r.tgt_scope, r.tgt_dups, r.migrated, r.not_migrated, r.extra, r.full_match, diff]
        ws.write_row(i, 0, row)
        ws.write(i, 15, r.migrated / base if base else 0, pct)
        ws.write(i, 16, r.full_match / base if base else 0, pct)
        ws.write(i, 17, "; ".join(r.files[0]))
        ws.write(i, 18, "; ".join(r.files[1]))
        ws.write(i, 1, status, green if status == "OK" else (amber if r.ok else red))
    ws.set_column(0, 0, 18)
    ws.set_column(1, 1, 34)
    ws.set_column(2, 16, 15)
    ws.set_column(17, 18, 60)
    note_row = 5 + len(results)
    for k, line in enumerate([
        "Migrated = source key found in target. NOT migrated = source key (after mapping rules) missing in target.",
        "Extra in target = target key (after target filter) without a source record.",
        "Fully matching = migrated and every compared field equal. Per-field counts: sheet FieldStats.",
        "Header resolution of the extracts (and anything matched by guess): sheet Columns.",
    ]):
        ws.write(note_row + k, 0, line)

    # ---------------- FieldStats
    ws = wb.add_worksheet(_sheet_name("FieldStats", used))
    for j, c in enumerate(["Table pair", "Field", "Rule", "Match", "No Match", "No Match %", "Note"]):
        ws.write(0, j, c, hdr)
    i = 1
    for r in results:
        for (tp, name, rule, ok, bad, note) in r.field_stats:
            ws.write_row(i, 0, [tp, name, rule, ok, bad])
            ws.write(i, 5, bad / (ok + bad) if ok + bad else 0, pct)
            ws.write(i, 6, note)
            i += 1
    ws.set_column(0, 2, 16)
    ws.set_column(3, 5, 12)
    ws.set_column(6, 6, 50)
    if i > 1:
        ws.conditional_format(1, 4, i - 1, 4, {"type": "cell", "criteria": ">", "value": 0, "format": red})
        ws.autofilter(0, 0, i - 1, 6)
    ws.freeze_panes(1, 0)

    # ---------------- one sheet per table pair (layout of the FI03 example)
    notes = []
    for r in results:
        if not r.ok or r.out is None:
            continue
        df = r.out
        mode = report_rows
        if mode == "AUTO":
            big = len(df) > AUTO_DIFF_ABOVE or len(df) * len(df.columns) > AUTO_DIFF_CELLS
            mode = "DIFF" if big else "ALL"
        if mode == "DIFF":
            df = df[(df["NOT_MIGRATED"] == 1) | (df["COL_NOT_MATCHED"] > 0)]
            notes.append(f"{r.pair.name}: only records with differences are listed ({len(df)} of {len(r.out)})")
        if len(df) > MAX_ROWS:
            notes.append(f"{r.pair.name}: {len(df)} rows exceed the Excel limit, first {MAX_ROWS} written")
            df = df.iloc[:MAX_ROWS]
        ws = wb.add_worksheet(_sheet_name(r.pair.name, used))
        ws.write(0, 0, "No Match Count Per Column ==>>", bold)
        for j, c in enumerate(df.columns):
            if c in r.cmp_cols:
                ws.write(0, j, int((r.out[c] == NOMATCH).sum()), cnt)
        _write_frame(ws, df, 2, hdr)
        last = 2 + len(df)
        if len(df):
            for j, c in enumerate(df.columns):
                if c in r.cmp_cols:
                    ws.conditional_format(3, j, last, j, {"type": "cell", "criteria": "==",
                                                           "value": f'"{NOMATCH}"', "format": red})
            ws.conditional_format(3, 1, last, 1, {"type": "cell", "criteria": "==", "value": 1, "format": red})
        ws.freeze_panes(3, 4 + len(r.key_fields))

        if r.extra_df is not None and len(r.extra_df):
            ws = wb.add_worksheet(_sheet_name(f"{r.pair.name}_Extra", used))
            _write_frame(ws, r.extra_df.iloc[:MAX_ROWS], 0, hdr)

    # ---------------- Columns
    ws = wb.add_worksheet(_sheet_name("Columns", used))
    for j, c in enumerate(["Side", "Table", "Field", "Extract column", "Resolved by"]):
        ws.write(0, j, c, hdr)
    i = 1
    for r in results:
        for row in r.column_log:
            ws.write_row(i, 0, row)
            how = row[4]
            if how.startswith("NOT FOUND"):
                ws.write(i, 4, how, red)
            elif how.startswith(("FUZZY", "POSITION")):
                ws.write(i, 4, how, amber)
            i += 1
    ws.set_column(0, 2, 12)
    ws.set_column(3, 4, 44)
    if i > 1:
        ws.autofilter(0, 0, i - 1, 4)
    ws.freeze_panes(1, 0)

    if notes:
        ws = wb.get_worksheet_by_name("Summary")
        for k, line in enumerate(notes):
            ws.write(note_row + 5 + k, 0, line, bold)
    wb.close()
