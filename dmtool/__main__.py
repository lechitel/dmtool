"""Command line: python -m dmtool init|run|list ..."""
from __future__ import annotations

import argparse
import datetime as dt
import glob
import os
import sys

from .compare import TableResult, compare_table
from .extracts import load_ddic, load_extract, resolve_columns
from .mapping import (ADMIN_FIELDS, TABLE_KEYS, build_from_fmd, find_fmd, load_ddic_keys, load_mapping,
                      write_mapping)
from .report import write_report

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OBJECTS = os.path.join(ROOT, "objects")
DMD = os.path.join(ROOT, "DMD")


def _rel(path: str) -> str:
    try:
        return os.path.relpath(path, ROOT)
    except ValueError:  # different drive
        return os.path.abspath(path)


def cmd_list(args):
    hits = sorted(p for p in glob.glob(os.path.join(DMD, "**", "*.xls*"), recursive=True)
                  if "FMD" in os.path.basename(os.path.dirname(p)).upper() or "FMD" in os.path.basename(p).upper())
    for p in hits:
        if not args.filter or args.filter.casefold() in p.casefold():
            print(os.path.relpath(p, DMD))


def cmd_init(args):
    obj = args.object
    folder = os.path.join(OBJECTS, obj)
    path = os.path.join(folder, "mapping.xlsx")
    if os.path.exists(path) and not args.force:
        raise SystemExit(f"{path} already exists (use --force to overwrite)")
    for sub in ("source", "target", "reports"):
        os.makedirs(os.path.join(folder, sub), exist_ok=True)
    tables, fields, fmd = [], [], ""
    ddic_keys = load_ddic_keys(os.path.join(ROOT, "ddic"))
    for t, k in ddic_keys.items():  # built-in keys win, DD03L fills in the rest
        TABLE_KEYS.setdefault(t, k)
    if ddic_keys:
        print(f"Keys of {len(ddic_keys)} table(s) read from ddic/")
    if args.fmd:
        fmd = find_fmd(DMD, args.fmd)
        tables, fields = build_from_fmd(obj, fmd)
    elif args.from_extract:
        if not args.table:
            raise SystemExit("--from-extract needs --table")
        tables, fields = build_from_extract(args.from_extract, args.table.upper(), args.header_row or "",
                                            [k.strip().upper() for k in (args.keys or "").split(",") if k.strip()])
    write_mapping(path, obj, args.description or os.path.splitext(os.path.basename(fmd))[0],
                  _rel(fmd) if fmd else "", tables, fields)
    nokey = sorted({t[1] for t in tables} - {f[3] or f[0] for f in fields if f[6] == "Y"})
    print(f"Created {path}")
    print(f"  {len(tables)} table pair(s), {len(fields)} field(s), {sum(f[7] == 'Y' for f in fields)} compared")
    if nokey:
        print("  ! set KEY=Y on sheet Fields for: " + ", ".join(nokey))
        print("    (or export DD03L for these tables into ddic/ and run init --force: keys are then set automatically)")
    review = sum(1 for f in fields if str(f[14]).startswith("REVIEW"))
    if review:
        print(f"  ! {review} field(s) marked REVIEW in column COMMENT")
    print(f"Put the extracts into {os.path.join(folder, 'source')} and {os.path.join(folder, 'target')}")


def build_from_extract(spec: str, table: str, header_row: str, keys: list):
    """Field list from an extract that carries technical names (source = target field, rule DIRECT)."""
    folder, pattern = os.path.split(spec)
    df, _, labels = load_extract(folder or ".", pattern, header_row)
    if df is None:
        raise SystemExit(f"No file matching {spec}")
    keys = keys or TABLE_KEYS.get(table, [])
    fields = []
    for c in df.columns:
        fn = c.upper()
        if not fn.replace("_", "").replace("/", "").isalnum():
            continue  # annotation / status column, not a technical field name
        is_key = fn in keys
        fields.append([table, fn, labels.get(c, ""), table, fn, labels.get(c, ""), "Y" if is_key else "",
                       "Y" if is_key or fn not in ADMIN_FIELDS else "N", "DIRECT", "", "", "", "", "", ""])
    return [[table, table, f"*{table}*", f"*{table}*", "", "", "REC", "Y", header_row, ""]], fields


def cmd_run(args):
    obj = args.object
    folder = os.path.join(OBJECTS, obj)
    mp = load_mapping(os.path.join(folder, "mapping.xlsx"))
    ddic = {"source": load_ddic(os.path.join(ROOT, "ddic", "source")),
            "target": load_ddic(os.path.join(ROOT, "ddic", "target"))}
    results = []
    for pair in mp.tables:
        print(f"[{pair.name}] reading extracts ...", flush=True)
        res = TableResult(pair)
        src, sfiles, slab = load_extract(os.path.join(folder, "source"), pair.src_file, pair.src_header_row,
                                         {f.src_field for f in pair.fields if f.src_field})
        tgt, tfiles, tlab = load_extract(os.path.join(folder, "target"), pair.tgt_file, pair.tgt_header_row,
                                         {f.tgt_field for f in pair.fields if f.tgt_field})
        if src is None or tgt is None:
            miss = [f"source/{pair.src_file}" for x in [src] if x is None] + \
                   [f"target/{pair.tgt_file}" for x in [tgt] if x is None]
            res.ok, res.message = False, "extract not found: " + ", ".join(miss)
            print("   ! " + res.message)
            results.append(res)
            continue
        used = [f for f in pair.fields if f.key or f.compare]
        src, slog, smiss = resolve_columns(src, pair.src_table,
                                           [(f.src_field, f.src_header) for f in used if f.src_field], ddic["source"],
                                           [f.src_field for f in pair.fields if f.src_field], slab)
        tgt, tlog, tmiss = resolve_columns(tgt, pair.tgt_table,
                                           [(f.tgt_field, f.tgt_header) for f in used if f.tgt_field], ddic["target"],
                                           [f.tgt_field for f in pair.fields if f.tgt_field], tlab)
        res = compare_table(pair, src, tgt, mp.maps, smiss, tmiss)
        res.files = ([os.path.basename(f) for f in sfiles], [os.path.basename(f) for f in tfiles])
        res.column_log = [("source", *r) for r in slog] + [("target", *r) for r in tlog]
        results.append(res)
        if not res.ok:
            print("   ! " + res.message)
            continue
        print(f"   source {res.src_scope} / target {res.tgt_scope} rows in scope | migrated {res.migrated} | "
              f"NOT migrated {res.not_migrated} | extra in target {res.extra} | fully matching {res.full_match}")
        for side, miss in (("source", smiss), ("target", tmiss)):
            if miss:
                print(f"   ! {side} columns not found: {', '.join(sorted(miss))}")
        fuzzy = [r for r in res.column_log if r[4].startswith(("FUZZY", "POSITION"))]
        if fuzzy:
            print(f"   ! {len(fuzzy)} column(s) matched by guess - check sheet Columns")
    os.makedirs(os.path.join(folder, "reports"), exist_ok=True)
    out = os.path.join(folder, "reports", f"{obj}_recon_{dt.datetime.now():%Y%m%d_%H%M%S}.xlsx")
    print("writing report ...", flush=True)
    write_report(out, obj, mp.info, results, (mp.info.get("REPORT_ROWS") or "AUTO").upper())
    print(f"Report: {out}")
    return out


def main(argv=None):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(prog="dmtool", description="SAP data migration reconciliation")
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("list", help="list FMD workbooks found under DMD/")
    p.add_argument("filter", nargs="?")
    p.set_defaults(fn=cmd_list)
    p = sub.add_parser("init", help="create objects/<OBJ>/ with a mapping.xlsx (optionally from an FMD)")
    p.add_argument("object")
    p.add_argument("--fmd", help="FMD file path or a unique part of its file name")
    p.add_argument("--from-extract", help="build the field list from an extract with technical names: file[#sheet]")
    p.add_argument("--table", help="table name for --from-extract")
    p.add_argument("--keys", help="key fields for --from-extract, comma separated (default: known table keys)")
    p.add_argument("--header-row", help="header row for --from-extract: N or N+K")
    p.add_argument("--description")
    p.add_argument("--force", action="store_true")
    p.set_defaults(fn=cmd_init)
    p = sub.add_parser("run", help="compare source and target extracts of an object")
    p.add_argument("object")
    p.set_defaults(fn=cmd_run)
    args = ap.parse_args(argv)
    args.fn(args)


if __name__ == "__main__":
    main()
