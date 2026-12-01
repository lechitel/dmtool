"""Reading SE16N extracts and resolving their column headings to technical field names."""
from __future__ import annotations

import difflib
import fnmatch
import glob
import os
import re

import pandas as pd

from .normalize import clean_frame, norm_label


_TECH = re.compile(r"^[A-Z][A-Z0-9_/]*$")


def _read_raw(path: str, sheet: str | None) -> list[pd.DataFrame]:
    """Raw sheets (no header interpretation). sheet may be a name or a wildcard (COST_*)."""
    ext = os.path.splitext(path)[1].casefold()
    if ext in {".csv", ".txt"}:
        sep = "\t" if ext == ".txt" else None
        return [pd.read_csv(path, dtype=str, sep=sep, engine="python", keep_default_na=False,
                            encoding="utf-8-sig", header=None)]
    book = pd.read_excel(path, sheet_name=None, dtype=object, engine="calamine", header=None)
    if sheet:
        hits = [df for name, df in book.items() if fnmatch.fnmatch(name.casefold(), sheet.casefold())]
        if not hits:
            raise SystemExit(f"{path}: no sheet matching '{sheet}' (sheets: {', '.join(book)})")
        return hits
    for df in book.values():  # first sheet that actually holds data
        if df.shape[0] > 1 and df.shape[1]:
            return [df]
    return [next(iter(book.values()))]


def _dedupe_names(names: list[str]) -> list[str]:
    seen: dict = {}
    out = []
    for n in names:
        k = seen.get(n, 0)
        seen[n] = k + 1
        out.append(n if k == 0 else f"{n}.{k}")
    return out


def _apply_header(raw: pd.DataFrame, header_row: str, fieldnames: set | None):
    """Decide which row holds the column names. Extract/load files of the project often carry two
    header rows (labels + technical names, in either order).

    header_row: '' = auto | 'N' = names in row N | 'N+K' = names in row N, skip K rows after it.
    Returns (frame, {column: label from the other header row}).
    """
    def cells(i):
        return ["" if v is None or (isinstance(v, float) and pd.isna(v)) else str(v).strip()
                for v in raw.iloc[i].tolist()] if i < len(raw) else []

    def score(vals):
        vals = [v for v in vals if v]
        if fieldnames:
            return sum(v.upper() in fieldnames for v in vals)
        tech = sum(bool(_TECH.match(v)) for v in vals)
        return tech if vals and tech >= 0.8 * len(vals) else 0

    label_i = None
    if header_row:
        n, _, k = header_row.partition("+")
        hi, skip = int(n) - 1, int(k or 0)
        label_i = hi + 1 if skip else (hi - 1 if hi > 0 else None)
    else:
        r0, r1 = cells(0), cells(1)
        s0, s1 = score(r0), score(r1)
        hi, skip = 0, 0
        if s1 > s0 and s1 >= 2:
            hi, label_i = 1, 0
        elif s0 >= 2 and r1 and any(a and a == b for a, b in zip(r0, r1)) \
                and not any(re.fullmatch(r"-?[\d.,]+", v) for v in r1 if v):
            skip, label_i = 1, 1  # technical names first, a label row right below
    names = cells(hi)
    labels = cells(label_i) if label_i is not None else [""] * len(names)
    keep = [j for j, n in enumerate(names) if n or (j < len(labels) and labels[j])]
    names = [names[j] or labels[j] for j in keep]
    labels = [labels[j] if j < len(labels) else "" for j in keep]
    # a technical name used twice is ambiguous - fall back to the label of those columns
    dup = {n for n in names if names.count(n) > 1}
    names = [(lab if n in dup and lab else n) for n, lab in zip(names, labels)]
    names = _dedupe_names(names)
    df = raw.iloc[hi + 1 + skip:, keep].copy()
    df.columns = names
    return df.dropna(how="all"), {n: lab for n, lab in zip(names, labels) if lab and lab != n}


def load_extract(folder: str, pattern: str, header_row: str = "", fieldnames: set | None = None):
    """Load (and stack) every file/sheet matching pattern. Returns (clean string frame, files, labels)."""
    sheet = None
    if "#" in pattern:
        pattern, sheet = pattern.split("#", 1)
    files = sorted(p for p in glob.glob(os.path.join(folder, pattern))
                   if os.path.isfile(p) and not os.path.basename(p).startswith("~$")
                   and os.path.splitext(p)[1].casefold() in {".xlsx", ".xlsm", ".xlsb", ".xls", ".csv", ".txt"})
    if not files:
        return None, [], {}
    frames, labels = [], {}
    for f in files:
        for raw in _read_raw(f, sheet):
            df, lab = _apply_header(raw, header_row, fieldnames)
            frames.append(df)
            labels.update(lab)
    df = frames[0] if len(frames) == 1 else pd.concat(frames, ignore_index=True, sort=False)
    return clean_frame(df).reset_index(drop=True), files, labels


def load_ddic(folder: str) -> dict:
    """Optional DD03M/DD03L exports in <project>/ddic/<side>/: {(TABNAME, normalised label): FIELDNAME}."""
    out: dict = {}
    if not os.path.isdir(folder):
        return out
    for f in glob.glob(os.path.join(folder, "*.xls*")):
        df = pd.read_excel(f, dtype=object, engine="calamine")
        cols = {norm_label(c): c for c in df.columns}
        tab = cols.get("tabname") or cols.get("table name") or cols.get("table")
        fld = cols.get("fieldname") or cols.get("field name") or cols.get("field")
        if not tab or not fld:
            continue
        text_cols = [c for c in df.columns if c not in (tab, fld)]
        for rec in df.to_dict("records"):
            t, fn = str(rec[tab]).strip().upper(), str(rec[fld]).strip().upper()
            for c in text_cols:
                lab = norm_label(rec[c]) if isinstance(rec[c], str) else ""
                if lab:
                    out.setdefault((t, lab), fn)
    return out


def _score(header: str, descr: str) -> float:
    h, d = norm_label(header), norm_label(descr)
    if not h or not d:
        return 0.0
    if h == d:
        return 1.0
    ratio = difflib.SequenceMatcher(None, h, d).ratio()
    ht, dt = set(h.split()), set(d.split())
    if ht <= dt and any(len(t) >= 4 for t in ht):
        ratio = max(ratio, 0.86)
    return ratio


def resolve_columns(df: pd.DataFrame, table: str, wanted: list[tuple[str, str]], ddic: dict,
                    ordered: list[str] | None = None, labels: dict | None = None):
    """Rename extract columns to technical names.

    wanted: [(FIELD, 'alias1;alias2')]. Returns (renamed frame, log rows, set of unresolved fields).
    Resolution order: technical name -> alias from mapping -> DDIC label -> position in a full-table
    export (flagged) -> fuzzy match on alias (flagged).
    """
    cols = list(df.columns)
    by_norm: dict = {}
    for c in cols:
        by_norm.setdefault(norm_label(c), c)
    for c, lab in (labels or {}).items():  # label row of a two-row header also identifies the column
        by_norm.setdefault(norm_label(lab), c)
    taken, rename, log = set(), {}, []

    def take(fieldname, col, how):
        rename[col] = fieldname
        taken.add(col)
        log.append((table, fieldname, col, how))

    pending = []
    for fieldname, aliases in wanted:
        if fieldname in rename.values():
            continue
        col = by_norm.get(norm_label(fieldname))
        if col is not None and col not in taken:
            take(fieldname, col, "technical name")
            continue
        hit = None
        for a in [x for x in aliases.split(";") if x.strip()]:
            col = by_norm.get(norm_label(a))
            if col is not None and col not in taken:
                hit = (col, "header alias")
                break
        if hit is None:
            for c in cols:
                if c not in taken and ddic.get((table, norm_label(c))) == fieldname:
                    hit = (c, "DDIC label")
                    break
        if hit:
            take(fieldname, *hit)
        else:
            pending.append((fieldname, aliases))

    # Full-table export in dictionary order: same number of columns as the mapping lists fields
    # for this table (with or without MANDT) and every column resolved so far sits at the same position.
    if pending and ordered:
        seen: set = set()
        full = [x for x in ordered if not (x in seen or seen.add(x))]
        for variant in (full, [x for x in full if x != "MANDT"]):
            if len(variant) != len(cols):
                continue
            if all(variant[cols.index(c)] == fn for c, fn in rename.items()):
                for fieldname, _ in pending:
                    c = cols[variant.index(fieldname)]
                    if c not in taken:
                        take(fieldname, c, "POSITION (table field order) - please verify")
                pending = [(fn, a) for fn, a in pending if fn not in rename.values()]
                break

    unresolved = set()
    for fieldname, aliases in pending:
        best, best_c, second = 0.0, None, 0.0
        for c in cols:
            if c in taken:
                continue
            sc = max((_score(c, a) for a in aliases.split(";") if a.strip()), default=0.0)
            if sc > best:
                best, best_c, second = sc, c, best
            elif sc > second:
                second = sc
        if best_c is not None and best >= 0.85 and best - second >= 0.03:
            take(fieldname, best_c, f"FUZZY {best:.2f} - please verify")
        else:
            unresolved.add(fieldname)
            log.append((table, fieldname, "", "NOT FOUND in extract"))
    for c in cols:
        if c not in taken:
            log.append((table, "", c, "extract column not used"))
    out = df.rename(columns=rename)
    return out, log, unresolved
