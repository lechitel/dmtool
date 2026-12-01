"""Comparison engine: expected target (source + rules) vs actual target, per table pair."""
from __future__ import annotations

from dataclasses import dataclass, field

import numpy as np
import pandas as pd

from .mapping import FieldMap, TablePair
from .normalize import canon_text, map_unique, to_number

KEY_SEP = "\x1f"
MATCH, NOMATCH, NOCOL = "Match", "No Match", "n/a (column missing)"


@dataclass
class TableResult:
    pair: TablePair
    ok: bool = True
    message: str = ""
    src_rows: int = 0          # rows in the extract
    src_scope: int = 0         # rows after filter
    tgt_rows: int = 0
    tgt_scope: int = 0
    src_dups: int = 0
    tgt_dups: int = 0
    migrated: int = 0
    not_migrated: int = 0
    extra: int = 0
    full_match: int = 0
    key_fields: list = field(default_factory=list)
    out: pd.DataFrame | None = None      # FI03-style sheet
    cmp_cols: list = field(default_factory=list)
    extra_df: pd.DataFrame | None = None
    field_stats: list = field(default_factory=list)
    column_log: list = field(default_factory=list)
    files: tuple = ((), ())


def _apply_filter(df: pd.DataFrame, expr: str, what: str) -> pd.DataFrame:
    if not expr:
        return df
    try:
        return df.query(expr, engine="python").reset_index(drop=True)
    except Exception as e:  # noqa: BLE001 - user-written expression
        raise SystemExit(f"Filter for {what} failed: {expr!r}\n  {type(e).__name__}: {e}")


def _expected(f: FieldMap, src: pd.DataFrame, maps: dict, src_missing: set):
    """Expected target value of one field, as a Series over the source rows (or None)."""
    if f.rule == "CONST":
        return pd.Series(f.rule_param, index=src.index, dtype=object)
    if f.rule == "EXPR":
        try:
            val = eval(f.rule_param, {"s": src, "pd": pd, "np": np})  # noqa: S307 - user's own mapping file
        except Exception as e:  # noqa: BLE001
            raise SystemExit(f"Fields row {f.row}: EXPR {f.rule_param!r} failed - {type(e).__name__}: {e}")
        if not isinstance(val, pd.Series):
            val = pd.Series(val, index=src.index, dtype=object)
        return val.fillna("").astype(str)
    if not f.src_field or f.src_field in src_missing or f.src_field not in src.columns:
        return None
    col = src[f.src_field]
    if f.rule == "MAP":
        table = maps.get(f.rule_param.upper())
        if table is None:
            raise SystemExit(f"Fields row {f.row}: value map '{f.rule_param}' not found on sheet ValueMaps")
        return map_unique(col, lambda v: table.get(canon_text(v), v))
    return col


def _canon(series: pd.Series, f: FieldMap) -> pd.Series:
    ic, sz = "MATCH_CASE" not in f.options, "STRIP_ZEROS" in f.options
    return map_unique(series.fillna(""), lambda v: canon_text(v, ic, sz))


def _dedupe(df: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    dup = df["__key"].duplicated(keep="first")
    n = int(dup.sum())
    return (df[~dup] if n else df), n


def _aggregate(df: pd.DataFrame, num_cols: list) -> pd.DataFrame:
    for c in num_cols:
        df[c] = map_unique(df[c].fillna(""), to_number)
    agg = {c: ("sum" if c in num_cols else "first") for c in df.columns if c != "__key"}
    g = df.groupby("__key", sort=False, as_index=False).agg(agg)
    for c in num_cols:
        g[c] = g[c].round(6).map(lambda x: f"{x:.6f}".rstrip("0").rstrip("."))
    return g


def compare_table(pair: TablePair, src: pd.DataFrame, tgt: pd.DataFrame, maps: dict,
                  src_missing: set, tgt_missing: set) -> TableResult:
    res = TableResult(pair)
    res.src_rows, res.tgt_rows = len(src), len(tgt)
    src = _apply_filter(src, pair.src_filter, f"{pair.src_table} (source)")
    tgt = _apply_filter(tgt, pair.tgt_filter, f"{pair.tgt_table} (target)")
    res.src_scope, res.tgt_scope = len(src), len(tgt)
    if pair.latest_by:  # newest validity row first, the de-duplication below keeps it
        lb_src = next((f.src_field for f in pair.fields if f.name == pair.latest_by and f.src_field), pair.latest_by)
        if lb_src in src.columns:
            src = src.sort_values(lb_src, ascending=False, kind="stable").reset_index(drop=True)
        if pair.latest_by in tgt.columns:
            tgt = tgt.sort_values(pair.latest_by, ascending=False, kind="stable").reset_index(drop=True)

    keys = [f for f in pair.fields if f.key]
    if not keys:
        res.ok, res.message = False, "no KEY=Y fields in the mapping"
        return res
    fields = keys + [f for f in pair.fields if f.compare and not f.key]
    res.key_fields = [f.name for f in keys]

    # ---- left side: source values + expected values
    left = pd.DataFrame(index=src.index)
    have_exp, show_exp = {}, {}
    for f in fields:
        exp = _expected(f, src, maps, src_missing)
        have_exp[f.name] = exp is not None
        show_exp[f.name] = f.rule != "DIRECT"
        left[f"E_{f.name}"] = exp if exp is not None else ""
        if f.src_field and f.src_field in src.columns:
            left[f"S_{f.name}"] = src[f.src_field]
    right = pd.DataFrame(index=tgt.index)
    have_tgt = {}
    for f in fields:
        ok = bool(f.tgt_field) and f.tgt_field in tgt.columns and f.tgt_field not in tgt_missing
        have_tgt[f.name] = ok
        right[f"D_{f.name}"] = tgt[f.tgt_field] if ok else ""

    for f in keys:
        if not have_exp[f.name] or not have_tgt[f.name]:
            side = "source" if not have_exp[f.name] else "target"
            col = f.src_field if side == "source" else f.tgt_field
            res.ok, res.message = False, f"key field {col} not found in the {side} extract (see sheet Columns)"
            return res

    left["__key"] = _canon(left[f"E_{keys[0].name}"], keys[0])
    right["__key"] = _canon(right[f"D_{keys[0].name}"], keys[0])
    for f in keys[1:]:
        left["__key"] = left["__key"] + KEY_SEP + _canon(left[f"E_{f.name}"], f)
        right["__key"] = right["__key"] + KEY_SEP + _canon(right[f"D_{f.name}"], f)

    if pair.mode == "AGG":
        nums = [f.name for f in fields if f.type == "NUM" and not f.key]
        fields = keys + [f for f in fields if f.name in nums]
        left = _aggregate(left, [c for n in nums for c in (f"E_{n}", f"S_{n}") if c in left.columns])
        right = _aggregate(right, [f"D_{n}" for n in nums])
    else:
        left, res.src_dups = _dedupe(left)
        right, res.tgt_dups = _dedupe(right)

    m = left.merge(right, on="__key", how="left", indicator=True)
    found = (m["_merge"] == "both").to_numpy()
    res.migrated, res.not_migrated = int(found.sum()), int((~found).sum())

    extra = right[~right["__key"].isin(left["__key"])]
    res.extra = len(extra)
    res.extra_df = extra.drop(columns="__key").rename(columns=lambda c: c[2:]).reset_index(drop=True)

    # ---- field by field
    n = len(m)
    out = {}
    matches, misses = np.zeros(n, dtype=int), np.zeros(n, dtype=int)
    for f in keys:
        out[f.name] = m[f"E_{f.name}"].to_numpy()
    cmp_cols = []
    for f in fields:
        nm = f.name
        if f"S_{nm}" in m.columns:
            out[f"SRC_{f.src_field}"] = m[f"S_{nm}"].fillna("").to_numpy()
        if show_exp[nm]:
            out[f"EXP_{nm}"] = m[f"E_{nm}"].fillna("").to_numpy()
        d = m[f"D_{nm}"].fillna("")
        out[f"DST_{nm}"] = d.to_numpy()
        cname = f"{nm}_Comparison"
        cmp_cols.append(cname)
        if not have_exp[nm] or not have_tgt[nm]:
            out[cname] = np.where(found, NOCOL, "")
            res.field_stats.append((pair.name, nm, f.rule, 0, 0, "column missing in "
                                    + ("source" if not have_exp[nm] else "target") + " extract"))
            continue
        e = m[f"E_{nm}"].fillna("")
        if f.type == "NUM":
            a = map_unique(e, to_number).to_numpy(dtype=float)
            b = map_unique(d, to_number).to_numpy(dtype=float)
            tol = f.tolerance if f.tolerance is not None else 0.005
            eq = np.abs(a - b) <= tol
            eq |= np.isnan(a) & np.isnan(b) & (e.to_numpy() == d.to_numpy())
        else:
            ce = _canon(e, f).to_numpy()
            eq = ce == _canon(d, f).to_numpy()
            if "BLANK_OK" in f.options:
                eq |= ce == ""
        out[cname] = np.where(found, np.where(eq, MATCH, NOMATCH), "")
        matches += (found & eq)
        misses += (found & ~eq)
        res.field_stats.append((pair.name, nm, f.rule, int((found & eq).sum()), int((found & ~eq).sum()), ""))

    total = matches + misses
    conf = np.where(found & (total > 0), np.floor(100.0 * matches / np.maximum(total, 1)), 0.0)
    head = {"CONFIDENCE_PERCENT": conf, "NOT_MIGRATED": (~found).astype(int),
            "COL_MATCHES": matches, "COL_NOT_MATCHED": misses}
    res.out = pd.DataFrame({**head, **out})
    res.cmp_cols = cmp_cols
    res.full_match = int((found & (misses == 0)).sum())
    return res
