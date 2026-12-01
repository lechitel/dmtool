"""Value normalisation: turning whatever Excel/SE16N gives us into comparable values."""
from __future__ import annotations

import datetime as _dt
import math
import re

import pandas as pd

_DATE_DMY = re.compile(r"^(\d{2})[./](\d{2})[./](\d{4})$")
_DATE_YMD = re.compile(r"^(\d{4})[./](\d{2})[./](\d{2})$")
_ZERO_DATES = {"00.00.0000", "0000-00-00", "00000000", "00/00/0000"}
_DIGITS = re.compile(r"^\d+$")
_WS = re.compile(r"\s+")


def clean_value(v) -> str:
    """Display-level cleaning: everything becomes a trimmed string, dates become ISO."""
    if v is None:
        return ""
    if isinstance(v, str):
        s = v.strip()
        if s in _ZERO_DATES:
            return ""
        m = _DATE_DMY.match(s)
        if m:
            return f"{m.group(3)}-{m.group(2)}-{m.group(1)}"
        m = _DATE_YMD.match(s)
        if m:
            return "" if m.group(1) == "0000" else f"{m.group(1)}-{m.group(2)}-{m.group(3)}"
        return s
    if isinstance(v, bool):
        return "X" if v else ""
    if isinstance(v, float):
        if math.isnan(v):
            return ""
        if v.is_integer() and abs(v) < 1e15:
            return str(int(v))
        return f"{v:.6f}".rstrip("0").rstrip(".")
    if isinstance(v, int):
        return str(v)
    if isinstance(v, _dt.datetime):
        if v.time() == _dt.time(0, 0):
            return v.date().isoformat()
        return v.isoformat(sep=" ")
    if isinstance(v, _dt.date):
        return v.isoformat()
    if isinstance(v, _dt.time):
        return v.strftime("%H:%M:%S")
    if v is pd.NaT:
        return ""
    try:
        if pd.isna(v):
            return ""
    except (TypeError, ValueError):
        pass
    return str(v).strip()


def canon_text(s: str, ignore_case: bool = True, strip_zeros: bool = False) -> str:
    """Comparison-level text: collapse whitespace, case-insensitive by default, optionally drop
    leading zeros of pure numbers (for fields where Excel lost them on one side)."""
    if not s:
        return ""
    s = _WS.sub(" ", s)
    if strip_zeros and _DIGITS.match(s):
        s = s.lstrip("0") or "0"
    if ignore_case:
        s = s.casefold()
    return s


def to_number(s: str) -> float:
    """Parse SAP/Excel numbers: '1.234,56-', '1,234.56', '-12', '' -> 0.0. NaN if not a number."""
    if not s:
        return 0.0
    t = s.replace(" ", "").replace(" ", "")
    neg = False
    if t.endswith("-"):
        neg, t = True, t[:-1]
    elif t.startswith("-"):
        neg, t = True, t[1:]
    if "," in t and "." in t:
        if t.rfind(",") > t.rfind("."):
            t = t.replace(".", "").replace(",", ".")
        else:
            t = t.replace(",", "")
    elif "," in t:
        # single comma with 1-2 decimals -> decimal comma; otherwise thousands separator
        head, _, tail = t.rpartition(",")
        if len(tail) == 3 and head.replace(",", "").isdigit():
            t = t.replace(",", "")  # 1,234 / 1,234,567 -> thousands separators
        else:
            t = head.replace(",", "") + "." + tail
    try:
        x = float(t)
    except ValueError:
        return float("nan")
    return -x if neg else x


def map_unique(series: pd.Series, fn) -> pd.Series:
    """Apply fn through the unique values only (fast on large, repetitive columns)."""
    uniq = pd.unique(series)
    table = {u: fn(u) for u in uniq}
    return series.map(table)


def clean_frame(df: pd.DataFrame) -> pd.DataFrame:
    out = {}
    for c in df.columns:
        col = df[c]
        try:
            out[c] = map_unique(col, clean_value)
        except TypeError:  # unhashable cell values
            out[c] = col.map(clean_value)
    return pd.DataFrame(out, index=df.index)


def norm_label(s) -> str:
    """Normalise a column header / field label for matching."""
    return re.sub(r"[^a-z0-9]+", " ", str(s).casefold()).strip()
