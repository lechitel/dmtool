"""Mapping workbook (objects/<OBJ>/mapping.xlsx): model, reader, writer and import from an FMD."""
from __future__ import annotations

import glob
import os
from dataclasses import dataclass, field

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from python_calamine import CalamineWorkbook

TABLE_COLS = ["SRC_TABLE", "TGT_TABLE", "SRC_FILE", "TGT_FILE", "SRC_FILTER", "TGT_FILTER", "MODE", "ACTIVE",
              "SRC_HEADER_ROW", "TGT_HEADER_ROW", "LATEST_BY"]
FIELD_COLS = ["SRC_TABLE", "SRC_FIELD", "SRC_HEADER", "TGT_TABLE", "TGT_FIELD", "TGT_HEADER", "KEY", "COMPARE",
              "RULE", "RULE_PARAM", "TYPE", "TOLERANCE", "OPTIONS", "FMD_PROCESSING", "COMMENT"]
MAP_COLS = ["MAP_NAME", "SRC_VALUE", "TGT_VALUE", "COMMENT"]

# Primary keys (without MANDT) of tables that show up in the DMDs. Extend freely.
TABLE_KEYS = {
    "BNKA": ["BANKS", "BANKL"],
    "ANLA": ["BUKRS", "ANLN1", "ANLN2"], "ANLH": ["BUKRS", "ANLN1"],
    "ANLZ": ["BUKRS", "ANLN1", "ANLN2", "BDATU"], "ANLB": ["BUKRS", "ANLN1", "ANLN2", "AFABE", "BDATU"],
    "ANLC": ["BUKRS", "ANLN1", "ANLN2", "GJAHR", "AFABE", "ZUJHR", "ZUCOD"],
    "ANLU": ["BUKRS", "ANLN1", "ANLN2"],
    "SKA1": ["KTOPL", "SAKNR"], "SKB1": ["BUKRS", "SAKNR"], "SKAT": ["SPRAS", "KTOPL", "SAKNR"],
    "CSKA": ["KTOPL", "KSTAR"], "CSKB": ["KOKRS", "KSTAR", "DATBI"], "CSKU": ["SPRAS", "KTOPL", "KSTAR"],
    "CSKS": ["KOKRS", "KOSTL", "DATBI"], "CSKT": ["SPRAS", "KOKRS", "KOSTL", "DATBI"],
    "CEPC": ["PRCTR", "DATBI", "KOKRS"], "CEPCT": ["SPRAS", "PRCTR", "DATBI", "KOKRS"],
    "CSLA": ["KOKRS", "LSTAR", "DATBI"], "CSLT": ["SPRAS", "KOKRS", "LSTAR", "DATBI"],
    "COST": ["LEDNR", "OBJNR", "GJAHR", "WRTTP", "VERSN", "TARKZ", "PERBL"],
    "AUFK": ["AUFNR"], "COAS": ["AUFNR"],
    "PROJ": ["PSPID"], "PRPS": ["POSID"],
    "LFA1": ["LIFNR"], "LFB1": ["LIFNR", "BUKRS"], "LFBK": ["LIFNR", "BANKS", "BANKL", "BANKN"],
    "LFM1": ["LIFNR", "EKORG"],
    "KNA1": ["KUNNR"], "KNB1": ["KUNNR", "BUKRS"], "KNVV": ["KUNNR", "VKORG", "VTWEG", "SPART"],
    "KNKK": ["KUNNR", "KKBER"], "BUT000": ["PARTNER"], "UKMBP_CMS_SGM": ["PARTNER", "CREDIT_SGMNT"],
    "T012": ["BUKRS", "HBKID"], "T012K": ["BUKRS", "HBKID", "HKTID"],
    "TCURR": ["KURST", "FCURR", "TCURR", "GDATU"],
    "MARA": ["MATNR"], "MARC": ["MATNR", "WERKS"], "MBEW": ["MATNR", "BWKEY", "BWTAR"],
    "EQUI": ["EQUNR"], "IFLOT": ["TPLNR"],
    "BSIS": ["BUKRS", "BELNR", "GJAHR", "BUZEI"], "BSIK": ["BUKRS", "BELNR", "GJAHR", "BUZEI"],
    "BSID": ["BUKRS", "BELNR", "GJAHR", "BUZEI"], "BSEG": ["BUKRS", "BELNR", "GJAHR", "BUZEI"],
    "BKPF": ["BUKRS", "BELNR", "GJAHR"],
    "ACDOCA": ["RLDNR", "RBUKRS", "GJAHR", "BELNR", "DOCLN"],
}

# Administrative fields: never equal between systems, switched off by default.
ADMIN_FIELDS = {"MANDT", "ERNAM", "ERDAT", "ERZET", "ERSDA", "ERFDT", "AENAM", "AEDAT", "AEZET", "LAEDA",
                "USNAM", "UDATE", "UTIME", "CPUDT", "CPUTM", "UPDAT", "UPTIM", "TIMESTAMP", "CRUSR", "CRDAT",
                "CHUSR", "CHDAT", "ERSTELLER", "AENDERER"}


@dataclass
class FieldMap:
    src_table: str
    src_field: str
    src_header: str
    tgt_table: str
    tgt_field: str
    tgt_header: str
    key: bool
    compare: bool
    rule: str
    rule_param: str
    type: str
    tolerance: float | None
    options: set
    row: int = 0

    @property
    def name(self) -> str:
        return self.tgt_field or self.src_field


@dataclass
class TablePair:
    src_table: str
    tgt_table: str
    src_file: str
    tgt_file: str
    src_filter: str
    tgt_filter: str
    mode: str
    fields: list = field(default_factory=list)
    src_header_row: str = ""
    tgt_header_row: str = ""
    latest_by: str = ""

    @property
    def name(self) -> str:
        return self.tgt_table if self.tgt_table == self.src_table else f"{self.src_table}-{self.tgt_table}"


@dataclass
class Mapping:
    info: dict
    tables: list
    maps: dict  # MAP_NAME -> {src canon value: tgt value}


def _s(v) -> str:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def _yes(v) -> bool:
    return _s(v).casefold() in {"y", "yes", "x", "1", "true", "ja"}


def load_mapping(path: str) -> Mapping:
    if not os.path.exists(path):
        raise SystemExit(f"{path} not found - create the object first: py -m dmtool init <OBJ> ...")
    sheets = pd.read_excel(path, sheet_name=None, dtype=object, engine="calamine")
    for need in ("Tables", "Fields"):
        if need not in sheets:
            raise SystemExit(f"{path}: sheet '{need}' is missing")
    info = {}
    if "Object" in sheets and len(sheets["Object"].columns) >= 2:
        o = sheets["Object"]
        info = {_s(k).upper(): _s(v) for k, v in zip(o.iloc[:, 0], o.iloc[:, 1]) if _s(k)}

    tables = []
    for _, r in sheets["Tables"].iterrows():
        if not _s(r.get("SRC_TABLE")) and not _s(r.get("TGT_TABLE")):
            continue
        if _s(r.get("ACTIVE")) and not _yes(r.get("ACTIVE")):
            continue
        st = _s(r.get("SRC_TABLE")).upper() or _s(r.get("TGT_TABLE")).upper()
        tt = _s(r.get("TGT_TABLE")).upper() or st
        tables.append(TablePair(st, tt, _s(r.get("SRC_FILE")) or f"*{st}*", _s(r.get("TGT_FILE")) or f"*{tt}*",
                                _s(r.get("SRC_FILTER")), _s(r.get("TGT_FILTER")),
                                (_s(r.get("MODE")).upper() or "REC"),
                                src_header_row=_s(r.get("SRC_HEADER_ROW")),
                                tgt_header_row=_s(r.get("TGT_HEADER_ROW")),
                                latest_by=_s(r.get("LATEST_BY")).upper()))
    by_pair = {(t.src_table, t.tgt_table): t for t in tables}

    for i, r in sheets["Fields"].iterrows():
        st, tt = _s(r.get("SRC_TABLE")).upper(), _s(r.get("TGT_TABLE")).upper()
        sf, tf = _s(r.get("SRC_FIELD")).upper(), _s(r.get("TGT_FIELD")).upper()
        if not sf and not tf:
            continue
        tp = by_pair.get((st or tt, tt or st))
        if tp is None:  # field of a table pair that is not active / not listed
            continue
        rule = _s(r.get("RULE")).upper() or "DIRECT"
        tol = _s(r.get("TOLERANCE"))
        tp.fields.append(FieldMap(
            st, sf, _s(r.get("SRC_HEADER")), tt, tf, _s(r.get("TGT_HEADER")),
            _yes(r.get("KEY")), _yes(r.get("COMPARE")) and rule != "IGNORE", rule, _s(r.get("RULE_PARAM")),
            _s(r.get("TYPE")).upper(), float(tol.replace(",", ".")) if tol else None,
            {o.strip().upper() for o in _s(r.get("OPTIONS")).replace(";", ",").split(",") if o.strip()},
            row=i + 2))

    maps: dict = {}
    if "ValueMaps" in sheets:
        from .normalize import canon_text
        for _, r in sheets["ValueMaps"].iterrows():
            name = _s(r.get("MAP_NAME")).upper()
            if name:
                maps.setdefault(name, {})[canon_text(_s(r.get("SRC_VALUE")))] = _s(r.get("TGT_VALUE"))
    return Mapping(info, tables, maps)


# ---------------------------------------------------------------- FMD import

def find_fmd(root: str, needle: str) -> str:
    if os.path.isfile(needle):
        return needle
    hits = [p for p in glob.glob(os.path.join(root, "**", "*.xls*"), recursive=True)
            if "FMD" in p.upper() and needle.casefold() in os.path.basename(p).casefold()
            and not os.path.basename(p).startswith("~$")]
    if not hits:
        raise SystemExit(f"No FMD workbook matching '{needle}' under {root}")
    if len(hits) > 1:
        raise SystemExit("Several FMD workbooks match - be more specific:\n  " + "\n  ".join(hits))
    return hits[0]


def _rule_from_processing(pt: str, pr: str):
    p = pt.casefold().strip()
    if not p:
        return "DIRECT", "", ""
    if "move" in p or p in {"yes", "y", "direct"}:
        return "DIRECT", "", ""
    if p in {"n/a", "na", "no", "n", "not required", "-"}:
        return "IGNORE", "", ""
    if "constant" in p:
        return "CONST", pr, "REVIEW: constant taken from FMD processing rule"
    if "mapping" in p or "transcod" in p:
        return "MAP", "", "REVIEW: fill RULE_PARAM with a ValueMaps name"
    return "DIRECT", "", f"REVIEW: FMD processing type '{pt}' needs a manual rule"


def read_fmd(path: str) -> list[dict]:
    wb = CalamineWorkbook.from_path(path)
    sheet = next((s for s in wb.sheet_names if "field" in s.casefold() and "map" in s.casefold()), None)
    if sheet is None:
        raise SystemExit(f"{path}: no 'Field Mapping' sheet")
    rows = wb.get_sheet_by_name(sheet).to_python(skip_empty_area=False)
    hi = next((i for i, r in enumerate(rows[:15]) if any(_s(c).casefold() == "source table" for c in r)), None)
    if hi is None:
        raise SystemExit(f"{path}: header row with 'Source Table' not found")
    h = [_s(c).casefold() for c in rows[hi]]

    def col(prefix, start=0):
        return next((i for i in range(start, len(h)) if h[i].startswith(prefix)), None)

    c_st, c_sf = col("source table"), col("source field")
    c_tt, c_tf = col("sap target table"), col("sap target field")
    if None in (c_st, c_sf, c_tt, c_tf):
        raise SystemExit(f"{path}: unexpected Field Mapping layout")
    c_sd = col("field description", c_sf)
    c_sd = c_sd if c_sd is not None and c_sd < c_tt else None
    c_td = col("field description", c_tf)
    c_yn, c_pt, c_pr = col("yes/no"), col("processing type"), col("processing rule")
    if c_yn is None and hi > 0:  # 'Load Template' group header above an unnamed Yes/No column
        c_yn = next((i for i, c in enumerate(rows[hi - 1]) if _s(c).casefold() == "load template"
                     and i < len(h) and not h[i]), None)

    def cell(r, i):
        return _s(r[i]) if i is not None and i < len(r) else ""

    out = []
    for r in rows[hi + 1:]:
        st, sf, tt, tf = (cell(r, c).upper() for c in (c_st, c_sf, c_tt, c_tf))
        if st in {"REQUIRED", "OPTIONAL"} or (not sf and not tf):
            continue
        if any(" " in x or "\n" in x for x in (st, sf, tt, tf)):
            continue  # free text, not a table/field name
        out.append(dict(st=st, sf=sf, sd=cell(r, c_sd), tt=tt, tf=tf, td=cell(r, c_td),
                        yn=cell(r, c_yn), pt=cell(r, c_pt), pr=cell(r, c_pr)))
    return out


def load_ddic_keys(folder: str) -> dict:
    """Primary keys from DD03L exports anywhere under <project>/ddic/: {TABNAME: [key fields in order]}.

    Needs the columns TABNAME, FIELDNAME, KEYFLAG (technical names or the SE16N labels); POSITION is used
    for the order when present. The client field and .INCLUDE rows are left out.
    """
    import glob
    import pandas as pd
    from .normalize import norm_label
    names = {"tab": ("tabname", "table name", "table"), "fld": ("fieldname", "field name", "field"),
             "key": ("keyflag", "key field", "key fields", "key", "key flag"),
             "pos": ("position", "table position", "pos", "item")}
    found: dict = {}
    for f in sorted(glob.glob(os.path.join(folder, "**", "*.xls*"), recursive=True)):
        if os.path.basename(f).startswith("~$"):
            continue
        for df in pd.read_excel(f, sheet_name=None, dtype=object, engine="calamine").values():
            cols = {norm_label(c): c for c in df.columns}
            col = {k: next((cols[n] for n in v if n in cols), None) for k, v in names.items()}
            if not (col["tab"] and col["fld"] and col["key"]):
                continue
            for i, rec in enumerate(df.to_dict("records")):
                if str(rec[col["key"]]).strip().upper() not in ("X", "TRUE", "YES", "Y", "1"):
                    continue
                t, fn = str(rec[col["tab"]]).strip().upper(), str(rec[col["fld"]]).strip().upper()
                if not t or fn in ("MANDT", "CLIENT", "MANDANT", "RCLNT") or fn.startswith("."):
                    continue
                try:
                    pos = float(rec[col["pos"]]) if col["pos"] else float(i)
                except (TypeError, ValueError):
                    pos = float(i)
                found.setdefault(t, {}).setdefault(fn, pos)
    return {t: sorted(d, key=d.get) for t, d in found.items()}


def build_from_fmd(obj: str, fmd_path: str) -> tuple[list, list]:
    tables, fields, seen = [], [], set()
    for x in read_fmd(fmd_path):
        st, tt = x["st"] or x["tt"], x["tt"] or x["st"]
        if not st:
            continue
        if (st, tt) not in seen:
            seen.add((st, tt))
            tables.append([st, tt, f"*{st}*", f"*{tt}*", "", "", "REC", "Y", "", ""])
        rule, param, note = _rule_from_processing(x["pt"], x["pr"])
        has_both = bool(x["sf"] and x["tf"])
        if x["yn"]:
            compare = x["yn"].casefold().startswith("y")
        else:
            compare = rule != "IGNORE"
        if not has_both and rule != "CONST":
            compare, note = False, note or "no source/target counterpart in FMD"
        if (x["tf"] or x["sf"]) in ADMIN_FIELDS:
            compare = False
        keys = TABLE_KEYS.get(tt) or TABLE_KEYS.get(st) or []
        is_key = (x["tf"] or x["sf"]) in keys
        if is_key:
            compare = True
            rule = "DIRECT" if rule == "IGNORE" else rule
        fields.append([x["st"], x["sf"], x["sd"], x["tt"], x["tf"], x["td"], "Y" if is_key else "",
                       "Y" if compare else "N", rule, param, "", "", "",
                       " | ".join(p for p in (x["pt"], x["pr"]) if p)[:250], note])
    return tables, fields


HELP = [
    ("Tables", "One row per table pair of the object. SRC_FILE / TGT_FILE are file patterns inside the object's "
               "'source' and 'target' folders (several files are stacked). Optional sheet: 'file.xlsx#Sheet', "
               "sheet wildcards allowed ('*.xlsx#COST_*' stacks the sheets)."),
    ("Tables.SRC_FILTER / TGT_FILTER", "pandas query on technical field names, values are text: "
                                       "BUKRS in ['0010','0134'] and LOEVM != 'X'. Columns that are not in the "
                                       "mapping keep their heading: `Load Status` == 'Loaded'"),
    ("Tables.MODE", "REC = record by record. AGG = group by the key fields and sum the TYPE=NUM fields (balances)."),
    ("Tables.SRC_HEADER_ROW / TGT_HEADER_ROW", "blank = automatic (row 1, or row 2 when it holds the technical "
                                               "names). 'N' = names in row N. 'N+K' = names in row N, skip K rows."),
    ("Tables.LATEST_BY", "Time-dependent master data (cost centers, profit centers...): technical field, e.g. DATBI. "
                         "Per key only the row with the highest value is compared on both sides, so re-cut validity "
                         "periods do not show up as 'not migrated'. Do not mark that field as KEY."),
    ("Fields.SRC_HEADER / TGT_HEADER", "Column heading as it appears in the extract when it is not the technical "
                                       "name. Several alternatives separated by ';'."),
    ("Fields.KEY", "Y = part of the record key. Keys are compared after the rule is applied (so key conversion works)."),
    ("Fields.COMPARE", "Y = field is compared, N = ignored."),
    ("Fields.RULE", "DIRECT (1:1) | MAP (RULE_PARAM = map name in ValueMaps; unmapped values pass through) | "
                    "CONST (RULE_PARAM = expected value) | EXPR (RULE_PARAM = pandas expression on source frame s, "
                    "e.g. s.BUKRS + '-' + s.ANLN1 or s.BANKL.str[:8]) | IGNORE"),
    ("Fields.TYPE", "blank = text | NUM = numeric compare with TOLERANCE (default 0.005), blank counts as 0"),
    ("Fields.OPTIONS", "comma separated: MATCH_CASE (default is case-insensitive) | STRIP_ZEROS (0000123 = 123, for "
                       "fields where Excel dropped leading zeros on one side) | BLANK_OK (target may differ when "
                       "source is blank)"),
    ("ValueMaps", "MAP_NAME, SRC_VALUE, TGT_VALUE - value conversions (accounts, company codes, cost centers...)."),
]


def write_mapping(path: str, obj: str, descr: str, fmd: str, tables: list, fields: list, maps: list | None = None):
    wb = Workbook()
    head_font, head_fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="305496")

    def sheet(ws, cols, rows, widths):
        ws.append(cols)
        for r in rows:
            ws.append(r)
        for c in ws[1]:
            c.font, c.fill = head_font, head_fill
            c.alignment = Alignment(vertical="center")
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w

    ws = wb.active
    ws.title = "Object"
    sheet(ws, ["PARAMETER", "VALUE"], [["OBJECT_ID", obj], ["DESCRIPTION", descr], ["FMD", fmd],
                                       ["REPORT_ROWS", "AUTO"]], [18, 90])
    sheet(wb.create_sheet("Tables"), TABLE_COLS, tables, [14, 14, 30, 30, 40, 40, 8, 8, 17, 17, 11])
    sheet(wb.create_sheet("Fields"), FIELD_COLS, fields, [11, 14, 34, 11, 14, 34, 6, 9, 9, 24, 7, 11, 16, 40, 50])
    sheet(wb.create_sheet("ValueMaps"), MAP_COLS, maps or [], [20, 24, 24, 40])
    sheet(wb.create_sheet("Help"), ["WHERE", "WHAT"], [list(x) for x in HELP], [34, 130])
    wb.save(path)
