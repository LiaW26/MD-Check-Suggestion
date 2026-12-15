"""
MD Check + MD Suggestion (由 KNIME workflow "MD Check.knwf" 转换并扩展)

Step 1 - MD Check (每个新 FPC 按 Type 校验，参照数据为 SKU Master):
  所有 Type : FPC 不能与 SKU Master / 本批次重复
  NI        : DFUKey、GTIN 不能与 SKU Master 重复；Brand+Attribute4~7 组合不能与本批次其他 NI 重复
              (与 SKU Master 已有组合相同不影响，仅作参考)
  Soft Conv.: PI 的 DFUKey、GTIN IT 必须等于 PO；Category/Brand/Attribute1~12/CSUInd 必须与 PO 完全一致；
              Description 与 PO 相似度过低时提示
  Hard Conv.: PI 的 DFUKey 不能与 SKU Master 重复；GTIN IT 必须等于 PO；Category/Brand/CSUInd 必须与 PO 一致；
              Attribute1~12 允许不同 (列出差异供参考)
  SKU Master 只有一列 "G-TIN Code" (13 位 EAN，即 IT 层级)。

Step 2 - MD Suggestion (仅 NI，逻辑与 KNIME 相同):
  同 Brand 下 Attribute4~7 取值的笛卡尔积中，SKU Master 里尚不存在的组合所涉及的值即为候选值；
  去掉当前值；SHAMPOO/HAIRTREAT 不改 Attribute6，其他不改 Attribute7；按 Attribute 映射得到 Name in DSBP。
  另外按输入顺序给出 "推荐修改" (见 recommend())：组合已被本批次前面的 FPC 使用时，
  按 SegValue 的优先级推荐 (SHAMPOO: CB3 > CB1；HAIRCOND/HAIRTREAT: CB3 > CB1 > CB4；都不行时再考虑其他属性)，值取同 Brand + SegValue 中最常用的。

用法:
  网页版 (推荐): 双击 run_md_check.bat，详见 docs/USER_GUIDE.md
  命令行: python scripts/md_check.py --template "New Code Validation Template.xlsx"
          (TYPE 列给出 NI / Soft / Hard，PIPO sheet 的 Phase OUT / Phase IN 提供 PO；
           SKU Master 路径和输出文件夹默认沿用网页中的设置)
"""
from __future__ import annotations

import argparse
import csv
import io
import json
import os
import re
import sys
from collections import Counter, defaultdict
from datetime import datetime
from difflib import SequenceMatcher
from math import prod
from pathlib import Path

import pandas as pd

ATTRS = ["Attribute4", "Attribute5", "Attribute6", "Attribute7"]
ALL_ATTRS = [f"Attribute{i}" for i in range(1, 13)]
GTIN_COLS = ["GTIN IT", "GTIN CS", "GTIN SW", "GTIN MP", "GTIN BP", "GTIN J2"]
MASTER_GTIN = "G-TIN Code"
SC_MATCH_FIELDS = ["Category", "Brand", *ALL_ATTRS, "CSUInd"]
HC_MATCH_FIELDS = ["Category", "Brand", "CSUInd"]
DESC_SIMILARITY_MIN = 0.6
TYPE_LABELS = {"NI": "NI", "SC": "Soft Conversion", "HC": "Hard Conversion"}

SCRIPT_DIR = Path(__file__).resolve().parent
PROGRAM_DIR = SCRIPT_DIR.parent  # repo root: scripts/, config/, docs/, Output/
DOCS_DIR = PROGRAM_DIR / "docs"
CONFIG_FILE = Path(os.environ.get("APPDATA") or Path.home()) / "MDCheck" / "config.json"  # per user
ATTR_MAP_FILE = PROGRAM_DIR / "config" / "attribute_map.json"
DEFAULT_MASTER = (
    Path.home() / "Procter and Gamble" / "GC Hair Care - Documents" / "01 DataBase"
    / "1. Master Data" / "SKU Master.xlsx"
)
DEFAULT_OUTPUT = PROGRAM_DIR / "Output"
OUTPUT_COLUMNS = ["FPC", "Description", "Brand", "SegValue", "Attribute",
                  "Name in DSBP", "Current Value", "Change TO"]
# Column order of the NI sheet. Pasted rows without a header start at FPC (no TYPE); an optional extra
# column after SU Factor is read as PO.
NI_COLUMNS = ["TYPE", "FPC", "Description", "DFUKey", "Category", "Brand", *ALL_ATTRS,
              "CSUInd", *GTIN_COLS, "BUOM", "SU Factor"]
INPUT_FIELDS = [*NI_COLUMNS, "PO"]
PASTE_FIELDS = INPUT_FIELDS[1:]
PO_ALIASES = {"po", "po code", "po fpc", "phase out", "phase out code", "phase out fpc"}
DEFAULT_ATTR_MAP = [
    {"Type": t, "Attribute": a, "Name in DSBP": n}
    for t, mapping in {
        "SHAMPOO": ["FORM_GLOBL", "CB2", "CB3", "VERSION", "PRIM_PK_TP"],
        "HAIRCOND": ["CB4", "CB1", "VERSION", "CB3", "PRIM_PK_TP"],
        "HAIRTREAT": ["CB4", "CB1", "VERSION", "CB3", "PRIM_PK_TP"],
    }.items()
    for a, n in zip(["Attribute3", *ATTRS], mapping)
]
_SCI = re.compile(r"^\d+(\.\d+)?E[+-]?\d+$", re.I)


# ---------------------------------------------------------------- loading
def _clean(df: pd.DataFrame, cols: list[str]) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    dup = df.columns[df.columns.duplicated()].unique().tolist()
    if dup:
        raise ValueError(f"表头重复 (去掉空格后): {dup}，请检查列名")
    for c in cols:
        if c not in df.columns:
            df[c] = ""
        df[c] = df[c].fillna("").astype(str).str.strip()
    return df


def load_master(path: Path) -> pd.DataFrame:
    df = pd.read_excel(path, sheet_name=0, dtype=str)
    df.columns = [str(c).strip() for c in df.columns]
    missing = [c for c in ["FPC", "Brand", "DFUKey", *ATTRS] if c not in df.columns]
    if missing:
        raise ValueError(f"SKU Master 缺少列: {missing}")
    return _clean(df, list(df.columns))


def load_attr_map(path: Path = ATTR_MAP_FILE) -> pd.DataFrame:
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        data = DEFAULT_ATTR_MAP
    return _clean(pd.DataFrame(data, columns=["Type", "Attribute", "Name in DSBP"]),
                  ["Type", "Attribute", "Name in DSBP"]).drop_duplicates(["Type", "Attribute"])


def save_attr_map(attr_map: pd.DataFrame, path: Path = ATTR_MAP_FILE) -> None:
    path.write_text(json.dumps(attr_map.to_dict("records"), ensure_ascii=False, indent=2), encoding="utf-8")


def normalize_type(value: str) -> str:
    s = re.sub(r"[\s_\-]+", " ", str(value)).strip().upper()
    if s in ("NI", "NEW", "NEW ITEM", "NEW INITIATIVE"):
        return "NI"
    if s in ("SC", "SOFT", "SOFT CONVERSION", "SOFTCONVERSION", "SOFT CONV"):
        return "SC"
    if s in ("HC", "HARD", "HARD CONVERSION", "HARDCONVERSION", "HARD CONV"):
        return "HC"
    return ""


def _finish_input(df: pd.DataFrame) -> pd.DataFrame:
    df = _clean(df, INPUT_FIELDS)
    df = df[(df["FPC"] != "") | (df["Brand"] != "")].drop_duplicates().reset_index(drop=True)
    df["TYPE"] = df["TYPE"].map(normalize_type)
    return df


def parse_pasted(text: str) -> tuple[pd.DataFrame, dict]:
    """Parse rows copied from Excel (tab separated), with or without the header row."""
    rows = [r for r in csv.reader(io.StringIO(text.strip("\r\n")), delimiter="\t")
            if any(c.strip() for c in r)]
    info = {"has_header": False, "warnings": []}
    if not rows:
        return _finish_input(pd.DataFrame(columns=INPUT_FIELDS)), info
    first = [c.strip() for c in rows[0]]
    if any(c.lower() in ("fpc", "brand") for c in first):
        info["has_header"] = True
        header = ["PO" if c.lower() in PO_ALIASES else c for c in first]
        body = rows[1:]
    else:
        # No header: columns follow the NI template starting at FPC (TYPE is chosen in the page).
        # Older layout starting with a TYPE column is still accepted when every row starts with a type value.
        with_type = all(normalize_type(r[0]) for r in rows)
        info["with_type"] = with_type
        fields = INPUT_FIELDS if with_type else PASTE_FIELDS
        expected = len(fields) - 1
        width = max(len(r) for r in rows)
        if width < expected:
            info["warnings"].append(
                f"未检测到表头，按 NI 模板列顺序识别，但只有 {width} 列 (应为 {expected} 列)，"
                f"请确认是从 {'TYPE' if with_type else 'FPC'} 列开始、连续复制到 SU Factor 列")
        header = fields + [f"Extra{i}" for i in range(width - len(fields))]
        body = rows
    width = len(header)
    body = [(r + [""] * width)[:width] for r in body]
    df = _finish_input(pd.DataFrame(body, columns=header))
    missing = [c for c in ["FPC", "Brand", "Attribute1", *ATTRS] if c not in header]
    if missing:
        info["warnings"].append(f"缺少列: {missing}")
    sci = [c for c in ["FPC", "DFUKey", *GTIN_COLS] if df[c].str.match(_SCI).any()]
    if sci:
        info["warnings"].append(f"{sci} 中有科学计数法的值 (如 6.90315E+12)，数字已丢失，"
                                "请在 Excel 中把这些列设为文本或数字格式后重新复制")
    return df, info


def load_template(path: Path) -> tuple[pd.DataFrame, pd.DataFrame]:
    xls = pd.ExcelFile(path)
    if "NI" not in xls.sheet_names:
        raise ValueError("模板中找不到 'NI' sheet")
    ni = xls.parse("NI", dtype=str)
    ni.columns = [str(c).strip() for c in ni.columns]
    ni = _finish_input(ni.rename(columns={c: "PO" for c in ni.columns if c.lower() in PO_ALIASES}))
    if "PIPO" in xls.sheet_names:
        pipo = _clean(xls.parse("PIPO", dtype=str), ["Phase OUT", "Phase IN"])
        po_of = dict(zip(pipo["Phase IN"], pipo["Phase OUT"]))
        ni["PO"] = [po or po_of.get(fpc, "") for fpc, po in zip(ni["FPC"], ni["PO"])]
    if "Attribute" in xls.sheet_names:
        attr_map = _clean(xls.parse("Attribute", dtype=str), ["Type", "Attribute", "Name in DSBP"])
        attr_map = attr_map.drop_duplicates(["Type", "Attribute"])
    else:
        attr_map = load_attr_map()
    return ni, attr_map


# ---------------------------------------------------------------- MD suggestion (NI)
def brand_candidates(brand_rows: pd.DataFrame) -> dict[str, list[str]]:
    """Return values of each attribute that occur in at least one *non-existing* A4-A7 combination.

    Equivalent to KNIME's cross join + anti join, without materialising the
    (possibly ~1M row) cross product: value v of attribute k is part of some
    missing combination iff the number of distinct existing combos with A_k = v
    is smaller than the product of the other attributes' domain sizes.
    """
    domains = {a: list(dict.fromkeys(brand_rows[a])) for a in ATTRS}
    combos = brand_rows[ATTRS].drop_duplicates()
    result: dict[str, list[str]] = {}
    for a in ATTRS:
        others = prod(len(domains[o]) for o in ATTRS if o != a)
        counts = combos[a].value_counts()
        result[a] = [v for v in domains[a] if counts.get(v, 0) < others]
    return result


def excluded_attribute(seg_value: str) -> str:
    return "Attribute6" if seg_value in ("SHAMPOO", "HAIRTREAT") else "Attribute7"


def run_check(ni: pd.DataFrame, master: pd.DataFrame, attr_map: pd.DataFrame):
    """MD suggestion rows for the given SKUs, plus per-FPC notes."""
    dsbp = _dsbp_lookup(attr_map)
    by_brand = {b: g for b, g in master.groupby("Brand", sort=False)}
    cache: dict[str, dict[str, list[str]]] = {}
    rows, issues = [], []

    for _, sku in ni.iterrows():
        brand, seg = sku["Brand"], sku["Attribute1"]
        if brand not in by_brand:
            issues.append({"FPC": sku["FPC"], "Brand": brand, "Issue": "Brand 在 SKU Master 中不存在，无法给出 MD 建议"})
            continue
        if not seg:
            issues.append({"FPC": sku["FPC"], "Brand": brand, "Issue": "Attribute1 (SegValue) 为空"})
        if brand not in cache:
            cache[brand] = brand_candidates(by_brand[brand])
        skip_attr = excluded_attribute(seg)
        n_before = len(rows)
        for a in ATTRS:
            if a == skip_attr:
                continue
            for v in cache[brand][a]:
                if v == "" or v == sku[a]:
                    continue
                rows.append({
                    "FPC": sku["FPC"], "Description": sku["Description"], "Brand": brand,
                    "SegValue": seg, "Attribute": a, "Name in DSBP": dsbp.get((seg, a), ""),
                    "Current Value": sku[a], "Change TO": v,
                })
        if len(rows) == n_before:
            issues.append({"FPC": sku["FPC"], "Brand": brand, "Issue": "没有可建议的修改值"})
        if seg and not any((seg, a) in dsbp for a in ATTRS):
            issues.append({"FPC": sku["FPC"], "Brand": brand,
                           "Issue": f"Attribute 映射中没有 Type = {seg}，Name in DSBP 为空"})

    return pd.DataFrame(rows, columns=OUTPUT_COLUMNS), pd.DataFrame(issues, columns=["FPC", "Brand", "Issue"])


# ---------------------------------------------------------------- MD check (all types)
def _dsbp_lookup(attr_map: pd.DataFrame) -> dict:
    return {(r.Type, r.Attribute): r["Name in DSBP"] for _, r in attr_map.iterrows()}


def _is_blank_code(v: str) -> bool:
    return v.strip().upper() in ("", "UNDEFINED", "0", "NAN", "NONE", "N/A", "#N/A", "NA", "-")


def _fmt_fpcs(fpcs: list[str], limit: int = 6) -> str:
    fpcs = sorted(set(fpcs))
    return ", ".join(fpcs[:limit]) + (f" 等 {len(fpcs)} 个" if len(fpcs) > limit else "")


def similarity(a: str, b: str) -> float:
    return SequenceMatcher(None, a.upper(), b.upper()).ratio()


class _Indexes:
    def __init__(self, master: pd.DataFrame):
        self.by_fpc = {r["FPC"]: r for r in master.to_dict("records")}
        self.dfu: dict[str, list[str]] = defaultdict(list)
        self.gtin: dict[str, list[str]] = defaultdict(list)
        has_gtin = MASTER_GTIN in master.columns
        for r in self.by_fpc.values():
            if not _is_blank_code(r["DFUKey"]):
                self.dfu[r["DFUKey"]].append(r["FPC"])
            if has_gtin and not _is_blank_code(r[MASTER_GTIN]):
                self.gtin[r[MASTER_GTIN]].append(r["FPC"])
        self.brands = set(master["Brand"])


def md_check(ni: pd.DataFrame, master: pd.DataFrame, attr_map: pd.DataFrame) -> list[dict]:
    """Validate every input row against SKU Master according to its TYPE (NI / SC / HC)."""
    idx = _Indexes(master)
    dsbp = _dsbp_lookup(attr_map)
    fpc_count = Counter(ni["FPC"])
    ni_rows = ni[ni["TYPE"] == "NI"]
    batch_dfu = Counter(v for v in ni_rows["DFUKey"] if not _is_blank_code(v))
    batch_gtin = Counter(v for v in ni_rows["GTIN IT"] if not _is_blank_code(v))
    po_count = Counter(po for t, po in zip(ni["TYPE"], ni["PO"]) if t in ("SC", "HC") and po)
    out = []

    for i, r in enumerate(ni.to_dict("records")):
        t, fpc, po = r["TYPE"], r["FPC"], r["PO"]
        checks, changes = [], []

        def add(level, item, detail=""):
            checks.append({"level": level, "item": item, "detail": detail})

        # --- common: FPC must be unique
        if not fpc:
            add("fail", "FPC", "FPC 为空")
        elif _SCI.match(fpc):
            add("fail", "FPC", f"FPC 为科学计数法 {fpc}，请重新复制")
        elif fpc in idx.by_fpc:
            add("fail", "FPC 唯一", f"FPC 已存在于 SKU Master ({idx.by_fpc[fpc]['Description']})")
        elif fpc_count[fpc] > 1:
            add("fail", "FPC 唯一", f"FPC 在本次输入中出现 {fpc_count[fpc]} 次")
        else:
            add("pass", "FPC 唯一", "SKU Master 中不存在")

        po_row = None
        if not t:
            add("fail", "Type", "请选择 Type (NI / Soft Conversion / Hard Conversion)")
        elif t == "NI":
            if po:
                add("info", "PO", f"Type 为 NI，忽略填写的 PO {po}")
            _check_ni_codes(r, idx, batch_dfu, batch_gtin, add)
            if r["Brand"] not in idx.brands:
                add("warn", "Brand", f"Brand {r['Brand'] or '(空)'} 在 SKU Master 中不存在 (新品牌?)")
        else:
            po_row = _check_conversion(r, t, idx, dsbp, po_count, add, changes)

        levels = {c["level"] for c in checks}
        status = "FAIL" if "fail" in levels else "WARN" if "warn" in levels else "PASS"
        out.append({
            "i": i, "fpc": fpc, "description": r["Description"], "brand": r["Brand"], "seg": r["Attribute1"],
            "type": t, "type_label": TYPE_LABELS.get(t, "未选择"), "po": po if t in ("SC", "HC") else "",
            "po_info": ({"fpc": po_row["FPC"], "description": po_row["Description"],
                         "active": po_row.get("Active OR NOT", "")} if po_row else None),
            "status": status, "checks": checks, "changes": changes,
        })
    return out


def _check_ni_codes(r, idx: _Indexes, batch_dfu: Counter, batch_gtin: Counter, add) -> None:
    dfu = r["DFUKey"]
    if _is_blank_code(dfu):
        add("warn", "DFUKey", "DFUKey 为空")
    elif dfu in idx.dfu:
        add("fail", "DFUKey 重复", f"DFUKey {dfu} 已被 SKU Master 中 FPC {_fmt_fpcs(idx.dfu[dfu])} 使用")
    elif batch_dfu[dfu] > 1:
        add("fail", "DFUKey 重复", f"DFUKey {dfu} 在本次输入的 NI 中重复")
    else:
        add("pass", "DFUKey 不重复", dfu)

    # SKU Master only holds the IT-level GTIN, so only GTIN IT is compared
    v = r["GTIN IT"]
    if _is_blank_code(v):
        add("warn", "GTIN IT", "GTIN IT 为空 / UNDEFINED")
    elif _SCI.match(v):
        add("fail", "GTIN IT", f"GTIN IT 为科学计数法 {v}，请重新复制")
    elif v in idx.gtin:
        add("fail", "GTIN IT 重复", f"{v} 已被 SKU Master 中 FPC {_fmt_fpcs(idx.gtin[v])} 使用")
    elif batch_gtin[v] > 1:
        add("fail", "GTIN IT 重复", f"{v} 在本次输入的 NI 中重复")
    else:
        add("pass", "GTIN IT 不重复", v)

def _check_conversion(r, t, idx: _Indexes, dsbp: dict, po_count: Counter, add, changes: list):
    po = r["PO"]
    if not po:
        add("fail", "PO", "Conversion 需要填写 PO code")
        return None
    if po == r["FPC"]:
        add("fail", "PO", "PO 与 PI 相同")
        return None
    po_row = idx.by_fpc.get(po)
    if po_row is None:
        add("fail", "PO", f"PO {po} 在 SKU Master 中不存在")
        return None
    active = po_row.get("Active OR NOT", "")
    add("info", "PO", f"{po} · {po_row['Description']}" + (f" · {active}" if active else ""))
    if po_count[po] > 1:
        add("warn", "PO 一一对应", f"PO {po} 在本次输入中对应了 {po_count[po]} 个 PI")

    seg = po_row.get("Attribute1", "")

    def change(field, required, note=""):
        changes.append({"field": field, "dsbp": dsbp.get((seg, field), ""),
                        "current": r.get(field, ""), "target": po_row.get(field, ""),
                        "required": required, "note": note})

    # DFUKey
    if t == "SC":
        if r["DFUKey"] == po_row["DFUKey"]:
            add("pass", "DFUKey 跟随 PO", r["DFUKey"])
        else:
            add("fail", "DFUKey 跟随 PO", f"PI {r['DFUKey'] or '(空)'} ≠ PO {po_row['DFUKey']}")
            change("DFUKey", True)
    else:
        dfu = r["DFUKey"]
        if _is_blank_code(dfu):
            add("warn", "DFUKey", "DFUKey 为空")
        elif dfu in idx.dfu:
            add("fail", "DFUKey 不重复", f"Hard conversion 需要新 DFUKey，但 {dfu} 已被 FPC {_fmt_fpcs(idx.dfu[dfu])} 使用")
        else:
            add("pass", "DFUKey 不重复", dfu)

    # GTIN (SKU Master only holds the IT-level GTIN)
    po_gtin = po_row.get(MASTER_GTIN, "")
    if _is_blank_code(po_gtin):
        add("info", "GTIN IT 跟随 PO", "PO 在 SKU Master 中没有 G-TIN Code，跳过")
    elif r["GTIN IT"] == po_gtin:
        add("pass", "GTIN IT 跟随 PO", po_gtin)
    else:
        add("fail", "GTIN IT 跟随 PO", f"PI {r['GTIN IT'] or '(空)'} ≠ PO {po_gtin}")
        changes.append({"field": "GTIN IT", "dsbp": "", "current": r["GTIN IT"], "target": po_gtin,
                        "required": True, "note": ""})

    # attributes
    must_match = SC_MATCH_FIELDS if t == "SC" else HC_MATCH_FIELDS
    diff = [f for f in must_match if r.get(f, "") != po_row.get(f, "")]
    if diff:
        add("fail", "属性与 PO 一致", f"{len(diff)} 项与 PO 不一致: {', '.join(diff)}")
        for f in diff:
            change(f, True)
    else:
        add("pass", "属性与 PO 一致", " / ".join(["Category", "Brand", "CSUInd"] if t == "HC"
                                                  else ["Category", "Brand", "Attribute1~12", "CSUInd"]))
    if t == "HC":
        attr_diff = [f for f in ALL_ATTRS if r.get(f, "") != po_row.get(f, "")]
        if attr_diff:
            add("info", "Attribute 差异", f"Hard conversion 允许 Attribute 不同: {', '.join(attr_diff)}")
            for f in attr_diff:
                change(f, False, "Hard conversion 允许不同")

    # description
    if t == "SC":
        s = similarity(r["Description"], po_row["Description"])
        if s < DESC_SIMILARITY_MIN:
            add("warn", "Description 相似度", f"仅 {s:.0%}，PI: {r['Description']} | PO: {po_row['Description']}")
        else:
            add("pass", "Description 相似度", f"{s:.0%}")
    return po_row


# ---------------------------------------------------------------- recommendation (NI)
# DSBP fields preferred for the recommended change, in order, per SegValue (Attribute1)
DSBP_PRIORITY = {
    "SHAMPOO": ["CB3", "CB1"],
    "HAIRCOND": ["CB3", "CB1", "CB4"],
    "HAIRTREAT": ["CB3", "CB1", "CB4"],
}
DSBP_PRIORITY_DEFAULT = ["CB3", "CB1", "CB4"]


def priority_list(seg: str) -> list[str]:
    return DSBP_PRIORITY.get(seg.strip().upper(), DSBP_PRIORITY_DEFAULT)


def dsbp_priority(seg: str, name: str) -> int:
    order = priority_list(seg)
    name = name.strip().upper()
    return order.index(name) if name in order else len(order)

def recommend(ni_only: pd.DataFrame, master: pd.DataFrame, attr_map: pd.DataFrame) -> list[dict]:
    """Batch-aware: which single DSBP attribute to change so each NI gets a unique Brand+A4~A7 combo.

    Rows are processed in input order. A row keeps its combo if it is not used in SKU Master nor
    by an earlier row of this batch; otherwise every single-attribute change (rule-excluded
    attribute skipped) whose new combo is free in SKU Master and in this batch is a valid option.
    Recommended attribute = first by DSBP_PRIORITY of the SegValue (e.g. SHAMPOO: CB3 > CB1;
    HAIRCOND / HAIRTREAT: CB3 > CB1 > CB4), then other DSBP fields,
    ties broken by the most valid options; recommended value = the valid value most used by SKUs of
    the same Brand + SegValue (then same Brand) in SKU Master.
    """
    dsbp = _dsbp_lookup(attr_map)
    key_cols = ["Brand", *ATTRS]
    master_combos: dict[tuple, list[str]] = defaultdict(list)
    for fpc, key in zip(master["FPC"], map(tuple, master[key_cols].values)):
        master_combos[key].append(fpc)
    domains = {b: {a: [v for v in dict.fromkeys(g[a]) if v] for a in ATTRS}
               for b, g in master.groupby("Brand", sort=False)}
    pop_seg, pop_brand = Counter(), Counter()
    for a in ATTRS:
        pop_seg.update(zip(master["Brand"], master["Attribute1"], [a] * len(master), master[a]))
        pop_brand.update(zip(master["Brand"], [a] * len(master), master[a]))

    rows = ni_only.to_dict("records")
    current = [tuple(r[c] for c in key_cols) for r in rows]
    assigned: dict[tuple, str] = {}
    out = []
    for j, r in enumerate(rows):
        cur, brand, seg = current[j], r["Brand"], r["Attribute1"]
        later = set(current[j + 1:])
        rec = {
            "master": sorted(set(master_combos.get(cur, [])) - {r["FPC"]}),
            "earlier": [assigned[cur]] if cur in assigned else [],
            "later": [rows[k]["FPC"] for k in range(j + 1, len(rows)) if current[k] == cur],
            "combo": " + ".join([f"Brand={brand}"] + [f"{dsbp.get((seg, a), a)}={r[a]}" for a in ATTRS]),
            "attrs": [], "best": None, "priority": priority_list(seg),
        }
        # Same combo as existing SKU Master items is acceptable; only duplicates within this input must be fixed
        rec["needed"] = bool(rec["earlier"])
        excluded = excluded_attribute(seg)
        for i, a in enumerate(ATTRS, start=1):
            opts = []
            if a != excluded and brand in domains:
                for v in domains[brand][a]:
                    new = cur[:i] + (v,) + cur[i + 1:]
                    if v != r[a] and new not in master_combos and new not in assigned and new not in later:
                        opts.append(v)
            opts.sort(key=lambda v: (-pop_seg[(brand, seg, a, v)], -pop_brand[(brand, a, v)], v))
            rec["attrs"].append({"attr": a, "dsbp": dsbp.get((seg, a), ""), "current": r[a],
                                 "excluded": a == excluded, "unique_values": opts})
        final = cur
        if rec["needed"]:
            cands = [x for x in rec["attrs"] if x["unique_values"]]
            if cands:
                b = min(cands, key=lambda x: (dsbp_priority(seg, x["dsbp"]), -len(x["unique_values"])))
                v = b["unique_values"][0]
                rec["best"] = {"attr": b["attr"], "dsbp": b["dsbp"], "current": b["current"], "value": v,
                               "n_options": len(b["unique_values"]), "seg_usage": pop_seg[(brand, seg, b["attr"], v)],
                               "alternatives": b["unique_values"][1:6]}
                i = ATTRS.index(b["attr"]) + 1
                final = cur[:i] + (v,) + cur[i + 1:]
        assigned[final] = r["FPC"]
        out.append(rec)
    return out


# ---------------------------------------------------------------- full analysis
def analyze(ni: pd.DataFrame, master: pd.DataFrame, attr_map: pd.DataFrame) -> dict:
    checks = md_check(ni, master, attr_map)
    dsbp = _dsbp_lookup(attr_map)

    ni_mask = (ni["TYPE"] == "NI").values
    ni_only = ni[ni_mask].reset_index(drop=True)
    result, sugg_issues = run_check(ni_only, master, attr_map)
    result = result.drop_duplicates(ignore_index=True)
    recs = recommend(ni_only, master, attr_map)
    notes_by_fpc = sugg_issues.groupby("FPC")["Issue"].apply(list).to_dict() if len(sugg_issues) else {}

    unique_set, best_set = set(), set()
    for sku, rec in zip(ni_only.to_dict("records"), recs):
        for x in rec["attrs"]:
            unique_set.update((sku["FPC"], x["attr"], v) for v in x["unique_values"])
        if rec["best"]:
            best_set.add((sku["FPC"], rec["best"]["attr"], rec["best"]["value"]))
    keys = list(zip(result["FPC"], result["Attribute"], result["Change TO"]))
    result["Unique After Change"] = ["Y" if k in unique_set else "N" for k in keys]
    result["Recommended"] = ["★" if k in best_set else "" for k in keys]

    ni_iter = iter(zip(ni_only.to_dict("records"), recs))
    for row, is_ni in zip(checks, ni_mask):
        row["rec"], row["suggestion"] = None, None
        if not is_ni:
            continue
        sku, rec = next(ni_iter)
        seg = sku["Attribute1"]
        row["rec"] = rec
        if rec["needed"]:
            b = rec["best"]
            tip = (f"；建议修改 {b['dsbp'] or b['attr']} ({b['attr']}): {b['current']} → {b['value']}" if b
                   else "；无法只改一个属性完成去重，需要同时修改多个属性")
            row["checks"].append({"level": "fail", "item": "与本次输入组合重复",
                                  "detail": f"{rec['combo']} 与本次输入 FPC {', '.join(rec['earlier'])} 相同{tip}"})
        elif rec["later"]:
            row["checks"].append({"level": "warn", "item": "与本次输入组合重复",
                                  "detail": f"{rec['combo']} 与本次输入 FPC {', '.join(rec['later'])} 相同；"
                                            "按输入顺序保留本 FPC，由后面的 FPC 修改"})
        else:
            row["checks"].append({"level": "pass", "item": "本次输入内组合唯一", "detail": rec["combo"]})
        if rec["master"]:
            row["checks"].append({"level": "info", "item": "与 SKU Master 组合相同",
                                  "detail": f"与 SKU Master 中 FPC {_fmt_fpcs(rec['master'])} 相同（不影响，仅供参考）"})
        for note in notes_by_fpc.get(sku["FPC"], []):
            row["checks"].append({"level": "info", "item": "MD Suggestion", "detail": note})
        if rec["needed"]:
            row["status"] = "FAIL"
        elif rec["later"] and row["status"] == "PASS":
            row["status"] = "WARN"
        sub = result[result["FPC"] == sku["FPC"]]
        row["suggestion"] = [{
            **{k: x[k] for k in ("attr", "dsbp", "current", "excluded")},
            "values": list(dict.fromkeys(sub.loc[sub["Attribute"] == x["attr"], "Change TO"])),
            "unique": x["unique_values"],
        } for x in rec["attrs"]]

    summary = pd.DataFrame([{
        "FPC": c["fpc"], "Description": c["description"], "Type": c["type_label"], "PO": c["po"],
        "PO Description": c["po_info"]["description"] if c["po_info"] else "",
        "MD Check": c["status"],
        "Fail": "; ".join(f"{x['item']}: {x['detail']}" for x in c["checks"] if x["level"] == "fail"),
        "Warning": "; ".join(f"{x['item']}: {x['detail']}" for x in c["checks"] if x["level"] == "warn"),
        "# PI Changes": sum(1 for x in c["changes"] if x["required"]),
        "Recommended DSBP Change": (f"{c['rec']['best']['dsbp']}: {c['rec']['best']['current']} → "
                                    f"{c['rec']['best']['value']}" if c["rec"] and c["rec"]["best"] else ""),
        "# MD Suggestions": (len(result[result["FPC"] == c["fpc"]].drop_duplicates(["Attribute", "Change TO"]))
                             if c["type"] == "NI" else ""),
    } for c in checks])
    rec_rows = []
    for c in checks:
        rec = c["rec"]
        if not rec:
            continue
        b = rec["best"] or {}
        rec_rows.append({
            "FPC": c["fpc"], "Description": c["description"], "Brand": c["brand"], "SegValue": c["seg"],
            "Combo Change Needed": "Yes" if rec["needed"] else "No",
            "Duplicate With (Input)": ", ".join(rec["earlier"] or rec["later"]),
            "Same Combo in SKU Master (参考)": ", ".join(rec["master"]),
            "Recommended Attribute": b.get("attr", ""), "Name in DSBP": b.get("dsbp", ""),
            "Current Value": b.get("current", ""), "Recommended Value": b.get("value", ""),
            "# Unique Options (this attribute)": b.get("n_options", ""),
            "SKUs Using Value (Brand+Seg)": b.get("seg_usage", ""),
            "Other Options": ", ".join(b.get("alternatives", [])),
            **{f"# Unique {x['dsbp'] or x['attr']} ({x['attr']})": ("不改" if x["excluded"] else len(x["unique_values"]))
               for x in rec["attrs"]},
        })
    recommended = pd.DataFrame(rec_rows)
    details = pd.DataFrame([{"FPC": c["fpc"], "Type": c["type_label"], "PO": c["po"], "MD Check": c["status"],
                             "Result": x["level"].upper(), "Check": x["item"], "Detail": x["detail"]}
                            for c in checks for x in c["checks"]],
                           columns=["FPC", "Type", "PO", "MD Check", "Result", "Check", "Detail"])
    changes = pd.DataFrame([{"PI FPC": c["fpc"], "Type": c["type_label"], "PO": c["po"], "Field": x["field"],
                             "Name in DSBP": x["dsbp"], "PI Current": x["current"], "Change TO (PO)": x["target"],
                             "Required": "Yes" if x["required"] else "No (参考)", "Note": x["note"]}
                            for c in checks for x in c["changes"]],
                           columns=["PI FPC", "Type", "PO", "Field", "Name in DSBP", "PI Current",
                                    "Change TO (PO)", "Required", "Note"])
    return {"checks": checks, "summary": summary, "details": details, "changes": changes,
            "result": result, "recommended": recommended}


def write_output(analysis: dict, path) -> None:
    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        sheets = {"MD Check": analysis["summary"], "Check Details": analysis["details"],
                  "PI Changes": analysis["changes"], "Recommended Change (NI)": analysis["recommended"],
                  "MD Suggestion (NI)": analysis["result"]}
        for name, df in sheets.items():
            df.to_excel(xw, sheet_name=name, index=False)
            ws = xw.sheets[name]
            ws.freeze_panes = "A2"
            if ws.max_row > 1:
                ws.auto_filter.ref = ws.dimensions
            for col in ws.columns:
                width = max(len(str(c.value)) if c.value is not None else 0 for c in col)
                ws.column_dimensions[col[0].column_letter].width = min(max(width + 2, 10), 60)


def process(template: Path, master_path: Path, output: Path, log=print) -> Path:
    log(f"读取模板: {template}")
    ni, attr_map = load_template(template)
    log(f"  行数: {len(ni)}")
    if ni.empty:
        raise ValueError("NI sheet 没有数据")
    log(f"读取 SKU Master: {master_path} (可能需要几秒)")
    master = load_master(master_path)
    log(f"  SKU Master 行数: {len(master)}")
    analysis = analyze(ni, master, attr_map)
    output.parent.mkdir(parents=True, exist_ok=True)
    write_output(analysis, output)
    st = Counter(c["status"] for c in analysis["checks"])
    log(f"完成: {len(ni)} 个 FPC, PASS {st['PASS']} / WARN {st['WARN']} / FAIL {st['FAIL']}, "
        f"NI MD 建议 {len(analysis['result'])} 条")
    log(f"输出文件: {output}")
    return output


def output_filename() -> str:
    return f"MD CHECK {datetime.now():%Y%m%d_%H%M%S}.xlsx"


def load_config() -> dict:
    try:
        return json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
    except Exception:
        return {}


def save_config(cfg: dict) -> None:
    CONFIG_FILE.parent.mkdir(parents=True, exist_ok=True)
    CONFIG_FILE.write_text(json.dumps({**load_config(), **cfg}, ensure_ascii=False, indent=2), encoding="utf-8")


def master_path() -> Path:
    return Path(load_config().get("master") or DEFAULT_MASTER)


def output_dir() -> Path:
    return Path(load_config().get("output_dir") or DEFAULT_OUTPUT)


def main() -> None:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description="MD Check + MD Suggestion")
    ap.add_argument("--template", type=Path, required=True, help="New Code Validation Template.xlsx")
    ap.add_argument("--master", type=Path, default=None, help="默认使用网页设置中的 SKU Master 路径")
    ap.add_argument("--output", type=Path, default=None, help="默认保存到网页设置中的输出文件夹")
    args = ap.parse_args()
    process(args.template, args.master or master_path(), args.output or output_dir() / output_filename())


if __name__ == "__main__":
    main()