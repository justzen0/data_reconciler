#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Vendor vs. SAP reconciliation  (v2.2)
=====================================

Reconciles a vendor-supplied ledger (Tally / any ERP) against an SAP vendor-account
export, classifies every difference into audit-ready Lead Sheet Annexures, and writes
an Excel workbook with a live Lead Sheet bridge and Open Items Workbench.

Run
---
    python vendor_sap_recon.py                         # opens the GUI
    python vendor_sap_recon.py --input book.xlsx --vendor-sheet vendor_data \
           --sap-sheet SAP --out-dir out/              # CLI
    python vendor_sap_recon.py --write-default-config settings.json

Dependencies:  pandas, numpy, xlsxwriter, openpyxl   (scipy recommended; tkinter for GUI)

Sign convention
---------------
Vendor Net = Debit - Credit.  SAP Net = 'Amount in local currency' (payable is negative).
A pair is reconciled when  Vendor Net + SAP Net == 0.   Variance = Vendor Net + SAP Net.

Waterfall (each pass only sees rows still unmatched; strictest first)
--------------------------------------------------------------------
 Pass 0   Self-netting inside one book (same SAP doc / same reference / same vendor voucher)
          -> reported separately as "Self-Netted (Review)", never silently counted as matched
 Pass 1A  Exact amount, <= strict_days, 1-to-1
 Pass 1B  Grouped clearing: N lines <-> M lines (SAP doc / SAP ref / vendor voucher groups)
 Pass 1B  Multi-receipt vs 1 SAP payment document (subset sum)
 Pass 1B  Exact amount, <= wide_days, 1-to-1
 Pass 1C  Rounding (<= rounding_tol rupees), <= rounding_days -> Rounding Off
 Pass 1D  Exact amount with a larger date gap (timing / cut-off), flagged
 Pass 2   Normalised reference token, opposite sign, any amount -> Annexure 2(i) / TDS
 Pass 2C  Same-reference multi-line aggregation (N lines <-> M lines sharing ref) -> Annexure 2(i)
 Pass 2D  Same-reference sign-flip / wrong-side posting detection -> Annexure 2(i)
 Pass 2B  Grouped payment / multi-receipt within a % -> Annexure 3
 Pass 3   Same-date pair whose variance equals a TDS rate x base -> Annexure 2(i)
 Pass 1E  Cross-category exact match -> Matched (flagged for review)
 Rest     Unmatched -> Annexure 1 (Vendor Payments), Annexure 2(ii) (SAP Invoices Only),
                       Annexure 2(iii) (Vendor Invoices/TDS Only),
                       Annexure 3 (Untraced Credit/Debit Notes, Promos & Ambiguous Refs),
                       Rounding Off (Vendor Rounding Journals)
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import subprocess
import sys
import threading
import traceback
import warnings
from dataclasses import asdict, dataclass, field, fields
from datetime import datetime
from difflib import SequenceMatcher, get_close_matches
from typing import Callable, Dict, List, Optional, Tuple

import numpy as np
import pandas as pd

try:  # scipy is optional: without it the engine falls back to greedy pairing
    from scipy.optimize import linear_sum_assignment
    from scipy.sparse import coo_matrix
    from scipy.sparse.csgraph import connected_components

    HAVE_SCIPY = True
except Exception:  # pragma: no cover
    HAVE_SCIPY = False

__version__ = "2.2"


# ==============================================================================
# 0. CONFIG
# ==============================================================================
@dataclass
class ReconConfig:
    """Every tolerance / window / keyword lives here (save & reload as JSON)."""

    # --- matching windows (days) and tolerances (rupees) ---
    strict_days: int = 7                 # Pass 1A
    wide_days: int = 30                  # Pass 1B exact
    group_tol: float = 2.0               # Pass 1B grouped, absolute rupees
    group_days: int = 30
    rounding_tol: float = 2.0            # Pass 1C
    rounding_days: int = 15
    timing_days_with_ref: int = 180      # Pass 1D: exact amount + same reference
    timing_days_no_ref: int = 60         # Pass 1D: exact amount, no reference evidence
    ref_days: int = 45                   # Pass 2
    grp_pay_pct: float = 0.02            # Pass 2B (fraction of the larger amount)
    grp_pay_min: float = 1000.0          # Pass 2B minimum amount
    grp_pay_days: int = 15
    # --- TDS ---
    tds_rates: List[float] = field(default_factory=lambda: [0.001, 0.01, 0.02, 0.10])
    tds_tol: float = 2.0
    tds_min_base: float = 100.0
    tds_label: str = "TDS (e.g. u/s 194Q)"
    # --- hints / flags ---
    suggest_pct: float = 0.10            # "closest counterpart" must be within 10 %
    suggest_days: int = 120
    aging_flag_days: int = 90
    as_of_date: Optional[str] = None     # 'YYYY-MM-DD'; default = latest date in either ledger
    # --- behaviour ---
    dayfirst: bool = True
    enable_self_netting: bool = True
    drop_zero_rows: bool = True
    # --- vendor ledger parsing ---
    generic_voucher_names: List[str] = field(default_factory=lambda: [
        "sales", "credit note", "receipt", "journal", "debit note", "jv promo/discount",
        "payment", "purchase", ""])
    vendor_voucher_keywords: List[str] = field(default_factory=lambda: [
        "vch no", "voucher no", "bill no", "invoice"])
    ob_pattern: str = r"opening\s+bal(?:ance)?\.?"
    vendor_skip_pattern: str = r"closing\s+balance|grand\s+total|^\s*total\s*$"
    vendor_tds_pattern: str = r"\bTDS\b"
    vendor_round_pattern: str = r"\bROUND(?:ED|ING)?\b"
    vendor_promo_pattern: str = r"PROMO|DISCOUNT|SCHEME"
    vendor_cn_pattern: str = r"CREDIT\s*NOTE|SALES\s*RETURN|\bCN\b"
    # --- SAP document types used for reason text ---
    sap_promo_types: List[str] = field(default_factory=lambda: ["ZA", "ZF"])
    sap_payment_types: List[str] = field(default_factory=lambda: ["ZP", "KZ"])
    sap_invoice_types: List[str] = field(default_factory=lambda: ["RE", "KR"])
    # --- category guard: payments<->receipts, sales<->purchases, credit notes<->returns ---
    enable_category_guard: bool = True
    # checked in this order against "<vch type> | <vch no> | <narration>"; first hit wins
    vendor_cat_patterns: Dict[str, str] = field(default_factory=lambda: {
        "CN": r"sales\s*return|\breturns?\b|credit\s*note|debit\s*note|cancell?ation|\bCN\b|\bPRN\b|\bGDN\b",
        "OTH": r"\btds\b|\bround|journal|promo|discount|scheme|\bJV\b",
        "PAY": r"\bbank\b|receipt|\bneft\b|\brtgs\b|\bcheque\b|\bchq\b|\bupi\b|\bAR\b|payment",
        "INV": r"\bsales\b|invoice|purchase"})
    sap_credit_note_types: List[str] = field(default_factory=lambda: ["KG", "DG"])
    # multi-receipt <-> one SAP payment (subset search)
    subset_days: int = 5
    subset_max_items: int = 4
    subset_candidates: int = 24
    # --- SAP column mapping (logical name -> header in your export) ---
    sap_columns: Dict[str, str] = field(default_factory=lambda: {
        "doc_date": "Document Date", "posting_date": "Posting Date",
        "amount": "Amount in local currency", "reference": "Reference",
        "doc_number": "Document Number", "clearing_doc": "Clearing Document",
        "text": "Text", "wht_base": "Withhldg tax base amount", "doc_type": "Document Type"})

    def to_json(self, path: str) -> None:
        with open(path, "w", encoding="utf-8") as fh:
            json.dump(asdict(self), fh, indent=2, ensure_ascii=False)

    @classmethod
    def from_json(cls, path: str) -> "ReconConfig":
        with open(path, "r", encoding="utf-8") as fh:
            raw = json.load(fh)
        known = {f.name for f in fields(cls)}
        unknown = set(raw) - known
        if unknown:
            raise ValueError(f"Unknown setting(s) in {path}: {sorted(unknown)}")
        cfg = cls()
        for k, v in raw.items():
            if k == "sap_columns":
                cfg.sap_columns.update(v)
            else:
                setattr(cfg, k, v)
        return cfg


class ReconciliationIntegrityError(RuntimeError):
    pass


# ==============================================================================
# 1. HELPERS
# ==============================================================================
EPOCH = pd.Timestamp("1970-01-01")
DEFAULT_GENERIC = frozenset(ReconConfig().generic_voucher_names)

_DATE_LIKE = re.compile(r"(\d{1,2})[/-](\d{1,2})(?:[/-](\d{2,4}))?")
_ISO_DATE = re.compile(r"\d{4}-\d{1,2}-\d{1,2}")
_TOKEN_PREFIXED = re.compile(r"(?:CN|AR|DN|INV|BILL|AT)[/\- ]?\d+", re.I)
_TOKEN_SLASHED = re.compile(r"[A-Za-z]{0,6}[/-]?\d+(?:[/-][A-Za-z0-9]+)+")
_FY_SUFFIX = re.compile(r"[/-]((?:20)?\d{2})[/-]((?:20)?\d{2})$")


def _days(series: pd.Series) -> np.ndarray:
    s = pd.to_datetime(series, errors="coerce").dt.normalize()
    return (s - EPOCH).dt.days.astype("float64").to_numpy()


def _to_dt(series: pd.Series, dayfirst: bool) -> pd.Series:
    """Parse dates. ISO text (2025-04-01) is year-first and must NEVER be day-first swapped;
    other text (01/04/2025, 1-Apr-25) honours `dayfirst`; real Excel dates pass through."""
    out = pd.Series(pd.NaT, index=series.index, dtype="datetime64[ns]")
    is_str = series.map(lambda x: isinstance(x, str))
    iso = is_str & series.astype(str).str.match(r"^\s*\d{4}-\d{1,2}-\d{1,2}")
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        if iso.any():
            out[iso] = pd.to_datetime(series[iso].str.strip(), errors="coerce", format="mixed")
        rest = ~iso
        if rest.any():
            try:
                parsed = pd.to_datetime(series[rest], errors="coerce", dayfirst=dayfirst, format="mixed")
            except (TypeError, ValueError):
                parsed = pd.to_datetime(series[rest], errors="coerce", dayfirst=dayfirst)
            out[rest] = parsed
    return pd.to_datetime(out, errors="coerce")


def _norm_name(s) -> str:
    return re.sub(r"[^a-z0-9]", "", str(s).lower())


def resolve_column(columns, wanted: str, required: bool = True, what: str = "Input"):
    """Case/space/punctuation-insensitive column lookup with a helpful error."""
    norm = {_norm_name(c): c for c in columns}
    key = _norm_name(wanted)
    if key in norm:
        return norm[key]
    if required:
        close = get_close_matches(str(wanted), [str(c) for c in columns], n=3, cutoff=0.5)
        hint = f" Did you mean: {', '.join(close)}?" if close else ""
        raise ValueError(
            f"{what}: required column '{wanted}' not found. Columns present: "
            f"{[str(c) for c in columns]}.{hint} Map it via 'sap_columns' in the settings JSON.")
    return None


def is_date_like(tok: str) -> bool:
    tok = tok.strip()
    if _ISO_DATE.fullmatch(tok):
        return True
    m = _DATE_LIKE.fullmatch(tok)
    return bool(m and 1 <= int(m.group(1)) <= 31 and 1 <= int(m.group(2)) <= 12)


def strip_fy(s: str) -> str:
    """Remove a trailing financial-year suffix (/25-26, -2025-26 ...) for ANY consecutive years."""
    m = _FY_SUFFIX.search(s)
    if m and (int(m.group(1)[-2:]) + 1) % 100 == int(m.group(2)[-2:]):
        return s[:m.start()]
    return s


def normalize_ref_token(s, generic=DEFAULT_GENERIC) -> str:
    """Canonical invoice/CN/DN key. Generic voucher-type words give ''."""
    s = re.sub(r"\.0+$", "", str(s).strip().upper())      # Excel numeric 101.0 -> 101
    if not s or s in ("NAN", "NONE") or s.lower() in generic:
        return ""
    s = strip_fy(s)
    m = re.fullmatch(r"(CN|DN)[/\- ]?0*(\d+)", s)
    if m:
        return f"{m.group(1)}{m.group(2)}"
    m = re.fullmatch(r"(?:AT|AR|INV|BILL)?[/\- ]?0*(\d{1,7})", s)
    if m:
        return m.group(1)
    return re.sub(r"[^A-Z0-9]", "", s)


def extract_real_vch(vno: str, narration: str, generic=DEFAULT_GENERIC) -> str:
    """If the voucher column only holds a voucher TYPE, pull the real document
    number out of the narration. Dates (12-05, 01/04/25) are never mistaken for it."""
    vno = str(vno).strip()
    if vno.lower() not in generic:
        return vno
    for part in str(narration).split("|"):
        p = part.strip()
        if not p or len(p) > 30 or re.search(r"\s", p) or is_date_like(p):
            continue
        if _TOKEN_PREFIXED.match(p) or _TOKEN_SLASHED.fullmatch(p):
            return p
    return vno


def _is_truncated_ref(raw_ref: str) -> bool:
    s = str(raw_ref).strip()
    return bool(s) and (s.endswith(("/", "-")) or not re.search(r"\d", s))


def _fmt_list(vals, maxn: int = 4) -> str:
    u = list(dict.fromkeys(str(v) for v in vals if str(v)))
    return ", ".join(u[:maxn]) + (f" (+{len(u) - maxn} more)" if len(u) > maxn else "")


def _inr(p: int) -> str:
    return f"₹{p / 100:,.2f}"


# ==============================================================================
# 2. INGESTION & NORMALISATION
# ==============================================================================
def load_normalized_vendor_ledger(xls, sheet_name: str = "vendor_data",
                                  cfg: Optional[ReconConfig] = None):
    """Returns (tx_df, opening_balance, warnings). Header row is auto-detected."""
    cfg = cfg or ReconConfig()
    warns: List[str] = []
    raw = pd.read_excel(xls, sheet_name=sheet_name, header=None)

    header_idx = None
    for i, row in raw.head(500).iterrows():
        vals = {str(x).strip().lower() for x in row.values if pd.notna(x)}
        if {"date", "debit", "credit"} <= vals:
            header_idx = i
            break
    if header_idx is None:
        raise ValueError(f"Vendor sheet '{sheet_name}': no header row containing "
                         f"'Date', 'Debit' and 'Credit' in the first 500 rows.")

    seen: Dict[str, int] = {}
    hdrs = []
    for j, x in enumerate(raw.iloc[header_idx].values):
        h = str(x).strip() if pd.notna(x) else f"Col_{j}"
        if h in seen:
            seen[h] += 1
            h = f"{h}_{seen[h]}"
        else:
            seen[h] = 0
        hdrs.append(h)

    df = raw.iloc[header_idx + 1:].copy()
    df.columns = hdrs
    df["__src__"] = df.index + 1          # Excel row number in the input sheet
    df = df.reset_index(drop=True)

    date_col = next(c for c in hdrs if c.lower() == "date")
    dr_col = next(c for c in hdrs if c.lower() == "debit")
    cr_col = next(c for c in hdrs if c.lower() == "credit")
    vch_col = next((c for c in hdrs
                    if any(k in c.lower() for k in cfg.vendor_voucher_keywords)
                    and "type" not in c.lower()), None)
    type_col = next((c for c in hdrs if "type" in c.lower() and ("vch" in c.lower() or "voucher" in c.lower())), None)
    used = {date_col, dr_col, cr_col, vch_col, "__src__"}
    narr_cols = [c for c in hdrs if c not in used and df[c].notna().any()]

    if narr_cols:
        narr = df[narr_cols[0]].fillna("").astype(str).str.strip()
        for c in narr_cols[1:]:
            narr = narr + " | " + df[c].fillna("").astype(str).str.strip()
        narr = narr.str.replace(r"(\s*\|\s*)+", " | ", regex=True).str.strip(" |")
    else:
        narr = pd.Series("", index=df.index)

    dcol = df[date_col]
    if pd.api.types.is_datetime64_any_dtype(dcol):
        is_num = pd.Series(False, index=df.index)
    else:
        is_num = pd.to_numeric(dcol, errors="coerce").notna() & ~dcol.map(
            lambda x: isinstance(x, (pd.Timestamp, datetime)))
    date = _to_dt(dcol.where(~is_num), cfg.dayfirst)

    debit = pd.to_numeric(df[dr_col], errors="coerce").fillna(0.0).round(2)
    credit = pd.to_numeric(df[cr_col], errors="coerce").fillna(0.0).round(2)
    net = (debit - credit).round(2)

    # Opening balance is detected BEFORE any date filtering (undated OB rows must count).
    is_ob = narr.str.contains(cfg.ob_pattern, case=False, regex=True, na=False)
    ob_amount = round(float(net[is_ob].sum()), 2)

    is_skip = narr.str.contains(cfg.vendor_skip_pattern, case=False, regex=True, na=False)
    undated = ~is_ob & date.isna()
    lost = undated & (net != 0) & ~is_skip & ~is_num
    if lost.any():
        warns.append(f"Vendor: {int(lost.sum())} undated non-zero row(s) were excluded "
                     f"(net ₹{net[lost].sum():,.2f}); source rows {df.loc[lost, '__src__'].head(8).tolist()}")

    keep = ~is_ob & date.notna()
    if cfg.drop_zero_rows:
        zero = keep & (net == 0)
        if zero.any():
            warns.append(f"Vendor: {int(zero.sum())} zero-value row(s) ignored.")
        keep &= net != 0

    vch = (df[vch_col].fillna("").astype(str).str.strip().replace("nan", "")
           if vch_col else pd.Series("", index=df.index))
    generic = frozenset(x.lower() for x in cfg.generic_voucher_names)
    vch = pd.Series([extract_real_vch(v, n, generic) for v, n in zip(vch, narr)], index=df.index)

    tx = pd.DataFrame({"Date": date, "Voucher_No": vch, "Narration": narr, "Debit": debit,
                       "Credit": credit, "Net_Amount": net, "Src_Row": df["__src__"],
                       "Voucher_Type": (df[type_col].fillna("").astype(str).str.strip() if type_col else "")})[keep]
    tx = tx.reset_index(drop=True)
    tx["Vendor_Row_ID"] = ["V_" + str(i + 1) for i in range(len(tx))]
    return tx, ob_amount, warns


def load_sap_data(xls, sheet_name: str = "SAP", cfg: Optional[ReconConfig] = None):
    """Returns (sap_df, sap_opening_balance, warnings). Column names are mapped through cfg.sap_columns."""
    cfg = cfg or ReconConfig()
    warns: List[str] = []
    raw = pd.read_excel(xls, sheet_name=sheet_name)
    cols = list(raw.columns)
    m = cfg.sap_columns
    c_amt = resolve_column(cols, m["amount"], True, f"SAP sheet '{sheet_name}'")
    c_dd = resolve_column(cols, m["doc_date"], False)
    c_pd = resolve_column(cols, m["posting_date"], False)
    if c_dd is None and c_pd is None:
        resolve_column(cols, m["doc_date"], True, f"SAP sheet '{sheet_name}' (need a date column)")
    opt = {k: resolve_column(cols, m[k], False)
           for k in ("reference", "doc_number", "clearing_doc", "text", "wht_base", "doc_type")}

    def col(name, default=""):
        c = opt[name]
        return raw[c] if c is not None else pd.Series(default, index=raw.index)

    d1 = _to_dt(raw[c_dd], cfg.dayfirst) if c_dd else pd.Series(pd.NaT, index=raw.index)
    d2 = _to_dt(raw[c_pd], cfg.dayfirst) if c_pd else pd.Series(pd.NaT, index=raw.index)

    def clean_id(s):
        return s.fillna("").astype(str).str.replace(r"\.0$", "", regex=True).str.strip()

    df = pd.DataFrame({
        "Date": d1.fillna(d2),
        "Document Type": col("doc_type").fillna("").astype(str).str.strip(),
        "Document Number": clean_id(col("doc_number")),
        "Reference": clean_id(col("reference")),
        "Clearing Document": clean_id(col("clearing_doc")),
        "Narration": col("text").fillna("").astype(str).str.strip(),
        "Net_Amount": pd.to_numeric(raw[c_amt], errors="coerce").fillna(0.0).round(2),
        "WHT_Base": pd.to_numeric(col("wht_base", 0.0), errors="coerce").fillna(0.0).round(2),
        "Src_Row": raw.index + 2,
    })

    # Detect SAP Opening Balance rows (Reference or Narration matches ob_pattern, with no Doc Number)
    is_sap_ob = (
        df["Reference"].str.contains(cfg.ob_pattern, case=False, regex=True, na=False)
        | df["Narration"].str.contains(cfg.ob_pattern, case=False, regex=True, na=False)
    ) & (df["Document Number"] == "")
    sap_ob = round(float(df.loc[is_sap_ob, "Net_Amount"].sum()), 2)
    df = df[~is_sap_ob].reset_index(drop=True)

    nodate_nz = df["Date"].isna() & (df["Net_Amount"] != 0)
    if nodate_nz.any():
        warns.append(f"SAP: {int(nodate_nz.sum())} non-zero row(s) have no date and can only be "
                     f"reported as 'SAP only' (source rows {df.loc[nodate_nz, 'Src_Row'].head(8).tolist()}).")
    drop = df["Date"].isna() & (df["Net_Amount"] == 0)
    if cfg.drop_zero_rows:
        z = (df["Net_Amount"] == 0) & ~drop
        if z.any():
            warns.append(f"SAP: {int(z.sum())} zero-value row(s) ignored.")
        drop |= df["Net_Amount"] == 0
    df = df[~drop].reset_index(drop=True)
    df["SAP_Row_ID"] = ["S_" + str(i + 1) for i in range(len(df))]
    return df, sap_ob, warns


# ==============================================================================
# 3. MATCHING ENGINE
# ==============================================================================
@dataclass
class ReconResult:
    v_res: pd.DataFrame
    s_res: pd.DataFrame
    rec_df: pd.DataFrame
    ob_amt: float
    warnings: List[str]
    checks: List[Tuple[str, bool, str]]
    pass_stats: pd.DataFrame
    cfg: ReconConfig
    as_of: Optional[pd.Timestamp] = None
    vendor_ob: float = 0.0
    sap_ob: float = 0.0


INV, CNOTE, PAY, OTH, UNK = range(5)
CAT_SHORT = ["Invoice", "Credit Note", "Payment", "Journal/Other", ""]


class _Units:
    """A set of matchable units (single rows or groups of rows) on one side."""
    __slots__ = ("amt", "day", "tc", "cat", "rows")

    def __init__(self, amt, day, tc, cat, rows):
        self.amt, self.day, self.tc, self.cat, self.rows = amt, day, tc, cat, rows

    def __len__(self):
        return len(self.amt)


def _window_pairs(lo: np.ndarray, hi: np.ndarray, limit: int = 2_000_000):
    """Expand [lo,hi) index windows into (left, right) pairs, in memory-bounded chunks."""
    cnt = hi - lo
    n = len(cnt)
    cum = np.cumsum(cnt)
    start = 0
    while start < n:
        base = cum[start - 1] if start else 0
        end = int(np.searchsorted(cum, base + limit, side="right"))
        if end <= start:
            end = start + 1
        c = cnt[start:end]
        tot = int(c.sum())
        if tot:
            left = np.repeat(np.arange(start, end), c)
            off = np.repeat(lo[start:end] - (np.cumsum(c) - c), c)
            yield left, off + np.arange(tot)
        start = end


class Reconciler:
    BIG = 1e14

    def __init__(self, v_df: pd.DataFrame, s_df: pd.DataFrame, cfg: Optional[ReconConfig] = None,
                 log: Optional[Callable[[str], None]] = None):
        self.cfg = cfg or ReconConfig()
        self.log = log or (lambda m: None)
        self.v = self._prep_v(v_df)
        self.s = self._prep_s(s_df)
        nv, ns = len(self.v), len(self.s)
        generic = frozenset(x.lower() for x in self.cfg.generic_voucher_names)

        self.v_amt = np.rint(self.v["Net_Amount"].to_numpy(float) * 100).astype(np.int64)
        self.s_amt = np.rint(self.s["Net_Amount"].to_numpy(float) * 100).astype(np.int64)
        self.s_wht = np.rint(self.s["WHT_Base"].to_numpy(float) * 100).astype(np.int64)
        self.v_day, self.s_day = _days(self.v["Date"]), _days(self.s["Date"])

        self.v_vch = self.v["Voucher_No"].astype(str).str.strip().tolist()
        self.s_ref = self.s["Reference"].astype(str).str.strip().tolist()
        self.s_doc = np.array(self.s["Document Number"].astype(str).tolist(), dtype=object)
        self.s_type = self.s["Document Type"].astype(str).tolist()
        self.v_narr = self.v["Narration"].astype(str).tolist()
        self.s_narr = self.s["Narration"].astype(str).tolist()
        self.v_tok = np.array([normalize_ref_token(x, generic) for x in self.v_vch], dtype=object)
        self.s_tok = np.array([normalize_ref_token(x, generic) for x in self.s_ref], dtype=object)
        allt = np.concatenate([self.v_tok, self.s_tok])
        codes = pd.factorize(pd.Series(allt, dtype=object))[0].astype(np.int64)
        codes[allt == ""] = -1
        self.v_tc, self.s_tc = codes[:nv], codes[nv:]
        self.v_date, self.s_date = self.v["Date"].tolist(), self.s["Date"].tolist()

        self._categorise()
        self.v_free = np.ones(nv, bool)
        self.s_free = np.ones(ns, bool)
        self.v_status = np.array(["Unmatched"] * nv, dtype=object)
        self.s_status = np.array(["Unmatched"] * ns, dtype=object)
        self.v_pass = np.array([""] * nv, dtype=object)
        self.s_pass = np.array([""] * ns, dtype=object)
        self.v_mid = np.array([""] * nv, dtype=object)
        self.s_mid = np.array([""] * ns, dtype=object)
        self.v_rec = np.full(nv, -1, dtype=np.int64)
        self.s_rec = np.full(ns, -1, dtype=np.int64)
        self.v_flags: List[List[str]] = [[] for _ in range(nv)]
        self.s_flags: List[List[str]] = [[] for _ in range(ns)]
        self.records: List[dict] = []
        self._ctr = 0
        self.v_selfnet_tok: set = set()
        self.s_selfnet_tok: set = set()
        self.warnings: List[str] = []

    # ---------------------------------------------------------------- categories
    def _categorise(self):
        """Tag every row Invoice / Credit Note / Payment / Journal / Unclassified so that
        payments only meet receipts, invoices only meet sales, credit notes only meet returns."""
        cfg = self.cfg
        pats = [(name, re.compile(p, re.I)) for name, p in cfg.vendor_cat_patterns.items()]
        code = {"INV": INV, "CN": CNOTE, "PAY": PAY, "OTH": OTH}
        vtype = self.v["Voucher_Type"].astype(str).tolist() if "Voucher_Type" in self.v else [""] * len(self.v)
        vc = np.full(len(self.v), UNK, dtype=np.int64)
        for i, (ty, vn, nr) in enumerate(zip(vtype, self.v_vch, self.v_narr)):
            text = f"{ty} | {vn} | {nr}"
            for name, rx in pats:
                if rx.search(text):
                    vc[i] = code[name]
                    break
        pay = {x.upper() for x in cfg.sap_payment_types}
        inv = {x.upper() for x in cfg.sap_invoice_types}
        cnt = {x.upper() for x in cfg.sap_credit_note_types}
        sc = np.full(len(self.s), UNK, dtype=np.int64)
        for i, (ty, a) in enumerate(zip(self.s_type, self.s_amt.tolist())):
            ty = ty.upper()
            if not ty:
                continue
            if ty in pay:
                sc[i] = PAY
            elif ty in inv:
                sc[i] = INV if a < 0 else CNOTE
            elif ty in cnt:
                sc[i] = CNOTE
            else:
                sc[i] = OTH
        self.v_cat, self.s_cat = vc, sc
        strict = np.zeros((5, 5), bool)
        strict[np.arange(5), np.arange(5)] = True
        strict[UNK, :] = strict[:, UNK] = True
        strict[CNOTE, OTH] = strict[OTH, CNOTE] = True
        loose = strict.copy()
        loose[OTH, :] = loose[:, OTH] = True
        if not cfg.enable_category_guard:
            strict[:] = True
        self.strict, self.loose, self.compat = strict, loose, strict

    # ---------------------------------------------------------------- prep
    @staticmethod
    def _prep_v(df):
        d = df.copy().reset_index(drop=True)
        for c, default in (("Voucher_No", ""), ("Narration", ""), ("Src_Row", 0)):
            if c not in d:
                d[c] = default
        for c in ("Debit", "Credit"):
            if c not in d:
                d[c] = 0.0
        if "Net_Amount" not in d:
            d["Net_Amount"] = (d["Debit"] - d["Credit"]).round(2)
        if "Vendor_Row_ID" not in d:
            d["Vendor_Row_ID"] = ["V_" + str(i + 1) for i in range(len(d))]
        d["Date"] = pd.to_datetime(d["Date"], errors="coerce")
        return d

    @staticmethod
    def _prep_s(df):
        d = df.copy().reset_index(drop=True)
        for c, default in (("Document Type", ""), ("Document Number", ""), ("Reference", ""),
                           ("Clearing Document", ""), ("Narration", ""), ("WHT_Base", 0.0),
                           ("Src_Row", 0)):
            if c not in d:
                d[c] = default
        if "SAP_Row_ID" not in d:
            d["SAP_Row_ID"] = ["S_" + str(i + 1) for i in range(len(d))]
        d["Date"] = pd.to_datetime(d["Date"], errors="coerce")
        return d

    # ---------------------------------------------------------------- flags
    def _detect_duplicates(self):
        """Same reference + same amount booked more than once on ONE side."""
        for side, tc, amt, flags, ids in (
                ("Vendor", self.v_tc, self.v_amt, self.v_flags, self.v["Vendor_Row_ID"].tolist()),
                ("SAP", self.s_tc, self.s_amt, self.s_flags, self.s["SAP_Row_ID"].tolist())):
            idx = np.flatnonzero(tc >= 0)
            if idx.size < 2:
                continue
            d = pd.DataFrame({"i": idx, "t": tc[idx], "a": amt[idx]})
            d = d[d.groupby(["t", "a"])["i"].transform("size") > 1]
            for _, g in d.groupby(["t", "a"]):
                members = g["i"].tolist()
                txt = f"Possible duplicate on {side} side: same reference & amount x{len(members)} " \
                      f"({', '.join(ids[i] for i in members[:4])})"
                for i in members:
                    flags[i].append(txt)

    # ---------------------------------------------------------------- records
    def _confidence(self, ref_state, days, var_p, scale_p, grouped, cap):
        score = 100.0
        score -= {"ne": 25.0, "na": 8.0}.get(ref_state, 0.0)
        if days == days:  # not NaN
            score -= min(20.0, days * 0.5)
        if var_p:
            score -= min(35.0, 5.0 + 500.0 * abs(var_p) / max(scale_p, 1))
        if grouped:
            score -= 5.0
        return max(5.0, min(score, cap))

    def _first_date(self, dates, rows):
        vals = [dates[i] for i in rows if pd.notna(dates[i])]
        return min(vals) if vals else pd.NaT

    def _commit(self, vm, sm, pass_label, annex, status, reason, prefix,
                flags=(), cap=100.0, fixed_conf=None, ref_state=None, day_gap=np.nan):
        vm = np.asarray(vm, dtype=np.int64)
        sm = np.asarray(sm, dtype=np.int64)
        self._ctr += 1
        mid = f"{prefix}_{self._ctr:04d}"
        rid = len(self.records)
        if vm.size:
            self.v_free[vm] = False
            self.v_status[vm], self.v_pass[vm], self.v_mid[vm], self.v_rec[vm] = status, pass_label, mid, rid
        if sm.size:
            self.s_free[sm] = False
            self.s_status[sm], self.s_pass[sm], self.s_mid[sm], self.s_rec[sm] = status, pass_label, mid, rid

        v_sum, s_sum = int(self.v_amt[vm].sum()), int(self.s_amt[sm].sum())
        var_p = v_sum + s_sum
        all_flags = list(flags)
        for i in vm.tolist():
            all_flags += self.v_flags[i]
        for i in sm.tolist():
            all_flags += self.s_flags[i]
        all_flags = list(dict.fromkeys(all_flags))

        vl, sl = vm.tolist(), sm.tolist()
        if fixed_conf is not None:
            conf = fixed_conf
        elif vl and sl:
            grouped = len(vl) > 1 or len(sl) > 1
            conf = self._confidence(ref_state or "na", day_gap, var_p, max(abs(v_sum), abs(s_sum)), grouped, cap)
        else:
            conf = np.nan

        vkeys = [f"V|{self.v_date[i]}|{self.v_vch[i]}|{self.v_amt[i]}" for i in vl]
        skeys = [f"S|{self.s_doc[i]}|{self.s_ref[i]}|{self.s_date[i]}|{self.s_amt[i]}" for i in sl]
        key = hashlib.sha1("\n".join(sorted(vkeys + skeys)).encode("utf-8")).hexdigest()[:10]

        n_v, n_s = len(vl), len(sl)
        v_narr = (self.v_narr[vl[0]] + (f"  (+{n_v - 1} more lines)" if n_v > 1 else "")) if vl else ""
        s_narr = (self.s_narr[sl[0]] + (f"  (+{n_s - 1} more lines)" if n_s > 1 else "")) if sl else ""
        self.records.append({
            "Match_ID": mid, "Match_Key": key, "Pass": pass_label, "Annexure": annex, "Status": status,
            "Category": self._cat_text(vl, sl),
            "Confidence": conf,
            "Vendor_Date": self._first_date(self.v_date, vl) if vl else pd.NaT,
            "Vendor_Vch": _fmt_list([self.v_vch[i] for i in vl]),
            "Vendor_Narration": v_narr, "Vendor_Net": v_sum / 100.0,
            "SAP_Date": self._first_date(self.s_date, sl) if sl else pd.NaT,
            "SAP_Doc": _fmt_list([self.s_doc[i] for i in sl]),
            "SAP_Ref": _fmt_list([self.s_ref[i] for i in sl]),
            "SAP_Narration": s_narr, "SAP_Net": s_sum / 100.0,
            "Variance": var_p / 100.0, "Var_P": var_p,
            "Reason": reason, "Flags": " | ".join(all_flags), "Suggestion": "", "Age_Days": np.nan,
            "Vendor_Src_Rows": _fmt_list([self.v["Src_Row"].iloc[i] for i in vl], 5),
            "SAP_Src_Rows": _fmt_list([self.s["Src_Row"].iloc[i] for i in sl], 5),
            "V_Rows": vl, "S_Rows": sl,
        })
        return mid

    def _cat_text(self, vl, sl):
        vc = _fmt_list([CAT_SHORT[self.v_cat[i]] for i in vl])
        sc = _fmt_list([CAT_SHORT[self.s_cat[i]] for i in sl])
        if vc == sc or not sc:
            return vc
        return sc if not vc else f"Vendor {vc} / SAP {sc}"

    def _ref_info(self, v, s):
        """(ref_state, flag-list) for a vendor row v and SAP row s."""
        flags = []
        if _is_truncated_ref(self.s_ref[s]):
            flags.append(f"Incomplete/truncated SAP Reference '{self.s_ref[s]}' - verify match")
        if _is_truncated_ref(self.v_vch[v]):
            flags.append(f"Incomplete/truncated Vendor Voucher '{self.v_vch[v]}' - verify match")
        tv, ts_ = self.v_tc[v], self.s_tc[s]
        if tv >= 0 and ts_ >= 0:
            if tv == ts_:
                return "eq", flags
            v_str, s_str = str(self.v_tok[v]), str(self.s_tok[s])
            sim = SequenceMatcher(None, v_str, s_str).ratio() if v_str and s_str else 0.0
            hint = " (possible typo / transposed digits)" if sim >= 0.7 else ""
            flags.append(f"Reference differs: Vendor '{self.v_vch[v]}' vs SAP '{self.s_ref[s]}'{hint}")
            return "ne", flags
        return "na", flags

    # ---------------------------------------------------------------- assignment
    def _greedy(self, a, b, cost):
        order = np.lexsort((b, a, cost))
        ua, ub, sel = set(), set(), []
        for k in order.tolist():
            x, y = int(a[k]), int(b[k])
            if x not in ua and y not in ub:
                ua.add(x)
                ub.add(y)
                sel.append(k)
        return np.array(sel, dtype=np.int64)

    def _assign(self, cv, cs, cost):
        """Max-cardinality, min-cost 1-to-1 assignment of candidate edges."""
        empty = np.empty(0, np.int64)
        if cv.size == 0:
            return empty, empty
        dv, ds = np.bincount(cv), np.bincount(cs)
        direct = (dv[cv] == 1) & (ds[cs] == 1)
        out_v, out_s = [cv[direct]], [cs[direct]]
        rv, rs, rc = cv[~direct], cs[~direct], cost[~direct]
        if rv.size:
            if not HAVE_SCIPY:
                sel = self._greedy(rv, rs, rc)
                out_v.append(rv[sel])
                out_s.append(rs[sel])
            else:
                uv, vloc = np.unique(rv, return_inverse=True)
                us, sloc = np.unique(rs, return_inverse=True)
                n = len(uv) + len(us)
                g = coo_matrix((np.ones(len(rv)), (vloc, sloc + len(uv))), shape=(n, n))
                _, lab = connected_components(g, directed=False)
                comp = lab[vloc]
                order = np.argsort(comp, kind="stable")
                bounds = np.flatnonzero(np.diff(comp[order])) + 1
                for grp in np.split(order, bounds):
                    gv, gs, gc = vloc[grp], sloc[grp], rc[grp]
                    uvv, vi_ = np.unique(gv, return_inverse=True)
                    uss, si_ = np.unique(gs, return_inverse=True)
                    if uvv.size * uss.size > 4_000_000:       # too dense for a matrix
                        sel = self._greedy(gv, gs, gc)
                        out_v.append(uv[gv[sel]])
                        out_s.append(us[gs[sel]])
                        continue
                    M = np.full((uvv.size, uss.size), self.BIG)
                    M[vi_, si_] = gc
                    r, c = linear_sum_assignment(M)
                    keep = M[r, c] < self.BIG
                    out_v.append(uv[uvv[r[keep]]])
                    out_s.append(us[uss[c[keep]]])
        return np.concatenate(out_v), np.concatenate(out_s)

    # ---------------------------------------------------------------- PASS 0
    def _self_net(self, side, keys, prefix, what):
        free = self.s_free if side == "s" else self.v_free
        amt = self.s_amt if side == "s" else self.v_amt
        idx = np.flatnonzero(free & (keys != "") & (amt != 0))
        if idx.size < 2:
            return
        d = pd.DataFrame({"i": idx, "k": keys[idx], "a": amt[idx]})
        d = d[d.groupby("k")["i"].transform("size") > 1]
        if d.empty:
            return
        sums = d.groupby("k")["a"].transform("sum")
        for k, g in d[sums == 0].groupby("k", sort=False):
            self._commit_self_net(side, g["i"].to_numpy(), prefix,
                                  f"{what} '{k}': {len(g)} lines net to ₹0.00 "
                                  f"(gross ₹{np.abs(g['a']).sum() / 100:,.2f})")
        rest = d[sums != 0]
        pos = rest[rest.a > 0].copy()
        neg = rest[rest.a < 0].copy()
        if pos.empty or neg.empty:
            return
        pos["n"] = pos.groupby(["k", "a"]).cumcount()
        neg["a"] = -neg["a"]
        neg["n"] = neg.groupby(["k", "a"]).cumcount()
        for r in pos.merge(neg, on=["k", "a", "n"], suffixes=("_p", "_n")).itertuples():
            self._commit_self_net(side, np.array([r.i_p, r.i_n]), prefix + "P",
                                  f"{what} '{r.k}': duplicate & reversal of {_inr(int(r.a))} cancel out")

    def _commit_self_net(self, side, rows, prefix, reason):
        flags = []
        if side == "s":
            types = {self.s_type[i] for i in rows if self.s_type[i]}
            if len(types) > 1:
                flags.append(f"Mixed SAP document types {sorted(types)} in one self-netting group - "
                             f"verify it is not an invoice + payment")
            self.s_selfnet_tok.update(t for t in self.s_tok[rows] if t)
            self._commit([], rows, "Pass 0 (Self-Netting)", "Self-Netted", "SelfNet", reason, prefix,
                         flags, fixed_conf=100.0)
        else:
            self.v_selfnet_tok.update(t for t in self.v_tok[rows] if t)
            self._commit(rows, [], "Pass 0 (Self-Netting)", "Self-Netted", "SelfNet", reason, prefix,
                         flags, fixed_conf=100.0)

    def _pass_self_net(self):
        if not self.cfg.enable_self_netting:
            return
        n0 = len(self.records)
        self._self_net("s", self.s_doc, "P0_SAPDOC", "SAP Doc")
        s_ref_key = np.array([r.upper() if t else "" for r, t in zip(self.s_ref, self.s_tok)], dtype=object)
        self._self_net("s", s_ref_key, "P0_SAPREF", "SAP Ref")
        v_key = np.array([r.upper() if t else "" for r, t in zip(self.v_vch, self.v_tok)], dtype=object)
        self._self_net("v", v_key, "P0_VND", "Vendor Vch")
        self.log(f"Pass 0 self-netting: {len(self.records) - n0} group(s)")

    # ---------------------------------------------------------------- 1-to-1 passes
    def _single_candidates(self, tol_p, max_days, no_ref_days=None):
        e = np.empty(0, np.int64)
        vi = np.flatnonzero(self.v_free & (self.v_amt != 0))
        si = np.flatnonzero(self.s_free & (self.s_amt != 0))
        if vi.size == 0 or si.size == 0:
            return e, e, np.empty(0)
        t = -self.s_amt[si]
        order = np.argsort(t, kind="stable")
        ts, sord = t[order], si[order]
        va = self.v_amt[vi]
        lo = np.searchsorted(ts, va - tol_p, "left")
        hi = np.searchsorted(ts, va + tol_p, "right")
        outs = []
        for left, right in _window_pairs(lo, hi):
            v, s = vi[left], sord[right]
            dd = np.abs(self.v_day[v] - self.s_day[s])
            eq = (self.v_tc[v] >= 0) & (self.v_tc[v] == self.s_tc[s])
            ok = (dd <= max_days) if no_ref_days is None else ((dd <= no_ref_days) | (eq & (dd <= max_days)))
            ok &= self.compat[self.v_cat[v], self.s_cat[s]]
            if ok.any():
                v, s, dd, eq = v[ok], s[ok], dd[ok], eq[ok]
                diff = np.abs(self.v_amt[v] + self.s_amt[s])
                outs.append((v, s, (~eq) * 1e6 + diff * 1e3 + dd))
        if not outs:
            return e, e, np.empty(0)
        return (np.concatenate([o[0] for o in outs]), np.concatenate([o[1] for o in outs]),
                np.concatenate([o[2] for o in outs]))

    def _pass_singles(self, label, prefix, tol_p, max_days, no_ref_days=None, rounding=False,
                      timing=False, cap=100.0, cross=False):
        if cross:
            self.compat = self.loose
        try:
            cv, cs, cost = self._single_candidates(tol_p, max_days, no_ref_days)
        finally:
            self.compat = self.strict
        sv, ss = self._assign(cv, cs, cost)
        for v, s in zip(sv.tolist(), ss.tolist()):
            var_p = int(self.v_amt[v] + self.s_amt[s])
            dd = abs(self.v_day[v] - self.s_day[s])
            ref_state, flags = self._ref_info(v, s)
            ddt = f"{int(dd)}d" if dd == dd else "n/a"
            if var_p == 0:
                status, annex = "Matched", "Matched"
                reason = f"Exact amount match, dated {ddt} apart"
            else:
                status, annex = "Discrepancy", "Rounding Off"
                reason = f"Rounding difference ({_inr(var_p)}) within {ddt}"
            if timing and dd == dd and dd > self.cfg.wide_days:
                flags = flags + [f"Timing difference: same amount booked {int(dd)} days apart (cut-off / lag) - review"]
            if ref_state == "eq":
                reason += f"; reference agrees ({self.v_vch[v]})"
            if cross:
                flags = flags + [f"Cross-category match ({CAT_SHORT[self.v_cat[v]] or 'Unclassified'} vs "
                                 f"{CAT_SHORT[self.s_cat[s]] or 'Unclassified'}) - verify, possibly a combined journal"]
            self._commit([v], [s], label, annex, status, reason, prefix, flags,
                         cap=cap, ref_state=ref_state, day_gap=dd)
        self.log(f"{label}: {len(sv)} match(es)")

    # ---------------------------------------------------------------- grouped passes
    def _single_units(self, side, mask=None):
        free = self.v_free if side == "v" else self.s_free
        amt = self.v_amt if side == "v" else self.s_amt
        day = self.v_day if side == "v" else self.s_day
        tc = self.v_tc if side == "v" else self.s_tc
        sel = free & (amt != 0)
        if mask is not None:
            sel &= mask
        idx = np.flatnonzero(sel)
        cat = self.v_cat if side == "v" else self.s_cat
        return _Units(amt[idx], day[idx], tc[idx], cat[idx], idx.reshape(-1, 1))

    def _group_units(self, side, keys_list):
        free = self.v_free if side == "v" else self.s_free
        amt = self.v_amt if side == "v" else self.s_amt
        day = self.v_day if side == "v" else self.s_day
        tc = self.v_tc if side == "v" else self.s_tc
        catarr = self.v_cat if side == "v" else self.s_cat
        idx = np.flatnonzero(free & (amt != 0))
        groups, seen = [], set()
        for keys in keys_list:
            k = keys[idx]
            valid = k != ""
            if valid.sum() < 2:
                continue
            ser = pd.Series(idx[valid])
            for _, pos in ser.groupby(k[valid]).indices.items():
                if len(pos) > 1:
                    rows = ser.to_numpy()[pos]
                    sig = tuple(sorted(rows.tolist()))
                    if sig not in seen:
                        seen.add(sig)
                        groups.append(rows)
        a, d, t, ct = [], [], [], []
        for rows in groups:
            cc = catarr[rows]
            ct.append(int(cc[0]) if (cc == cc[0]).all() else UNK)
            a.append(int(amt[rows].sum()))
            dv = day[rows]
            dv = dv[~np.isnan(dv)]
            d.append(float(dv.min()) if dv.size else np.nan)
            tv = tc[rows]
            tv = tv[tv >= 0]
            t.append(int(tv[0]) if tv.size else -1)
        return _Units(np.array(a, np.int64), np.array(d, float), np.array(t, np.int64),
                      np.array(ct, np.int64), groups)

    def _unit_candidates(self, A, B, tol_p, pct, max_days, cat):
        if len(A) == 0 or len(B) == 0:
            return None
        t = -B.amt
        order = np.argsort(t, kind="stable")
        ts = t[order]
        if pct is None:
            tol = np.full(len(A), tol_p, dtype=np.int64)
        else:
            tol = np.ceil(np.abs(A.amt) * pct * 1.05).astype(np.int64)
        lo = np.searchsorted(ts, A.amt - tol, "left")
        hi = np.searchsorted(ts, A.amt + tol, "right")
        ka_l, kb_l, cost_l = [], [], []
        for left, right in _window_pairs(lo, hi):
            rb = order[right]
            dd = np.abs(A.day[left] - B.day[rb])
            diff = np.abs(A.amt[left] + B.amt[rb])
            ok = (dd <= max_days) & self.compat[A.cat[left], B.cat[rb]]
            if pct is None:
                ok &= diff <= tol_p
            else:
                ok &= diff <= pct * np.maximum(np.abs(A.amt[left]), np.abs(B.amt[rb]))
            if ok.any():
                la, rb, dd, diff = left[ok], rb[ok], dd[ok], diff[ok]
                eq = (A.tc[la] >= 0) & (A.tc[la] == B.tc[rb])
                ka_l.append(la)
                kb_l.append(rb)
                cost_l.append((~eq) * 1e6 + diff * 1e3 + dd)
        if not ka_l:
            return None
        ka, kb, cost = np.concatenate(ka_l), np.concatenate(kb_l), np.concatenate(cost_l)
        return ka, kb, cost, np.full(len(ka), cat)

    def _pass_grouped(self, label, prefix, max_days, tol_p=None, pct=None, v_mask=None,
                      s_min_group_net=None, cats=("gs", "sg", "gg"), cap=100.0, force_discrepancy=False,
                      pay_mode=False, disc_annex="Rounding Off"):
        vs = self._single_units("v", v_mask)
        ss = self._single_units("s")
        vg = self._group_units("v", [self.v_tok])
        sg = self._group_units("s", [self.s_doc, self.s_tok])
        if v_mask is not None and len(vg):
            keep = [k for k, r in enumerate(vg.rows) if v_mask[r].all()]
            vg = _Units(vg.amt[keep], vg.day[keep], vg.tc[keep], vg.cat[keep], [vg.rows[k] for k in keep])
        if s_min_group_net is not None and len(sg):
            keep = [k for k in range(len(sg)) if sg.amt[k] > s_min_group_net]
            sg = _Units(sg.amt[keep], sg.day[keep], sg.tc[keep], sg.cat[keep], [sg.rows[k] for k in keep])
        combos = {"gs": (vg, ss), "sg": (vs, sg), "gg": (vg, sg)}
        parts = []
        for cat in cats:
            res = self._unit_candidates(*combos[cat], tol_p, pct, max_days, cat)
            if res is not None:
                parts.append(res)
        if not parts:
            self.log(f"{label}: 0 match(es)")
            return
        ka = np.concatenate([p[0] for p in parts])
        kb = np.concatenate([p[1] for p in parts])
        cost = np.concatenate([p[2] for p in parts])
        cat = np.concatenate([p[3] for p in parts])
        n_ok = 0
        for c in np.argsort(cost, kind="stable").tolist():
            A, B = combos[str(cat[c])]
            vr, sr = A.rows[ka[c]], B.rows[kb[c]]
            if not (self.v_free[vr].all() and self.s_free[sr].all()):
                continue
            var_p = int(self.v_amt[vr].sum() + self.s_amt[sr].sum())
            dd = abs(A.day[ka[c]] - B.day[kb[c]])
            ref_state = "eq" if (A.tc[ka[c]] >= 0 and A.tc[ka[c]] == B.tc[kb[c]]) else \
                ("ne" if (A.tc[ka[c]] >= 0 and B.tc[kb[c]] >= 0) else "na")
            zero = var_p == 0 and not force_discrepancy
            status, annex = ("Matched", "Matched") if zero else ("Discrepancy", disc_annex)
            what = (f"Grouped SAP payment doc {_fmt_list([self.s_doc[i] for i in sr])}" if pay_mode
                    else "Grouped clearing")
            reason = (f"{what}: Vendor {len(vr)} line(s) vs SAP {len(sr)} line(s) within {int(dd)}d"
                      + ("" if var_p == 0 else f" (Diff: {_inr(var_p)})"))
            self._commit(vr, sr, label, annex, status, reason, prefix, cap=cap,
                         ref_state=ref_state, day_gap=dd)
            n_ok += 1
        self.log(f"{label}: {n_ok} match(es)")

    # ---------------------------------------------------------------- multi-receipt <-> payment
    def _pass_subset(self, label, prefix, tol_p, pct=None, force_discrepancy=False, cap=100.0,
                     min_amt_p=0, disc_annex="Rounding Off"):
        """Several vendor receipts that together equal ONE SAP payment document."""
        from itertools import combinations
        cfg = self.cfg
        s_idx = np.flatnonzero(self.s_free & (self.s_cat == PAY) & (self.s_amt != 0))
        if s_idx.size == 0:
            return
        docs: Dict[str, List[int]] = {}
        for i in s_idx.tolist():
            docs.setdefault(str(self.s_doc[i]) or f"__row{i}", []).append(i)
        pay_ok = self.compat[self.v_cat, PAY]
        n_ok = 0
        order = sorted(docs.items(), key=lambda kv: -abs(int(self.s_amt[kv[1]].sum())))
        for key, rows in order:
            rows = [r for r in rows if self.s_free[r]]
            if not rows:
                continue
            s_sum = int(self.s_amt[rows].sum())
            if s_sum == 0 or abs(s_sum) < min_amt_p:
                continue
            sd = self.s_day[rows]
            sd = sd[~np.isnan(sd)]
            if sd.size == 0:
                continue
            sday = float(sd.min())
            gap = np.abs(self.v_day - sday)
            cand = np.flatnonzero(self.v_free & pay_ok & (np.sign(self.v_amt) == -np.sign(s_sum)) & (gap <= cfg.subset_days))
            if cand.size < 2:
                continue
            if cand.size > cfg.subset_candidates:
                cand = cand[np.argsort(gap[cand], kind="stable")[:cfg.subset_candidates]]
            amts = self.v_amt[cand]
            target = -s_sum
            best = None
            for r in range(2, min(cfg.subset_max_items, cand.size) + 1):
                idx = np.array(list(combinations(range(cand.size), r)))
                sums = amts[idx].sum(axis=1)
                diff = np.abs(sums - target)
                lim = (pct * np.maximum(np.abs(sums), abs(target))) if pct is not None else tol_p
                ok = diff <= lim
                if ok.any():
                    k = int(np.argmin(np.where(ok, diff, np.iinfo(np.int64).max)))
                    if best is None or (int(diff[k]), r) < (best[0], best[1]):
                        best = (int(diff[k]), r, cand[idx[k]])
                    if best[0] == 0:
                        break
            if best is None:
                continue
            vm = best[2]
            var_p = int(self.v_amt[vm].sum()) + s_sum
            zero = var_p == 0 and not force_discrepancy
            dd = float(np.mean(np.abs(self.v_day[vm] - sday)))
            reason = (f"Multi-receipt: {len(vm)} vendor receipts ({_fmt_list([self.v_vch[i] for i in vm])}) "
                      f"vs SAP payment doc {key if not key.startswith('__row') else ''} "
                      f"({len(rows)} line(s)), within {int(dd)}d" + ("" if var_p == 0 else f" (Diff: {_inr(var_p)})"))
            self._commit(vm, rows, label, "Matched" if zero else disc_annex, "Matched" if zero else "Discrepancy",
                         reason, prefix, cap=cap, ref_state="na", day_gap=dd)
            n_ok += 1
        self.log(f"{label}: {n_ok} match(es)")

    # ---------------------------------------------------------------- TDS helpers
    def _tds_match(self, var_p, v, s):
        """Return (rate, base_rupees) if the variance equals rate x base (SAP WHT base,
        SAP amount or vendor amount) within tolerance, else None."""
        cfg = self.cfg
        if var_p == 0:
            return None
        bases = [abs(self.s_wht[s]) / 100.0 if self.s_wht[s] else abs(self.s_amt[s]) / 100.0,
                 abs(self.v_amt[v]) / 100.0]
        for base in bases:
            if base < cfg.tds_min_base:
                continue
            for r in cfg.tds_rates:
                if abs(abs(var_p) / 100.0 - round(base * r)) <= cfg.tds_tol:
                    return r, base
        return None

    # ---------------------------------------------------------------- PASS 2
    def _pass_reference(self):
        cfg = self.cfg
        vi = np.flatnonzero(self.v_free & (self.v_tc >= 0))
        si = np.flatnonzero(self.s_free & (self.s_tc >= 0))
        if vi.size == 0 or si.size == 0:
            return
        m = pd.DataFrame({"t": self.v_tc[vi], "v": vi}).merge(
            pd.DataFrame({"t": self.s_tc[si], "s": si}), on="t")
        v, s = m["v"].to_numpy(), m["s"].to_numpy()
        ok = np.sign(self.v_amt[v]) == -np.sign(self.s_amt[s])
        dd = np.abs(self.v_day[v] - self.s_day[s])
        ok &= dd <= cfg.ref_days
        ok &= self.compat[self.v_cat[v], self.s_cat[s]]
        v, s, dd = v[ok], s[ok], dd[ok]
        var = np.abs(self.v_amt[v] + self.s_amt[s])
        cost = np.minimum(var, 10 ** 9) * 1e3 + dd
        sv, ss = self._assign(v, s, cost)
        n = 0
        for v_, s_ in zip(sv.tolist(), ss.tolist()):
            var_p = int(self.v_amt[v_] + self.s_amt[s_])
            dd_ = abs(self.v_day[v_] - self.s_day[s_])
            direction = "Short-booked in SAP vs. Vendor invoice" if var_p > 0 else \
                "Over-booked in SAP vs. Vendor invoice"
            tds = self._tds_match(var_p, v_, s_)
            if var_p == 0:     # reference+sign agree and amounts equal (date gap > windows)
                self._commit([v_], [s_], "Pass 2 (Normalized Ref)", "Matched", "Matched",
                             f"Exact amount, same reference ({self.v_vch[v_]}), {int(dd_)}d apart",
                             "P2_REF", ref_state="eq", day_gap=dd_, cap=85.0)
            elif tds:
                rate, base = tds
                self._commit([v_], [s_], "Pass 3 (TDS Classified)", "Annexure 2(i)", "Discrepancy",
                             f"SAP booked net of {rate * 100:.1f}% TDS (base ₹{base:,.2f}); vendor booked gross "
                             f"(Ref '{self.v_tok[v_]}': {self.v_vch[v_]} vs {self.s_ref[s_]})",
                             "P3_TDS", flags=[f"{cfg.tds_label} net-booking"], ref_state="eq", day_gap=dd_, cap=85.0)
            else:
                self._commit([v_], [s_], "Pass 2 (Normalized Ref)", "Annexure 2(i)", "Discrepancy",
                             f"{direction} (Ref '{self.v_tok[v_]}': {self.v_vch[v_]} vs {self.s_ref[s_]}; "
                             f"diff {_inr(var_p)})", "P2_REF", ref_state="eq", day_gap=dd_, cap=85.0)
            n += 1
        self.log(f"Pass 2 (reference): {n} match(es)")

    # ---------------------------------------------------------------- PASS 2C (Same-Ref Multi-Line Aggregation)
    def _pass_ref_grouped_diff(self):
        """Aggregate remaining free lines on each side that share the same normalized reference
        token (e.g. split base + GST lines vs single invoice) and reconcile them."""
        vi = np.flatnonzero(self.v_free & (self.v_tc >= 0))
        si = np.flatnonzero(self.s_free & (self.s_tc >= 0))
        if vi.size == 0 or si.size == 0:
            return
        common = set(self.v_tc[vi].tolist()) & set(self.s_tc[si].tolist())
        n = 0
        for tc in sorted(common):
            vr = vi[self.v_tc[vi] == tc]
            sr = si[self.s_tc[si] == tc]
            if len(vr) == 1 and len(sr) == 1:
                continue  # already evaluated by 1-to-1 passes
            v_sum, s_sum = int(self.v_amt[vr].sum()), int(self.s_amt[sr].sum())
            if np.sign(v_sum) != -np.sign(s_sum):
                continue
            var_p = v_sum + s_sum
            vd = self.v_day[vr]; vd = vd[~np.isnan(vd)]
            sd = self.s_day[sr]; sd = sd[~np.isnan(sd)]
            dd = abs(float(vd.min()) - float(sd.min())) if vd.size and sd.size else np.nan
            tok = self.v_tok[vr[0]]
            if var_p == 0:
                self._commit(vr, sr, "Pass 2C (Ref Multi-Line)", "Matched", "Matched",
                             f"Split lines sharing Ref '{tok}' net to ₹0.00 ({len(vr)} Vendor vs {len(sr)} SAP)",
                             "P2C_REFC", ref_state="eq", day_gap=dd, cap=85.0)
            else:
                self._commit(vr, sr, "Pass 2C (Ref Multi-Line)", "Annexure 2(i)", "Discrepancy",
                             f"Split lines sharing Ref '{tok}' ({len(vr)} Vendor vs {len(sr)} SAP) have value mismatch "
                             f"(diff {_inr(var_p)})", "P2C_REFC", ref_state="eq", day_gap=dd, cap=80.0)
            n += 1
        self.log(f"Pass 2C (same-ref multi-line): {n} match(es)")

    # ---------------------------------------------------------------- PASS 2D (Same-Ref Sign Flip)
    def _pass_sign_flip(self):
        """Detect entries with the same reference and same absolute amount booked on the SAME
        sign/side (e.g. a Credit Note mistakenly posted as a Debit)."""
        vi = np.flatnonzero(self.v_free & (self.v_tc >= 0) & (self.v_amt != 0))
        si = np.flatnonzero(self.s_free & (self.s_tc >= 0) & (self.s_amt != 0))
        if vi.size == 0 or si.size == 0:
            return
        m = pd.DataFrame({"t": self.v_tc[vi], "a": self.v_amt[vi], "v": vi}).merge(
            pd.DataFrame({"t": self.s_tc[si], "a": self.s_amt[si], "s": si}), on=["t", "a"])
        if m.empty:
            return
        v, s = m["v"].to_numpy(), m["s"].to_numpy()
        dd = np.abs(self.v_day[v] - self.s_day[s])
        sv, ss = self._assign(v, s, dd)
        for v_, s_ in zip(sv.tolist(), ss.tolist()):
            dd_ = abs(self.v_day[v_] - self.s_day[s_])
            amt_s = _inr(abs(int(self.v_amt[v_])))
            self._commit([v_], [s_], "Pass 2D (Sign-Flip)", "Annexure 2(i)", "Discrepancy",
                         f"Wrong-side / sign-flip posting: Ref '{self.v_tok[v_]}' booked with SAME sign "
                         f"for {amt_s} in both Vendor and SAP",
                         "P2D_SIGN", flags=["Sign-flip: verify Debit vs Credit posting"],
                         ref_state="eq", day_gap=dd_, cap=75.0)
        self.log(f"Pass 2D (sign-flip): {len(sv)} match(es)")

    # ---------------------------------------------------------------- PASS 3
    def _pass_tds_same_date(self):
        cfg = self.cfg
        vi = np.flatnonzero(self.v_free & (self.v_amt != 0) & ~np.isnan(self.v_day))
        si = np.flatnonzero(self.s_free & (self.s_amt != 0) & ~np.isnan(self.s_day))
        if vi.size == 0 or si.size == 0:
            return
        m = pd.DataFrame({"d": self.v_day[vi].astype(np.int64), "v": vi}).merge(
            pd.DataFrame({"d": self.s_day[si].astype(np.int64), "s": si}), on="d")
        v, s = m["v"].to_numpy(), m["s"].to_numpy()
        ok = (np.sign(self.v_amt[v]) == -np.sign(self.s_amt[s])) & self.compat[self.v_cat[v], self.s_cat[s]]
        v, s = v[ok], s[ok]
        if v.size == 0:
            return
        var = self.v_amt[v] + self.s_amt[s]
        base = np.where(self.s_wht[s] != 0, np.abs(self.s_wht[s]), np.abs(self.s_amt[s])) / 100.0
        hit = np.zeros(v.size, bool)
        rate = np.zeros(v.size)
        for r in cfg.tds_rates:
            h = (np.abs(np.abs(var) / 100.0 - np.rint(base * r)) <= cfg.tds_tol) & \
                (base >= cfg.tds_min_base) & (var != 0) & ~hit
            rate[h] = r
            hit |= h
        v, s, var, base, rate = v[hit], s[hit], var[hit], base[hit], rate[hit]
        if v.size == 0:
            return
        rate_of = {(int(a), int(b)): (r, bb) for a, b, r, bb in zip(v, s, rate, base)}
        sv, ss = self._assign(v, s, np.abs(var) * 1.0)
        for v_, s_ in zip(sv.tolist(), ss.tolist()):
            r, bb = rate_of[(v_, s_)]
            ref_state, flags = self._ref_info(v_, s_)
            flags = flags + [f"{cfg.tds_label} net-booking"]
            self._commit([v_], [s_], "Pass 3 (TDS Classified)", "Annexure 2(i)", "Discrepancy",
                         f"Same-date Credit Note / Invoice booked net of {r * 100:.1f}% TDS in SAP "
                         f"(base ₹{bb:,.2f})", "P3_TDS", flags, cap=80.0, ref_state=ref_state, day_gap=0.0)
        self.log(f"Pass 3 (same-date TDS): {len(sv)} match(es)")

    # ---------------------------------------------------------------- unmatched
    def _suggestions(self):
        """Closest opposite-side free row by amount (within pct & days) for unmatched rows."""
        cfg = self.cfg
        out_v, out_s = {}, {}
        vi, si = np.flatnonzero(self.v_free), np.flatnonzero(self.s_free)
        if vi.size == 0 or si.size == 0:
            return out_v, out_s

        def nearest(a_idx, a_amt, a_day, b_idx, b_target, b_day):
            order = np.argsort(b_target, kind="stable")
            bt = b_target[order]
            pos = np.clip(np.searchsorted(bt, a_amt), 1, len(bt) - 1) if len(bt) > 1 else np.zeros(len(a_amt), int)
            if len(bt) > 1:
                left, right = pos - 1, pos
                pick = np.where(np.abs(bt[left] - a_amt) <= np.abs(bt[right] - a_amt), left, right)
            else:
                pick = pos
            j = order[pick]
            diff = np.abs(a_amt - b_target[j])
            dd = np.abs(a_day - b_day[j])
            ok = (diff <= cfg.suggest_pct * np.maximum(np.abs(a_amt), 1)) & ~(dd > cfg.suggest_days)
            return j, diff, ok

        j, diff, ok = nearest(vi, self.v_amt[vi], self.v_day[vi], si, -self.s_amt[si], self.s_day[si])
        for k in np.flatnonzero(ok):
            s = int(si[j[k]])
            out_v[int(vi[k])] = (f"SAP Doc {self.s_doc[s]} dated "
                                 f"{self.s_date[s].strftime('%Y-%m-%d') if pd.notna(self.s_date[s]) else 'n/a'}, "
                                 f"{_inr(int(self.s_amt[s]))} (diff {_inr(int(diff[k]))})")
        j, diff, ok = nearest(si, -self.s_amt[si], self.s_day[si], vi, self.v_amt[vi], self.v_day[vi])
        for k in np.flatnonzero(ok):
            v = int(vi[j[k]])
            out_s[int(si[k])] = (f"Vendor Vch {self.v_vch[v]} dated "
                                 f"{self.v_date[v].strftime('%Y-%m-%d') if pd.notna(self.v_date[v]) else 'n/a'}, "
                                 f"{_inr(int(self.v_amt[v]))} (diff {_inr(int(diff[k]))})")
        return out_v, out_s

    def _finalize_unmatched(self):
        cfg = self.cfg
        re_tds = re.compile(cfg.vendor_tds_pattern, re.I)
        re_rnd = re.compile(cfg.vendor_round_pattern, re.I)
        re_promo = re.compile(cfg.vendor_promo_pattern, re.I)
        re_cn = re.compile(cfg.vendor_cn_pattern, re.I)
        promo_types = {t.upper() for t in cfg.sap_promo_types}
        pay_types = {t.upper() for t in cfg.sap_payment_types}
        inv_types = {t.upper() for t in cfg.sap_invoice_types}
        sug_v, sug_s = self._suggestions()

        def tok_map(tok, free):
            d = {}
            for i in np.flatnonzero(free & (tok != "")).tolist():
                d.setdefault(tok[i], []).append(i)
            return d

        s_map, v_map = tok_map(self.s_tok, self.s_free), tok_map(self.v_tok, self.v_free)

        for i in np.flatnonzero(self.v_free).tolist():
            narr = self.v_narr[i]
            tok = self.v_tok[i]
            net = int(self.v_amt[i])
            cat = self.v_cat[i]
            flags = []
            if re_rnd.search(narr):
                annex, reason = "Rounding Off", "Vendor Rounded Off / write-off journal not recorded in SAP"
            elif cat == PAY:
                annex, reason = "Annexure 1", "Payment / Receipt entry recorded in Vendor books, not posted/found in SAP"
            elif cat == CNOTE or re_cn.search(narr):
                annex, reason = "Annexure 3", "Vendor Credit Note / Sales Return could not be traced one-to-one with SAP"
            elif re_tds.search(narr):
                annex, reason = "Annexure 2(iii)", f"Vendor {cfg.tds_label} receivable journal not in SAP (offsets net-of-TDS bookings)"
            elif re_promo.search(narr):
                annex, reason = "Annexure 3", "Vendor Promo/Discount entry could not be traced one-to-one with SAP"
            elif net < 0:
                annex, reason = "Annexure 1", "Vendor Receipt / Credit entry recorded in Vendor books, not posted/found in SAP"
            else:
                annex, reason = "Annexure 2(iii)", "Vendor Sales / Debit entry recorded in Vendor books, not posted/found in SAP"

            if tok and tok in self.s_selfnet_tok:
                flags.append("SAP booked AND reversed this reference (self-netted in SAP) - vendor still carries it")
            elif tok and tok in s_map:
                j = s_map[tok][0]
                flags.append(f"Same reference exists in SAP (Doc {self.s_doc[j]}, {_inr(int(self.s_amt[j]))}) "
                             f"but could not be traced 1-to-1 - check sign / amount / date gap")
                if annex == "Annexure 2(iii)":
                    annex = "Annexure 3"
            if np.isnan(self.v_day[i]):
                flags.append("Missing date")
            self._commit([i], [], "Unmatched (Vendor Only)", annex, "Unmatched", reason, "UNM_V", flags)
            self.records[-1]["Suggestion"] = sug_v.get(i, "")

        for i in np.flatnonzero(self.s_free).tolist():
            doc_t = self.s_type[i].upper()
            tok = self.s_tok[i]
            cat = self.s_cat[i]
            flags = []
            if doc_t in promo_types:
                annex = "Annexure 3"
                reason = f"SAP Promo/Marketing Debit Note ({doc_t}: {self.s_narr[i]}) could not be traced one-to-one in Vendor books"
            elif cat == CNOTE or (doc_t in inv_types and self.s_amt[i] > 0):
                annex = "Annexure 3"
                reason = f"SAP Debit/Credit Note ({doc_t or 'n/a'}) could not be traced one-to-one in Vendor books"
            elif doc_t in pay_types:
                annex = "Annexure 2(ii)"
                reason = "SAP Payment / clearing entry not recorded in Vendor books"
            else:
                annex = "Annexure 2(ii)"
                reason = f"Entry posted in SAP ({doc_t or 'n/a'}) not recorded in Vendor books"

            if tok and tok in self.v_selfnet_tok:
                flags.append("Vendor booked AND reversed this reference (self-netted at vendor)")
            elif tok and tok in v_map:
                j = v_map[tok][0]
                flags.append(f"Same reference exists at vendor (Vch {self.v_vch[j]}, {_inr(int(self.v_amt[j]))}) "
                             f"but could not be traced 1-to-1 - check sign / amount / date gap")
                annex = "Annexure 3"
            if np.isnan(self.s_day[i]):
                flags.append("Missing date")
            self._commit([], [i], "Unmatched (SAP Only)", annex, "Unmatched", reason, "UNM_S", flags)
            self.records[-1]["Suggestion"] = sug_s.get(i, "")

    # ---------------------------------------------------------------- run
    def run(self) -> ReconResult:
        cfg = self.cfg
        p = lambda x: int(round(x * 100))
        self._detect_duplicates()
        self._pass_self_net()
        self._pass_singles(f"Pass 1A (Exact Amt <={cfg.strict_days}d)", "P1A", 0, cfg.strict_days)
        self._pass_grouped("Pass 1B (Grouped Clearing)", "P1B_GRP", cfg.group_days, tol_p=p(cfg.group_tol))
        self._pass_subset("Pass 1B (Multi-Receipt vs Payment)", "P1B_MULTI", p(cfg.group_tol))
        self._pass_singles(f"Pass 1B (Exact Amt <={cfg.wide_days}d)", "P1B", 0, cfg.wide_days)
        self._pass_singles(f"Pass 1C (Rounding <=₹{cfg.rounding_tol:g})", "P1C_RND", p(cfg.rounding_tol),
                           cfg.rounding_days, rounding=True)
        self._pass_singles("Pass 1D (Exact Amt - Timing Gap)", "P1D_TIM", 0, cfg.timing_days_with_ref,
                           no_ref_days=cfg.timing_days_no_ref, timing=True, cap=70.0)
        self._pass_reference()
        self._pass_ref_grouped_diff()
        self._pass_sign_flip()
        vmask = self.v_amt < -p(cfg.grp_pay_min)
        self._pass_grouped("Pass 2B (Grouped Payment Diff)", "P2B_GRP", cfg.grp_pay_days, pct=cfg.grp_pay_pct,
                           v_mask=vmask, s_min_group_net=p(cfg.grp_pay_min), cats=("sg",), cap=65.0,
                           force_discrepancy=True, pay_mode=True, disc_annex="Annexure 3")
        self._pass_subset("Pass 2B (Multi-Receipt Payment Diff)", "P2B_MULTI", 0, pct=cfg.grp_pay_pct,
                          force_discrepancy=True, cap=65.0, min_amt_p=p(cfg.grp_pay_min), disc_annex="Annexure 3")
        self._pass_tds_same_date()
        if cfg.enable_category_guard:
            self._pass_singles("Pass 1E (Cross-Category Exact - Review)", "P1E_XCAT", 0, cfg.wide_days,
                               cap=40.0, cross=True)
        self._finalize_unmatched()
        return self._build_result()

    # ---------------------------------------------------------------- result
    def _build_result(self) -> ReconResult:
        cfg = self.cfg
        checks: List[Tuple[str, bool, str]] = []
        rec = pd.DataFrame(self.records)

        ok_v = bool((self.v_rec >= 0).all())
        ok_s = bool((self.s_rec >= 0).all())
        checks.append(("Every vendor row sits in exactly one record", ok_v, f"{len(self.v)} rows"))
        checks.append(("Every SAP row sits in exactly one record", ok_s, f"{len(self.s)} rows"))
        v_cnt = sum(len(r) for r in rec["V_Rows"]) if len(rec) else 0
        s_cnt = sum(len(r) for r in rec["S_Rows"]) if len(rec) else 0
        checks.append(("No row appears in two records", v_cnt == len(self.v) and s_cnt == len(self.s),
                       f"vendor {v_cnt}/{len(self.v)}, SAP {s_cnt}/{len(self.s)}"))
        total_p = int(self.v_amt.sum() + self.s_amt.sum())
        rec_p = int(rec["Var_P"].sum()) if len(rec) else 0
        checks.append(("Sum of record variances == total book difference", rec_p == total_p,
                       f"{_inr(rec_p)} vs {_inr(total_p)}"))
        matched_nonzero = int(((rec["Status"].isin(["Matched", "SelfNet"])) & (rec["Var_P"] != 0)).sum()) if len(rec) else 0
        checks.append(("All 'Matched'/'Self-Netted' records have zero variance", matched_nonzero == 0,
                       f"{matched_nonzero} offending"))
        failed = [c for c in checks if not c[1]]
        if failed:
            raise ReconciliationIntegrityError("Integrity check failed: " + "; ".join(f"{n} ({d})" for n, _, d in failed))

        # ageing
        all_dates = pd.concat([self.v["Date"], self.s["Date"]]).dropna()
        as_of = pd.Timestamp(cfg.as_of_date) if cfg.as_of_date else (all_dates.max() if len(all_dates) else pd.NaT)
        if len(rec) and pd.notna(as_of):
            first = rec["Vendor_Date"].where(rec["Vendor_Date"].notna(), rec["SAP_Date"])
            age = (as_of - first).dt.days
            open_mask = rec["Annexure"].isin([k for k, *_ in ANNEX_SPECS])
            rec["Age_Days"] = age.where(open_mask)
            old = open_mask & (rec["Age_Days"] > cfg.aging_flag_days)
            rec.loc[old, "Flags"] = (rec.loc[old, "Flags"] + " | ") + f"Aged > {cfg.aging_flag_days} days"
            rec["Flags"] = rec["Flags"].str.strip(" |")

        if len(rec):
            rec["__d"] = rec["Vendor_Date"].where(rec["Vendor_Date"].notna(), rec["SAP_Date"])
            rec = rec.sort_values(["Annexure", "__d", "Match_ID"], kind="stable").drop(columns="__d")
            rec["Match_Key"] = rec["Match_Key"] + "-" + rec.groupby("Match_Key").cumcount().astype(str)
            rec = rec.reset_index(drop=True)

        label = {"Matched": "Matched", "SelfNet": "Self-Netted", "Discrepancy": "Discrepancy", "Unmatched": "Unmatched"}
        v_res = self.v.copy()
        v_res["Ref_Token"] = self.v_tok
        v_res["Category"] = [CAT_SHORT[c] or "Unclassified" for c in self.v_cat]
        v_res["Match_Status"] = [label[x] for x in self.v_status]
        v_res["Match_Pass"], v_res["Match_ID"] = self.v_pass, self.v_mid
        v_res["Flags"] = [" | ".join(dict.fromkeys(f)) for f in self.v_flags]
        s_res = self.s.copy()
        s_res["Ref_Token"] = self.s_tok
        s_res["Category"] = [CAT_SHORT[c] or "Unclassified" for c in self.s_cat]
        s_res["Match_Status"] = [label[x] for x in self.s_status]
        s_res["Match_Pass"], s_res["Match_ID"] = self.s_pass, self.s_mid
        s_res["Flags"] = [" | ".join(dict.fromkeys(f)) for f in self.s_flags]

        if len(rec):
            ps = rec.groupby("Pass").agg(Records=("Match_ID", "count"),
                                         Vendor_Rows=("V_Rows", lambda x: sum(len(i) for i in x)),
                                         SAP_Rows=("S_Rows", lambda x: sum(len(i) for i in x)),
                                         Abs_Variance=("Variance", lambda x: float(np.abs(x).sum())),
                                         Avg_Confidence=("Confidence", "mean")).reset_index()
        else:
            ps = pd.DataFrame(columns=["Pass", "Records", "Vendor_Rows", "SAP_Rows", "Abs_Variance", "Avg_Confidence"])
        return ReconResult(v_res, s_res, rec, 0.0, list(self.warnings), checks, ps, cfg, as_of)


def run_waterfall_reconciliation(v_df, s_df, cfg: Optional[ReconConfig] = None, log=None) -> ReconResult:
    return Reconciler(v_df, s_df, cfg, log).run()


def reconcile_workbook(path: str, vendor_sheet: str, sap_sheet: str, cfg: Optional[ReconConfig] = None,
                       log: Optional[Callable[[str], None]] = None) -> ReconResult:
    """Load both sheets, reconcile, and return the result (nothing is written)."""
    cfg = cfg or ReconConfig()
    log = log or (lambda m: None)
    xls = pd.ExcelFile(path)
    v, vendor_ob, w1 = load_normalized_vendor_ledger(xls, vendor_sheet, cfg)
    s, sap_ob, w2 = load_sap_data(xls, sap_sheet, cfg)
    ob_diff = round(vendor_ob + sap_ob, 2)
    log(f"Loaded vendor rows: {len(v)} (OB ₹{vendor_ob:,.2f}) | SAP rows: {len(s)} (OB ₹{sap_ob:,.2f}) | OB Diff: ₹{ob_diff:,.2f}")
    res = Reconciler(v, s, cfg, log).run()
    res.vendor_ob = vendor_ob
    res.sap_ob = sap_ob
    res.ob_amt = ob_diff
    res.warnings = w1 + w2 + res.warnings
    return res


# ==============================================================================
# 4. EXCEL EXPORT  (xlsxwriter: fast, cached formula values, validation, charts)
# ==============================================================================
ANNEX_SPECS = [
    ("Annexure 1", "Annexure 1 - Vendor Payments",
     "Payment / Receipt entries recorded in the books of Vendor, however not posted/found in SAP",
     "Payment entry recorded in the books of Vendor, however entry not posted/found in SAP"),
    ("Annexure 2(i)", "Annexure 2(i) - Invoice Diffs",
     "Mismatch in invoice / credit-note amounts observed between SAP records and vendor data (incl. TDS & sign-flips)",
     "Mismatch in invoice amounts observed between SAP records and vendor data"),
    ("Annexure 2(ii)", "Annexure 2(ii) - SAP Only",
     "Entry posted in SAP not recorded in the books of vendor",
     "Entry posted in SAP not recorded in the books of vendor"),
    ("Annexure 2(iii)", "Annexure 2(iii) - Vendor Only",
     "Entry recorded in the books of Vendor (invoices, TDS), however not posted/found in SAP",
     "Entry recorded in the books of Vendor, however entry not posted/found in SAP"),
    ("Annexure 3", "Annexure 3 - Untraced 1-to-1",
     "Amounts that could not be traced one-to-one between the vendor ledger and SAP (Credit/Debit Notes, Promos, Ambiguous Refs)",
     "Amounts could not be traced one-to-one with the vendor master and SAP"),
    ("Rounding Off", "Rounding Off",
     "Rounding off differences (Pass 1C tolerance & Vendor rounding journals)",
     "Rounding off"),
]
MATCHED_SHEET = "Matched Items (₹0 Diff)"
SELFNET_SHEET = "Self-Netted (Review)"
FLAGGED_SHEET = "Flagged Items"
VENDOR_SHEET_OUT = "Normalized Vendor Ledger"
SAP_SHEET_OUT = "Tagged SAP Ledger"
STATUS_LIST = ["Auto", "Matched (Set Off)", "Discrepancy", "Ignore / Exclude"]

# (field, header, kind, width)
REC_COLS = [
    ("Match_ID", "Match ID", "text", 14), ("Match_Key", "Match Key", "text", 14),
    ("Pass", "Waterfall Pass", "text", 28), ("Category", "Category", "text", 18),
    ("Confidence", "Confidence %", "int", 11),
    ("Vendor_Date", "Vendor Date", "date", 12), ("Vendor_Vch", "Vendor Vch No", "text", 16),
    ("Vendor_Narration", "Vendor Narration", "text", 40), ("Vendor_Net", "Vendor Net (₹)", "money", 16),
    ("SAP_Date", "SAP Date", "date", 12), ("SAP_Doc", "SAP Doc No", "text", 16),
    ("SAP_Ref", "SAP Reference", "text", 18), ("SAP_Narration", "SAP Narration", "text", 36),
    ("SAP_Net", "SAP Net (₹)", "money", 16), ("Variance", "Net Variance (₹)", "formula", 16),
    ("Reason", "Reason for Discrepancy", "text", 56), ("Flags", "Flags / Review Notes", "text", 48),
    ("Suggestion", "Closest Counterpart (unmatched)", "text", 46), ("Age_Days", "Age (days)", "int", 9),
    ("Vendor_Src_Rows", "Vendor Src Row", "text", 12), ("SAP_Src_Rows", "SAP Src Row", "text", 12),
]
WB_SHEET = "Open Items Workbench"
MANUAL_COLS = [("Manual Status (Editable)", 20), ("Group ID (Editable)", 14), ("Manual Offset (₹)", 16),
               ("Remark (Editable)", 34), ("Group Net (₹)", 16), ("Group Check", 22), ("Active Variance (₹)", 18)]
OVERRIDE_HEADERS = {"status": "Manual Status (Editable)", "group": "Group ID (Editable)",
                    "offset": "Manual Offset (₹)", "remark": "Remark (Editable)"}


def load_previous_overrides(path: str) -> Dict[str, dict]:
    """Read manual status / group / offset / remark from a previous output so they survive a re-run."""
    import openpyxl
    out: Dict[str, dict] = {}
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    for ws in wb.worksheets:
        if ws.title != WB_SHEET and not ws.title.startswith("Annexure"):
            continue
        rows = ws.iter_rows(min_row=4, values_only=True)
        hdr = next(rows, None)
        if not hdr or "Match Key" not in hdr or OVERRIDE_HEADERS["status"] not in hdr:
            continue
        ix = {h: i for i, h in enumerate(hdr) if h}
        g = lambda r, name: r[ix[OVERRIDE_HEADERS[name]]] if OVERRIDE_HEADERS[name] in ix else None
        for r in rows:
            key = r[ix["Match Key"]]
            if key in (None, "", "TOTAL"):
                continue
            try:
                off = float(g(r, "offset") or 0.0)
            except (TypeError, ValueError):
                off = 0.0
            ov = {"status": str(g(r, "status") or "Auto"), "group": str(g(r, "group") or "").strip(),
                  "offset": off, "remark": str(g(r, "remark") or "")}
            if ov["status"] != "Auto" or ov["offset"] or ov["group"] or ov["remark"]:
                out[str(key)] = ov
    wb.close()
    return out


def export_workbook(res: ReconResult, output_path: str, overrides: Optional[Dict[str, dict]] = None,
                    source_info: Optional[Dict[str, str]] = None) -> Dict[str, float]:
    import xlsxwriter
    from xlsxwriter.utility import xl_col_to_name

    cfg, rec, v_res, s_res = res.cfg, res.rec_df, res.v_res, res.s_res
    vendor_ob, sap_ob, ob_amt = res.vendor_ob, res.sap_ob, res.ob_amt
    overrides = overrides or {}
    try:
        with open(output_path, "ab"):
            pass
    except PermissionError:
        raise PermissionError(f"Cannot write '{output_path}'. Close it in Excel (or choose another folder) and retry.")

    wb = xlsxwriter.Workbook(output_path, {"nan_inf_to_errors": True, "strings_to_numbers": False,
                                           "strings_to_formulas": False})
    wb.set_properties({"title": "Vendor vs SAP Reconciliation", "comments": f"vendor_sap_recon v{__version__}"})

    NAVY, SLATE, ZEBRA, TOT, SUB, BORDER = "#1B365D", "#2C5282", "#F7FAFC", "#E2E8F0", "#EDF2F7", "#CBD5E1"
    GREEN_BG, GREEN_FG, RED, LINK, INPUT = "#E6F4EA", "#137333", "#C5221F", "#1D4ED8", "#FFFBEB"
    CURR = '₹#,##0.00;[Red]-₹#,##0.00;"-"'
    _fc: Dict[tuple, object] = {}

    def fm(**kw):
        key = tuple(sorted(kw.items()))
        if key not in _fc:
            _fc[key] = wb.add_format({"font_name": "Calibri", "font_size": 10, "font_color": "#1F2937", **kw})
        return _fc[key]

    _cf: Dict[tuple, object] = {}

    def cell_fmt(kind, zebra=False, **extra):
        ck = (kind, zebra, tuple(sorted(extra.items())))
        if ck in _cf:
            return _cf[ck]
        base = {"border": 1, "border_color": BORDER}
        if zebra:
            base["bg_color"] = ZEBRA
        if kind == "money":
            base.update(num_format=CURR, align="right")
        elif kind == "date":
            base.update(num_format="yyyy-mm-dd", align="center")
        elif kind == "int":
            base.update(num_format="#,##0", align="center")
        base.update(extra)
        _cf[ck] = fm(**base)
        return _cf[ck]

    def banner(ws, title, sub, ncols):
        ws.merge_range(0, 0, 0, ncols - 1, title, fm(bold=True, font_size=14, font_color="#FFFFFF", bg_color=NAVY,
                                                      indent=1, valign="vcenter"))
        ws.merge_range(1, 0, 1, ncols - 1, sub, fm(italic=True, font_color=TOT, bg_color=NAVY, indent=1, valign="vcenter"))
        ws.set_row(0, 28)
        ws.set_row(1, 18)

    hdr_fmt = fm(bold=True, font_color="#FFFFFF", bg_color=SLATE, border=1, border_color=BORDER,
                 align="center", valign="vcenter", text_wrap=True)
    tot_fmt = lambda kind="text": fm(bold=True, bg_color=TOT, top=1, bottom=6, left=1, right=1, border_color=NAVY,
                                    **({"num_format": CURR, "align": "right"} if kind == "money" else {}))

    def put(ws, r, c, val, kind, zebra):
        f = cell_fmt(kind, zebra)
        if val is None or (not isinstance(val, str) and pd.isna(val)):
            ws.write_blank(r, c, None, f)
        elif kind == "date":
            ws.write_datetime(r, c, pd.Timestamp(val).to_pydatetime(), f)
        elif kind in ("money", "int"):
            ws.write_number(r, c, float(val), f)
        else:
            ws.write_string(r, c, str(val)[:32000], f)

    def link(ws, r, c, text, sheet):
        ws.write_url(r, c, f"internal:'{sheet}'!A1", fm(italic=True, underline=1, font_color=LINK), string=text)

    # ------------------------------------------------------------------ pre-create sheets in final order
    ws_lead = wb.add_worksheet("Lead Sheet")
    ws_wb = wb.add_worksheet(WB_SHEET)
    annex_sheets = {k: wb.add_worksheet(n) for k, n, _, _ in ANNEX_SPECS}
    ws_matched = wb.add_worksheet(MATCHED_SHEET)
    ws_self = wb.add_worksheet(SELFNET_SHEET)
    ws_flag = wb.add_worksheet(FLAGGED_SHEET)
    ws_v = wb.add_worksheet(VENDOR_SHEET_OUT)
    ws_s = wb.add_worksheet(SAP_SHEET_OUT)
    ws_log = wb.add_worksheet("Run Log & Parameters")
    for w, col in ((ws_lead, NAVY), (ws_wb, "#6B46C1"), (ws_matched, GREEN_FG), (ws_self, "#B7791F"), (ws_flag, RED)):
        w.set_tab_color(col)

    # ------------------------------------------------------------------ record tabs
    def write_record_tab(ws, sheet, subtitle, df, workbench=False):
        cols = ([("Annexure", "Annexure", "text", 16)] if workbench else []) + REC_COLS
        fi = {f: i for i, (f, _, _, _) in enumerate(cols)}
        nb = len(cols)
        Lv, Ls, Lvar = (xl_col_to_name(fi[f]) for f in ("Vendor_Net", "SAP_Net", "Variance"))
        LA = xl_col_to_name(fi["Annexure"]) if workbench else None
        mc = [xl_col_to_name(nb + i) for i in range(len(MANUAL_COLS))]
        C_STAT, C_GRP, C_OFF, C_REM, C_GN, C_GC, C_ACT = mc
        headers = [h for _, h, _, _ in cols] + ([m for m, _ in MANUAL_COLS] if workbench else [])
        banner(ws, sheet, subtitle, len(headers))
        ws.freeze_panes(4, 3)
        link(ws, 2, 0, "← Back to Lead Sheet", "Lead Sheet")
        if workbench:
            ws.write_string(2, 2, "HOW TO: filter any column, then (a) pick a Status for single-row set-off, or (b) type the SAME "
                                  "Group ID on a vendor row and an SAP row - the whole group clears when its Group Net is ₹0.00. "
                                  "Use Offset for partial adjustments. The Lead Sheet updates instantly.",
                            fm(italic=True, font_color=RED))
        for c, h in enumerate(headers):
            ws.write_string(3, c, h, hdr_fmt)
        ws.set_row(3, 28)
        for c, (_, _, _, w) in enumerate(cols):
            ws.set_column(c, c, w)
        if workbench:
            for j, (_, w) in enumerate(MANUAL_COLS):
                ws.set_column(nb + j, nb + j, w)
        n = len(df)
        tot_r = 4 + n
        last = tot_r
        by = {}
        sums = {"Vendor_Net": 0.0, "SAP_Net": 0.0, "Variance": 0.0, "off": 0.0, "act": 0.0}
        if n:
            ovs = [overrides.get(k, {}) for k in df["Match_Key"]] if workbench else [{}] * n
            gnet: Dict[str, float] = {}
            if workbench:
                for var, ov in zip(df["Variance"].tolist(), ovs):
                    if ov.get("group"):
                        gnet[ov["group"]] = round(gnet.get(ov["group"], 0.0) + round(float(var), 2) + ov.get("offset", 0.0), 2)
            for k, row in enumerate(df.itertuples(index=False)):
                r = 4 + k
                z = (r + 1) % 2 == 1
                ex = r + 1
                for c, (f, _, kind, _) in enumerate(cols):
                    val = getattr(row, f)
                    if f == "Variance":
                        ws.write_formula(r, c, f"={Lv}{ex}+{Ls}{ex}", cell_fmt("money", z), round(float(val), 2))
                    else:
                        put(ws, r, c, val, kind, z)
                var_val = round(float(row.Variance), 2)
                sums["Vendor_Net"] += float(row.Vendor_Net)
                sums["SAP_Net"] += float(row.SAP_Net)
                sums["Variance"] += var_val
                if workbench:
                    ov = ovs[k]
                    status, grp, off, rem = ov.get("status", "Auto"), ov.get("group", ""), ov.get("offset", 0.0), ov.get("remark", "")
                    inp = dict(bg_color=INPUT)
                    ws.write_string(r, nb, status, cell_fmt("text", False, bold=True, align="center", **inp))
                    ws.write_string(r, nb + 1, grp, cell_fmt("text", False, align="center", **inp))
                    ws.write_number(r, nb + 2, float(off), cell_fmt("money", False, **inp))
                    ws.write_string(r, nb + 3, rem, cell_fmt("text", False, **inp))
                    gn = gnet.get(grp) if grp else None
                    ws.write_formula(
                        r, nb + 4,
                        f'=IF({C_GRP}{ex}="","",ROUND(SUMIF({C_GRP}$5:{C_GRP}${last},{C_GRP}{ex},{Lvar}$5:{Lvar}${last})'
                        f'+SUMIF({C_GRP}$5:{C_GRP}${last},{C_GRP}{ex},{C_OFF}$5:{C_OFF}${last}),2))',
                        cell_fmt("money", z), "" if gn is None else gn)
                    chk = "" if gn is None else ("✔ nets to 0" if abs(gn) < 0.005 else f"✖ off by {gn:,.2f}")
                    ws.write_formula(r, nb + 5,
                                     f'=IF({C_GRP}{ex}="","",IF(ABS({C_GN}{ex})<0.005,"✔ nets to 0","✖ off by "&TEXT({C_GN}{ex},"#,##0.00")))',
                                     cell_fmt("text", z, align="center"), chk)
                    if status in ("Matched (Set Off)", "Ignore / Exclude") or (gn is not None and abs(gn) < 0.005):
                        active = 0.0
                    else:
                        active = round(var_val + off, 2)
                    ws.write_formula(
                        r, nb + 6,
                        f'=IF(OR({C_STAT}{ex}="Matched (Set Off)",{C_STAT}{ex}="Ignore / Exclude"),0,'
                        f'IF({C_GRP}{ex}="",{Lvar}{ex}+{C_OFF}{ex},IF(ABS({C_GN}{ex})<0.005,0,{Lvar}{ex}+{C_OFF}{ex})))',
                        cell_fmt("money", z, bold=True), active)
                    sums["off"] += off
                    sums["act"] += active
                    d = by.setdefault(row.Annexure, {"act": 0.0, "var": 0.0, "n": 0})
                    d["act"] = round(d["act"] + active, 2)
                    d["var"] = round(d["var"] + var_val, 2)
                    d["n"] += 1
        ws.write_string(tot_r, 0, "TOTAL", tot_fmt())
        money = {fi["Vendor_Net"]: (Lv, sums["Vendor_Net"]), fi["SAP_Net"]: (Ls, sums["SAP_Net"]),
                 fi["Variance"]: (Lvar, sums["Variance"])}
        if workbench:
            money[nb + 2] = (C_OFF, sums["off"])
            money[nb + 6] = (C_ACT, sums["act"])
        for c in range(1, len(headers)):
            if c in money:
                colname, val = money[c]
                if n:
                    ws.write_formula(tot_r, c, f"=SUM({colname}5:{colname}{tot_r})", tot_fmt("money"), round(val, 2))
                else:
                    ws.write_number(tot_r, c, 0.0, tot_fmt("money"))
            else:
                ws.write_blank(tot_r, c, None, tot_fmt())
        if n:
            ws.autofilter(3, 0, tot_r - 1, len(headers) - 1)
            ci = fi["Confidence"]
            ws.conditional_format(4, ci, tot_r - 1, ci, {
                "type": "3_color_scale", "min_color": "#F8B4B4", "mid_color": "#FEF3C7", "max_color": "#C6F6D5",
                "min_type": "num", "min_value": 40, "mid_type": "num", "mid_value": 75, "max_type": "num", "max_value": 100})
            if workbench:
                ws.data_validation(4, nb, tot_r - 1, nb, {"validate": "list", "source": STATUS_LIST})
                ws.conditional_format(4, 0, tot_r - 1, len(headers) - 1, {
                    "type": "formula",
                    "criteria": f'=OR(${C_STAT}5="Matched (Set Off)",${C_STAT}5="Ignore / Exclude",AND(${C_GRP}5<>"",${C_GC}5="✔ nets to 0"))',
                    "format": wb.add_format({"bg_color": GREEN_BG})})
                ws.conditional_format(4, nb + 5, tot_r - 1, nb + 5, {
                    "type": "text", "criteria": "begins with", "value": "✖",
                    "format": wb.add_format({"bg_color": "#FDE8E8", "font_color": RED, "bold": True})})
        ws.set_landscape()
        ws.fit_to_pages(1, 0)
        return {"tot_row": tot_r + 1, "last": last, "n": n, "by": by, "var": round(sums["Variance"], 2),
                "act": round(sums["act"], 2), "cols": {"annex": LA, "var": Lvar, "act": C_ACT}}

    open_df = rec[rec["Annexure"].isin([k for k, *_ in ANNEX_SPECS])].reset_index(drop=True) if len(rec) else rec
    wbinfo = write_record_tab(ws_wb, WB_SHEET,
                              "ALL open items from Annexures & Rounding Off in one place - set-offs, groups and remarks are entered HERE only",
                              open_df, workbench=True)
    info = {}
    for key, sheet, sub, _ in ANNEX_SPECS:
        sub_df = rec[rec["Annexure"] == key].reset_index(drop=True) if len(rec) else rec
        write_record_tab(annex_sheets[key], sheet, sub + "  |  manual set-offs: use 'Open Items Workbench'", sub_df)
        d = wbinfo["by"].get(key, {"act": 0.0, "var": 0.0, "n": 0})
        info[key] = {"act": d["act"], "var": d["var"], "n": d["n"]}
    matched_df = rec[rec["Annexure"] == "Matched"].reset_index(drop=True) if len(rec) else rec
    write_record_tab(ws_matched, MATCHED_SHEET, "100% reconciled transactions (₹0 variance) - review Flags for timing / reference / cross-category notes",
                     matched_df)
    self_df = rec[rec["Annexure"] == "Self-Netted"].reset_index(drop=True) if len(rec) else rec
    write_record_tab(ws_self, SELFNET_SHEET, "Net to ₹0 inside ONE book (reversals / duplicates). Not paired with the other ledger - verify they are genuine",
                     self_df)
    flag_df = rec[rec["Flags"].astype(str).str.len() > 0].reset_index(drop=True) if len(rec) else rec
    write_record_tab(ws_flag, FLAGGED_SHEET, "Every record carrying a review flag (duplicates, reference mismatches, timing gaps, cross-category, aged items ...)",
                     flag_df)

    # ------------------------------------------------------------------ source tabs
    def write_source_tab(ws, title, sub, df, spec):
        banner(ws, title, sub, len(spec))
        ws.freeze_panes(4, 0)
        for c, (_, h, _, w) in enumerate(spec):
            ws.write_string(3, c, h, hdr_fmt)
            ws.set_column(c, c, w)
        n = len(df)
        letters = {f: xl_col_to_name(i) for i, (f, _, _, _) in enumerate(spec)}
        cols = {f: df[f].tolist() if f in df else [None] * n for f, _, _, _ in spec}
        for k in range(n):
            r = 4 + k
            for c, (f, _, kind, _) in enumerate(spec):
                put(ws, r, c, cols[f][k], kind, (r + 1) % 2 == 1)
        tot_r = 4 + n
        ws.write_string(tot_r, 0, "TOTAL", tot_fmt())
        for c, (f, _, kind, _) in enumerate(spec):
            if c == 0:
                continue
            if kind == "money" and n:
                ws.write_formula(tot_r, c, f"=SUM({letters[f]}5:{letters[f]}{tot_r})", tot_fmt("money"),
                                 round(float(df[f].sum()), 2))
            elif kind == "money":
                ws.write_number(tot_r, c, 0.0, tot_fmt("money"))
            else:
                ws.write_blank(tot_r, c, None, tot_fmt())
        if n:
            ws.autofilter(3, 0, tot_r - 1, len(spec) - 1)
        return letters, tot_r + 1

    v_spec = [("Vendor_Row_ID", "Row ID", "text", 11), ("Src_Row", "Src Row", "int", 8), ("Date", "Date", "date", 12),
              ("Voucher_No", "Voucher No", "text", 18), ("Narration", "Narration", "text", 50),
              ("Debit", "Debit", "money", 16), ("Credit", "Credit", "money", 16), ("Net_Amount", "Net Amount", "money", 16),
              ("Category", "Category", "text", 16),
              ("Match_Status", "Status", "text", 12), ("Match_Pass", "Match Pass", "text", 28),
              ("Match_ID", "Match ID", "text", 14), ("Ref_Token", "Normalised Ref", "text", 14), ("Flags", "Flags", "text", 50)]
    s_spec = [("SAP_Row_ID", "Row ID", "text", 11), ("Src_Row", "Src Row", "int", 8), ("Date", "Date", "date", 12),
              ("Document Type", "Doc Type", "text", 9), ("Document Number", "Document Number", "text", 16),
              ("Reference", "Reference", "text", 18), ("Net_Amount", "Net Amount", "money", 16),
              ("WHT_Base", "WHT Base", "money", 16), ("Narration", "Narration", "text", 40), ("Category", "Category", "text", 16),
              ("Match_Status", "Status", "text", 12), ("Match_Pass", "Match Pass", "text", 28),
              ("Match_ID", "Match ID", "text", 14), ("Ref_Token", "Normalised Ref", "text", 14), ("Flags", "Flags", "text", 50)]
    v_letters, v_tot = write_source_tab(ws_v, VENDOR_SHEET_OUT, "Canonical vendor ledger (excl. opening balance) with match tags", v_res, v_spec)
    s_letters, s_tot = write_source_tab(ws_s, SAP_SHEET_OUT, "SAP data (excl. opening balance) with match tags", s_res, s_spec)

    # ------------------------------------------------------------------ lead sheet
    ws = ws_lead
    banner(ws, "Vendor vs. SAP Dynamic Reconciliation - Lead Sheet",
           "Set-offs / groups / remarks are entered in 'Open Items Workbench' - this Lead Sheet recalculates automatically", 5)
    ws.set_column(0, 0, 10)
    ws.set_column(1, 1, 66)
    ws.set_column(2, 2, 20)
    ws.set_column(3, 3, 28)
    ws.set_column(4, 4, 46)
    ws.write_string(3, 0, "1. Dynamic Reconciliation Bridge (SAP Closing -> Vendor Closing)", fm(bold=True, font_size=11, font_color=NAVY))
    for c, h in enumerate(["Add/Less", "Particulars", "Amount (₹)", "Reference", "Remarks"]):
        ws.write_string(4, c, h, fm(bold=True, font_color="#FFFFFF", bg_color=SLATE, border=1, border_color=BORDER,
                                     align="right" if c == 2 else ("center" if c == 0 else "left"), valign="vcenter"))
    ws.set_row(4, 24)

    v_sum = round(float(v_res["Net_Amount"].sum()), 2)
    s_sum = round(float(s_res["Net_Amount"].sum()), 2)
    sap_closing_net = round(s_sum + sap_ob, 2)
    sap_disp = round(-sap_closing_net, 2)
    closing_v = round(v_sum + vendor_ob, 2)
    net_diff = round(v_sum + s_sum, 2)
    act = {k: info[k]["act"] for k, *_ in ANNEX_SPECS}
    ovr_val = round(sum(info[k]["var"] - info[k]["act"] for k, *_ in ANNEX_SPECS), 2)
    derived_v = round(sap_disp + ob_amt + sum(act.values()) + ovr_val, 2)
    resid = round(derived_v - closing_v, 2)

    WBN, wc = f"'{WB_SHEET}'", wbinfo["cols"]

    def P(k):
        if not wbinfo["n"]:
            return 0.0
        rng = lambda col: f"{WBN}!${col}$5:${col}${wbinfo['last']}"
        return f'=SUMIFS({rng(wc["act"])},{rng(wc["annex"])},"{k}")'

    override_formula = (f"={WBN}!{wc['var']}{wbinfo['tot_row']}-{WBN}!{wc['act']}{wbinfo['tot_row']}"
                        if wbinfo["n"] else 0.0)

    # (add_less_mode, particulars, formula_or_val, cached_val, ref, rem, kind, link_sheet)
    rows = [
        ("", "Closing Balance As per SAP", f"=-('{SAP_SHEET_OUT}'!{s_letters['Net_Amount']}{s_tot}+({sap_ob}))", sap_disp,
         "", f"Incl. SAP Opening Balance (₹{sap_ob:,.2f}); payable shown as positive", "h", None),
        ("auto", "Difference noted in the opening balance as per SAP and Vendor data", ob_amt, ob_amt,
         "Linked", f"Vendor OB (₹{vendor_ob:,.2f}) + SAP OB (₹{sap_ob:,.2f})", "n", None),
    ]
    for k, sheet, _, label in ANNEX_SPECS:
        rows.append(("auto", label, P(k), act[k], k, f"{info[k]['n']} item(s) (active open variance)", "n", sheet))
    rows.extend([
        ("auto", "Manually Settled / Overridden by User (Set Off / Adj)", override_formula, ovr_val,
         "Open Items Workbench", "Auto-updates on set-off / Group ID netting", "n", WB_SHEET),
        ("", "Derived Closing Balance As per Vendor", "=SUM(C6:C14)", derived_v,
         "", "SAP Closing + all reconciling items", "s", None),
        ("", "Closing Balance As per Vendor (Actual)", f"='{VENDOR_SHEET_OUT}'!{v_letters['Net_Amount']}{v_tot}+({vendor_ob})", closing_v,
         "Linked", "As per Vendor Ledger (incl. Opening Balance)", "h", None),
        ("", "Check", "=C15-C16", resid, "Tie-Out Check", None, "f", None),
    ])

    for i, (al, part, formula, val, ref, rem, kind, link_sheet) in enumerate(rows):
        r = 5 + i
        ex = r + 1
        if kind in ("h", "s"):
            f_al = fm(bold=True, bg_color=SUB, border=1, border_color=BORDER, align="center")
            f_t = fm(bold=True, bg_color=SUB, border=1, border_color=BORDER)
            f_n = fm(bold=True, bg_color=SUB, border=1, border_color=BORDER, num_format=CURR, align="right")
        elif kind == "f":
            f_al = fm(bold=True, font_color=GREEN_FG, bg_color=GREEN_BG, top=1, bottom=6, left=1, right=1, border_color=NAVY, align="center")
            f_t = fm(bold=True, font_color=GREEN_FG, bg_color=GREEN_BG, top=1, bottom=6, left=1, right=1, border_color=NAVY)
            f_n = fm(bold=True, font_color=GREEN_FG, bg_color=GREEN_BG, top=1, bottom=6, left=1, right=1, border_color=NAVY,
                     num_format=CURR, align="right")
        else:
            f_al = fm(border=1, border_color=BORDER, align="center")
            f_t = fm(border=1, border_color=BORDER)
            f_n = fm(border=1, border_color=BORDER, num_format=CURR, align="right")

        if al == "auto":
            ws.write_formula(r, 0, f'=IF(C{ex}>=0,"Add","Less")', f_al, "Add" if val >= 0 else "Less")
        else:
            ws.write_string(r, 0, al, f_al)
        ws.write_string(r, 1, part, f_t)
        if isinstance(formula, str):
            ws.write_formula(r, 2, formula, f_n, val)
        else:
            ws.write_number(r, 2, float(formula), f_n)
        if link_sheet:
            ws.write_url(r, 3, f"internal:'{link_sheet}'!A1", fm(italic=True, underline=1, font_color=LINK, border=1, border_color=BORDER), string=ref)
        else:
            ws.write_string(r, 3, ref, fm(italic=True, font_color=RED, border=1, border_color=BORDER) if kind == "n" else f_t)
        if kind == "f":
            ws.write_formula(r, 4, '=IF(ABS(C17)<0.005,"✔ 100% tied out - Check is ₹0.00","✖ CHECK: unexplained difference of "&TEXT(C17,"#,##0.00"))',
                             f_t, "✔ 100% tied out - Check is ₹0.00" if abs(resid) < 0.005 else f"✖ CHECK: unexplained difference of {resid:,.2f}")
            ws.conditional_format(r, 0, r, 4, {"type": "formula", "criteria": "=ABS($C$17)>=0.005",
                                               "format": wb.add_format({"bg_color": "#FDE8E8", "font_color": RED})})
        else:
            ws.write_string(r, 4, rem or "", fm(border=1, border_color=BORDER))

    # KPI block
    def cnt(df, st):
        return int((df["Match_Status"] == st).sum())

    vt, st_ = len(v_res), len(s_res)
    v_ex, s_ex = cnt(v_res, "Matched"), cnt(s_res, "Matched")
    v_sn, s_sn = cnt(v_res, "Self-Netted"), cnt(s_res, "Self-Netted")
    v_df_, s_df_ = cnt(v_res, "Discrepancy"), cnt(s_res, "Discrepancy")
    v_um, s_um = cnt(v_res, "Unmatched"), cnt(s_res, "Unmatched")
    ws.write_string(19, 1, "2. Reconciliation Coverage", fm(bold=True, font_size=11, font_color=NAVY))
    for c, h in enumerate(["Metric", "Vendor Ledger", "SAP Ledger", "Remarks"], start=1):
        ws.write_string(20, c, h, fm(bold=True, font_color="#FFFFFF", bg_color=SLATE, border=1, border_color=BORDER,
                                      align="center" if c in (2, 3) else "left"))
    kpis = [
        ("Total Transactions Processed (excl. OB)", vt, st_, "Active FY transactions", None),
        ("Exact Matched (₹0 variance)", v_ex, s_ex, "Pass 1A-1E, grouped clearing & reference matches at ₹0", None),
        ("Self-Netted inside one book (review)", v_sn, s_sn, "See 'Self-Netted (Review)' tab - NOT counted as reconciled", None),
        ("Matched with Value / TDS / Rounding Diff", v_df_, s_df_, "Explained in Annexure 2(i), Annexure 3 & Rounding Off", None),
        ("Unmatched (single-book only)", v_um, s_um, "Explained in Annexure 1, 2(ii), 2(iii), 3 & Rounding Off", None),
        ("Exact Match Rate (%)", "=C23/C22", "=D23/D22", "Rows paired with zero difference", "pct"),
        ("Explained Rate incl. differences & self-netted (%)", "=(C23+C24+C25)/C22", "=(D23+D24+D25)/D22",
         "Every row is explained or listed in an annexure", "pct"),
    ]
    for i, (m, a, b, rem, kind) in enumerate(kpis):
        r = 21 + i
        z = r % 2 == 0
        base = {"border": 1, "border_color": BORDER}
        if z:
            base["bg_color"] = ZEBRA
        ws.write_string(r, 1, m, fm(**base, bold=kind == "pct"))
        for c, val, denom in ((2, a, vt), (3, b, st_)):
            f = fm(**base, align="center", num_format="0.0%" if kind == "pct" else "#,##0", bold=kind == "pct")
            if kind == "pct":
                num = (v_ex if c == 2 else s_ex) if i == 5 else ((v_ex + v_df_ + v_sn) if c == 2 else (s_ex + s_df_ + s_sn))
                ws.write_formula(r, c, val, f, (num / denom) if denom else 0.0)
            else:
                ws.write_number(r, c, val, f)
        ws.write_string(r, 4, rem, fm(**base))

    # integrity checks block
    r0 = 30
    ws.write_string(r0, 1, "3. Engine Integrity Checks (computed in Python at run time)", fm(bold=True, font_size=11, font_color=NAVY))
    for i, (name, ok, detail) in enumerate(res.checks):
        ws.write_string(r0 + 1 + i, 1, name, fm(border=1, border_color=BORDER))
        ws.write_string(r0 + 1 + i, 2, "PASS" if ok else "FAIL", fm(bold=True, border=1, border_color=BORDER, align="center",
                                                                     font_color=GREEN_FG if ok else RED))
        ws.merge_range(r0 + 1 + i, 3, r0 + 1 + i, 4, detail, fm(border=1, border_color=BORDER))

    chart = wb.add_chart({"type": "column"})
    chart.add_series({"name": "Active variance (₹)", "categories": "='Lead Sheet'!$D$8:$D$13", "values": "='Lead Sheet'!$C$8:$C$13",
                      "fill": {"color": SLATE}, "data_labels": {"value": True, "num_format": "#,##0"}})
    chart.set_title({"name": "Active Reconciling Variances by Annexure (₹)", "name_font": {"size": 11}})
    chart.set_legend({"none": True})
    chart.set_y_axis({"name": "Amount (₹)", "num_format": "#,##0"})
    chart.set_size({"width": 760, "height": 320})
    ws.insert_chart(r0 + len(res.checks) + 3, 1, chart)
    ws.set_landscape()
    ws.fit_to_pages(1, 0)

    # ------------------------------------------------------------------ run log
    ws = ws_log
    ws.set_column(0, 0, 44)
    ws.set_column(1, 1, 70)
    ws.set_column(2, 5, 16)
    banner(ws, "Run Log & Parameters Used", "Audit trail: inputs, settings, warnings and per-pass statistics", 6)
    r = 3
    meta = {"Run timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "Script version": __version__,
            "Optimal assignment (scipy)": "Yes" if HAVE_SCIPY else "No - greedy fallback",
            "As-of date for ageing": str(res.as_of.date()) if pd.notna(res.as_of) else "n/a",
            "Vendor Opening Balance (₹)": f"{vendor_ob:,.2f}",
            "SAP Opening Balance (₹)": f"{sap_ob:,.2f}",
            "Opening Balance Difference (₹)": f"{ob_amt:,.2f}",
            "Manual overrides carried over": str(len(overrides))}
    meta.update(source_info or {})
    for k, v in meta.items():
        ws.write_string(r, 0, k, fm(bold=True, border=1, border_color=BORDER))
        ws.write_string(r, 1, str(v), fm(border=1, border_color=BORDER))
        r += 1
    r += 1
    ws.write_string(r, 0, "Warnings", fm(bold=True, font_size=11, font_color=NAVY))
    r += 1
    for w in (res.warnings or ["None"]):
        ws.write_string(r, 0, w, fm(font_color=RED if w != "None" else "#1F2937"))
        r += 1
    r += 1
    ws.write_string(r, 0, "Per-pass statistics", fm(bold=True, font_size=11, font_color=NAVY))
    r += 1
    for c, h in enumerate(["Pass", "", "Records", "Vendor rows", "SAP rows", "Abs variance (₹)"]):
        ws.write_string(r, c, h, hdr_fmt)
    r += 1
    for row in res.pass_stats.itertuples(index=False):
        ws.write_string(r, 0, str(row.Pass), fm(border=1, border_color=BORDER))
        ws.write_blank(r, 1, None, fm(border=1, border_color=BORDER))
        for c, val in ((2, row.Records), (3, row.Vendor_Rows), (4, row.SAP_Rows)):
            ws.write_number(r, c, float(val), fm(border=1, border_color=BORDER, num_format="#,##0"))
        ws.write_number(r, 5, float(row.Abs_Variance), fm(border=1, border_color=BORDER, num_format=CURR))
        r += 1
    r += 1
    ws.write_string(r, 0, "Settings (save as JSON and reload with --config)", fm(bold=True, font_size=11, font_color=NAVY))
    r += 1
    for k, v in asdict(cfg).items():
        ws.write_string(r, 0, k, fm(border=1, border_color=BORDER))
        ws.write_string(r, 1, json.dumps(v, ensure_ascii=False), fm(border=1, border_color=BORDER))
        r += 1

    try:
        wb.close()
    except PermissionError:
        raise PermissionError(f"Cannot write '{output_path}'. Close it in Excel and retry.")
    return {"net_diff": net_diff, "residual": resid, "vendor_closing": closing_v, "sap_net": sap_closing_net}


# ==============================================================================
# 5. ORCHESTRATION, CLI, GUI
# ==============================================================================
def run_pipeline(in_file: str, vendor_sheet: str, sap_sheet: str, out_dir: str,
                 cfg: Optional[ReconConfig] = None, carry_from: Optional[str] = None,
                 log: Optional[Callable[[str], None]] = None) -> Tuple[str, ReconResult, Dict[str, float]]:
    log = log or print
    cfg = cfg or ReconConfig()
    res = reconcile_workbook(in_file, vendor_sheet, sap_sheet, cfg, log)
    overrides = {}
    if carry_from:
        overrides = load_previous_overrides(carry_from)
        log(f"Carried over {len(overrides)} manual override(s) from {os.path.basename(carry_from)}")
    base = os.path.splitext(os.path.basename(in_file))[0]
    out_path = os.path.join(out_dir, f"{base}_Reconciled_{datetime.now():%Y%m%d_%H%M%S}.xlsx")
    stats = export_workbook(res, out_path, overrides,
                            {"Input file": in_file, "Vendor sheet": vendor_sheet, "SAP sheet": sap_sheet})
    return out_path, res, stats


def summary_text(res: ReconResult, stats: Dict[str, float], out_path: str) -> str:
    v, s = res.v_res, res.s_res

    def pct(df, st):
        return f"{(df['Match_Status'] == st).sum()}"
    ex_v, ex_s = pct(v, "Matched"), pct(s, "Matched")
    return (f"Opening Balance Diff     : ₹{res.ob_amt:,.2f} (Vendor ₹{res.vendor_ob:,.2f} | SAP ₹{res.sap_ob:,.2f})\n"
            f"Vendor Closing Balance   : ₹{stats['vendor_closing']:,.2f}\n"
            f"SAP Net Payable          : ₹{stats['sap_net']:,.2f}\n"
            f"Net Current Variance     : ₹{stats['net_diff']:,.2f} (Check Residual: ₹{stats['residual']:,.2f})\n"
            f"Exact matched rows       : Vendor {ex_v}/{len(v)} | SAP {ex_s}/{len(s)}\n"
            f"Differences (Annex 2i/3) : Vendor {pct(v, 'Discrepancy')} | SAP {pct(s, 'Discrepancy')}\n"
            f"Self-netted (review)     : Vendor {pct(v, 'Self-Netted')} | SAP {pct(s, 'Self-Netted')}\n"
            f"Unmatched                : Vendor {pct(v, 'Unmatched')} | SAP {pct(s, 'Unmatched')}\n"
            + "".join(f"WARNING: {w}\n" for w in res.warnings)
            + f"Saved Output             : {out_path}")


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Vendor vs SAP reconciliation")
    ap.add_argument("--input", help="Excel workbook containing both sheets")
    ap.add_argument("--vendor-sheet", default="vendor_data")
    ap.add_argument("--sap-sheet", default="SAP")
    ap.add_argument("--out-dir", default=".")
    ap.add_argument("--config", help="settings JSON")
    ap.add_argument("--carry-overrides", help="previous output workbook whose manual overrides should be reapplied")
    ap.add_argument("--write-default-config", metavar="PATH", help="write a settings JSON template and exit")
    a = ap.parse_args(argv)
    if a.write_default_config:
        ReconConfig().to_json(a.write_default_config)
        print(f"Wrote {a.write_default_config}")
        return 0
    if not a.input:
        launch_gui()
        return 0
    cfg = ReconConfig.from_json(a.config) if a.config else ReconConfig()
    os.makedirs(a.out_dir, exist_ok=True)
    out, res, stats = run_pipeline(a.input, a.vendor_sheet, a.sap_sheet, a.out_dir, cfg, a.carry_overrides)
    print(summary_text(res, stats, out))
    return 0


def launch_gui():  # pragma: no cover - needs a display
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    class GUI:
        def __init__(self, root):
            self.root = root
            root.title("Vendor vs. SAP Reconciliation v2.2")
            root.geometry("760x600")
            self.v_in, self.v_out, self.v_ven, self.v_sap = (tk.StringVar() for _ in range(4))
            self.v_prev, self.v_cfg = tk.StringVar(), tk.StringVar()
            tk.Label(root, text="ERP-Agnostic Waterfall Reconciliation", font=("Segoe UI", 13, "bold"),
                     fg="#1B365D").pack(anchor="w", padx=14, pady=(14, 4))
            frm = tk.LabelFrame(root, text="1. Files & sheets", padx=12, pady=10)
            frm.pack(fill="x", padx=14, pady=6)

            def row(r, label, var, cmd=None):
                tk.Label(frm, text=label).grid(row=r, column=0, sticky="w", pady=3)
                tk.Entry(frm, textvariable=var, width=56, state="readonly").grid(row=r, column=1, padx=6)
                if cmd:
                    tk.Button(frm, text="Browse...", command=cmd, width=10).grid(row=r, column=2)
            row(0, "Input Excel file:", self.v_in, self.browse_input)
            tk.Label(frm, text="Vendor ledger sheet:").grid(row=1, column=0, sticky="w", pady=3)
            self.cb_v = ttk.Combobox(frm, textvariable=self.v_ven, state="readonly", width=30)
            self.cb_v.grid(row=1, column=1, sticky="w", padx=6)
            tk.Label(frm, text="SAP data sheet:").grid(row=2, column=0, sticky="w", pady=3)
            self.cb_s = ttk.Combobox(frm, textvariable=self.v_sap, state="readonly", width=30)
            self.cb_s.grid(row=2, column=1, sticky="w", padx=6)
            row(3, "Output folder:", self.v_out, lambda: self.v_out.set(filedialog.askdirectory() or self.v_out.get()))
            row(4, "Settings JSON (optional):", self.v_cfg, lambda: self.v_cfg.set(
                filedialog.askopenfilename(filetypes=[("JSON", "*.json")]) or ""))
            row(5, "Previous output (keep my overrides):", self.v_prev, lambda: self.v_prev.set(
                filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx")]) or ""))
            bf = tk.Frame(root)
            bf.pack(fill="x", padx=14, pady=8)
            self.b_run = tk.Button(bf, text="Run Reconciliation", command=self.start, bg="#1B365D", fg="white",
                                   font=("Segoe UI", 10, "bold"), width=20)
            self.b_run.pack(side="left")
            self.b_open = tk.Button(bf, text="Open Output Folder", command=self.open_out, state="disabled", width=18)
            self.b_open.pack(side="left", padx=10)
            tk.Button(bf, text="Save default settings...", command=self.save_cfg, width=22).pack(side="left")
            lf = tk.LabelFrame(root, text="2. Status & summary", padx=10, pady=8)
            lf.pack(fill="both", expand=True, padx=14, pady=(4, 14))
            self.box = tk.Text(lf, height=14, font=("Consolas", 9), state="disabled", bg="#F7FAFC")
            self.box.pack(fill="both", expand=True)

        def log(self, m):
            self.root.after(0, self._log, m)

        def _log(self, m):
            self.box.config(state="normal")
            self.box.insert("end", m + "\n")
            self.box.see("end")
            self.box.config(state="disabled")

        def browse_input(self):
            p = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx *.xls *.xlsm"), ("All", "*.*")])
            if not p:
                return
            self.v_in.set(p)
            if not self.v_out.get():
                self.v_out.set(os.path.dirname(p))
            try:
                sh = pd.ExcelFile(p).sheet_names
                self.cb_v["values"] = self.cb_s["values"] = sh
                self.v_ven.set(next((s for s in sh if "vendor" in s.lower() or "tally" in s.lower()), sh[0]))
                self.v_sap.set(next((s for s in sh if "sap" in s.lower()), sh[min(1, len(sh) - 1)]))
                self._log(f"Loaded {os.path.basename(p)} | sheets: {sh}")
            except Exception as e:
                messagebox.showerror("Error", f"Cannot read workbook:\n{e}")

        def save_cfg(self):
            p = filedialog.asksaveasfilename(defaultextension=".json", initialfile="recon_settings.json")
            if p:
                ReconConfig().to_json(p)
                self._log(f"Default settings written to {p}")

        def start(self):
            if not self.v_in.get() or not self.v_out.get():
                messagebox.showwarning("Missing info", "Select an input workbook and an output folder.")
                return
            if self.v_ven.get() == self.v_sap.get():
                messagebox.showwarning("Sheet conflict", "Vendor and SAP sheets must differ.")
                return
            self.b_run.config(state="disabled")
            self.b_open.config(state="disabled")
            self._log("\nRunning waterfall ...")
            threading.Thread(target=self.work, daemon=True).start()

        def work(self):
            try:
                cfg = ReconConfig.from_json(self.v_cfg.get()) if self.v_cfg.get() else ReconConfig()
                out, res, stats = run_pipeline(self.v_in.get(), self.v_ven.get(), self.v_sap.get(), self.v_out.get(),
                                               cfg, self.v_prev.get() or None, self.log)
                txt = summary_text(res, stats, out)
                self.root.after(0, self.done, txt)
            except Exception as e:
                tb = traceback.format_exc()
                self.root.after(0, self.fail, str(e), tb)

        def done(self, txt):
            self._log(txt)
            self.b_run.config(state="normal")
            self.b_open.config(state="normal")
            messagebox.showinfo("Complete", "Reconciliation finished successfully.")

        def fail(self, err, tb):
            self._log("ERROR: " + err + "\n" + tb)
            self.b_run.config(state="normal")
            messagebox.showerror("Reconciliation error", err)

        def open_out(self):
            d = self.v_out.get()
            if sys.platform == "win32":
                os.startfile(d)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", d])
            else:
                subprocess.Popen(["xdg-open", d])

    root = tk.Tk()
    GUI(root)
    root.mainloop()


if __name__ == "__main__":
    sys.exit(main())