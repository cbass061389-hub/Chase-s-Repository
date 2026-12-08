"""Load the two inputs and put them on one key: PO number + canonical SKU.

* PO lines come from the NetSuite PO export. NetSuite emits one row per PO line
  (and sometimes one per receipt), so lines are rolled up to ``po_key + sku``.
* HIE rows come from HIEProdFlat: one row per production entry on HIE's plan.

Nothing is guessed. A row that will not parse, or an HIE row whose PO is not in
the PO export, is returned as an exception and kept out of the statistics.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path
from typing import Dict, List

import numpy as np
import pandas as pd

from ..configuration import CanonicalRules
from ..extract.normalize import canonical_sku, coerce_numeric
from .settings import PredictSettings

EXCEL_EPOCH: pd.Timestamp = pd.Timestamp("1899-12-30")


class InputError(RuntimeError):
    """An input file is missing or does not carry the configured columns."""


@dataclass
class Inputs:
    po_lines: pd.DataFrame          # grain: po_key + sku
    hie_rows: pd.DataFrame          # grain: one production entry
    as_of: pd.Timestamp
    exceptions: List[Dict[str, object]] = field(default_factory=list)


def _read_table(path: Path, sheet: str | None) -> pd.DataFrame:
    if not path.is_file():
        raise InputError(f"input not found: {path}")
    suffix: str = path.suffix.lower()
    if suffix == ".csv":
        # dtype=str + standard quoting: the estate's QuoteStyle.None bug stays dead.
        return pd.read_csv(path, dtype=str, keep_default_na=False, na_values=[""], encoding="utf-8-sig")
    if suffix in (".xlsx", ".xlsm"):
        # read_only openpyxl: the source workbook is never written.
        return pd.read_excel(path, sheet_name=sheet or 0, dtype=object, engine="openpyxl")
    raise InputError(f"unsupported input type {suffix} for {path}")


def _rename(frame: pd.DataFrame, columns: Dict[str, str], optional: frozenset, label: str) -> pd.DataFrame:
    frame = frame.rename(columns=lambda c: str(c).strip())
    missing: List[str] = [src for key, src in columns.items() if src not in frame.columns and key not in optional]
    if missing:
        raise InputError(f"{label} is missing column(s) {missing}; found {list(frame.columns)}")
    present: Dict[str, str] = {src: key for key, src in columns.items() if src in frame.columns}
    out: pd.DataFrame = frame[list(present)].rename(columns=present)
    for key in columns:
        if key not in out.columns:
            out[key] = pd.NA
    return out


def parse_dates(values: pd.Series) -> pd.Series:
    """Dates as text, as datetime, or as Excel serials — all to Timestamp."""
    def one(value: object) -> object:
        if value is None or (isinstance(value, float) and np.isnan(value)) or value is pd.NA:
            return pd.NaT
        if isinstance(value, (pd.Timestamp, date)):
            return pd.Timestamp(value)
        text: str = str(value).strip()
        if not text:
            return pd.NaT
        if re.fullmatch(r"\d{5}(\.\d+)?", text):
            return EXCEL_EPOCH + pd.Timedelta(days=float(text))
        return pd.to_datetime(text, errors="coerce")
    return pd.to_datetime(values.map(one), errors="coerce").dt.normalize()


def po_key(values: pd.Series, pattern: str) -> pd.Series:
    compiled = re.compile(pattern)

    def one(value: object) -> object:
        if value is None or value is pd.NA or (isinstance(value, float) and np.isnan(value)):
            return pd.NA
        match = compiled.search(str(value))
        return (match.group(1).lstrip("0") or "0") if match else pd.NA
    return values.map(one)


def family_of(sku: pd.Series, category: pd.Series, settings: PredictSettings) -> pd.Series:
    tokens: pd.Series = sku.fillna("").astype(str).str.split(r"[\s\-_]+", regex=True)
    prefix: pd.Series = tokens.map(lambda t: " ".join(t[: settings.sku_prefix_tokens]) or "UNKNOWN")
    if settings.similarity_basis == "sku_prefix":
        return prefix
    cat: pd.Series = category.astype("string").str.strip()
    return cat.where(cat.notna() & (cat != ""), "SKU:" + prefix).astype(str)


def _numeric(values: pd.Series) -> pd.Series:
    return pd.to_numeric(coerce_numeric(values.astype("string")), errors="coerce").astype("float64")


def load_inputs(settings: PredictSettings, rules: CanonicalRules, as_of: pd.Timestamp) -> Inputs:
    exceptions: List[Dict[str, object]] = []

    # ---- PO lines --------------------------------------------------------
    po_raw: pd.DataFrame = _rename(_read_table(settings.po_file, None), settings.po_columns,
                                   settings.optional_fields, f"PO export {settings.po_file.name}")
    if settings.vendor_match and po_raw["vendor"].notna().any():
        vendor: pd.Series = po_raw["vendor"].astype("string").str.lower().fillna("")
        keep = vendor.map(lambda v: any(m in v for m in settings.vendor_match))
        po_raw = po_raw[keep]
    po: pd.DataFrame = pd.DataFrame({
        "po_number": po_raw["po_number"].astype("string").str.strip(),
        "po_key": po_key(po_raw["po_number"], settings.po_key_pattern),
        "sku": canonical_sku(po_raw["item"], rules),
        "category": po_raw["category"].astype("string").str.strip(),
        "po_date": parse_dates(po_raw["po_date"]),
        "original_pi_date": parse_dates(po_raw["original_pi_date"]),
        "expected_receipt_date": parse_dates(po_raw["expected_receipt_date"]),
        "qty_ordered": _numeric(po_raw["qty_ordered"]),
        "qty_received": _numeric(po_raw["qty_received"]).fillna(0),
        "closed": po_raw["closed"].astype("string").str.strip().str.upper()
                  .isin(settings.cancelled_po_values),
    })
    bad = po["po_key"].isna() | po["sku"].isna() | po["po_date"].isna() | po["qty_ordered"].isna()
    for _, row in po[bad].iterrows():
        exceptions.append({"type": "po_row_unparseable", "po": row["po_number"], "sku": row["sku"],
                           "detail": "missing PO number, SKU, PO date or quantity"})
    po = po[~bad]
    lines: pd.DataFrame = (
        po.groupby(["po_key", "sku"], as_index=False)
          .agg(po_number=("po_number", "first"), category=("category", "first"),
               po_date=("po_date", "min"), original_pi_date=("original_pi_date", "min"),
               expected_receipt_date=("expected_receipt_date", "max"),
               qty_ordered=("qty_ordered", "sum"), qty_received=("qty_received", "sum"),
               closed=("closed", "all"))
    )
    lines["family"] = family_of(lines["sku"], lines["category"], settings)
    lines["qty_cancelled"] = np.where(
        lines["closed"], (lines["qty_ordered"] - lines["qty_received"]).clip(lower=0), 0.0)

    # ---- HIE rows --------------------------------------------------------
    hie_raw: pd.DataFrame = _rename(_read_table(settings.hie_file, settings.hie_sheet),
                                    settings.hie_columns, settings.optional_fields,
                                    f"HIE schedule {settings.hie_file.name}")
    hie: pd.DataFrame = pd.DataFrame({
        "po_key": po_key(hie_raw["po_number"], settings.po_key_pattern),
        "sku": canonical_sku(hie_raw["item"], rules),
        "date": parse_dates(hie_raw["date"]),
        "qty": _numeric(hie_raw["qty"]),
        "status": hie_raw["status"].astype("string").str.strip().str.lower(),
        "b_grade": _numeric(hie_raw["b_grade"]).fillna(0),
    })
    bad = hie["sku"].isna() | hie["date"].isna() | hie["qty"].isna() | (hie["qty"] <= 0)
    for _, row in hie[bad].iterrows():
        exceptions.append({"type": "hie_row_unparseable", "po": row["po_key"], "sku": row["sku"],
                           "detail": "missing SKU, date or positive quantity"})
    hie = hie[~bad].copy()

    status_done = hie["status"].isin(settings.completed_statuses).fillna(False)
    no_status = hie["status"].isna() | (hie["status"] == "")
    past = hie["date"] <= as_of
    hie["is_complete"] = status_done | (no_status & past & settings.past_dated_rows_are_complete)
    # A past-dated row HIE still marks open is a slip HIE has not re-dated yet.
    hie["stale_open"] = past & ~hie["is_complete"]

    known = lines.set_index(["po_key", "sku"]).index
    matched = pd.MultiIndex.from_frame(hie[["po_key", "sku"]].astype(object)).isin(known)
    hie["matched_po"] = matched
    for (pk, sku), grp in hie[~matched].groupby(["po_key", "sku"], dropna=False):
        exceptions.append({"type": "hie_row_without_po_line", "po": pk, "sku": sku,
                           "detail": f"{int(grp['qty'].sum())} units on HIE plan with no matching HIE PO line"})
    fam = lines.set_index("sku")["family"]
    fam = fam[~fam.index.duplicated()]
    sku_cat = lines.drop_duplicates("sku").set_index("sku")["category"]
    hie["family"] = hie["sku"].map(fam)
    unmapped = hie["family"].isna()
    hie.loc[unmapped, "family"] = family_of(hie.loc[unmapped, "sku"], hie.loc[unmapped, "sku"].map(sku_cat), settings)

    return Inputs(po_lines=lines.reset_index(drop=True), hie_rows=hie.reset_index(drop=True),
                  as_of=as_of, exceptions=exceptions)
