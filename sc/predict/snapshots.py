"""Archive each run's inputs and diff them against the previous run.

A single PO export cannot show that a quantity was raised after HIE scheduled
it, and a single HIEProdFlat cannot show that HIE moved its own dates. Two
snapshots can. Every run lands one dated snapshot; the change log grows from
there and turns the attribution from "capacity proxy" into measured events:

* ``qty_changed``            we changed an order HIE already had
* ``line_added_to_open_queue`` we added a similar order while older ones were open
* ``line_closed_short``      we cancelled (part of) an order
* ``hie_redated``            HIE moved its planned finish with no quantity change from us
* ``pi_redated``             the expected receipt date moved
"""

from __future__ import annotations

from pathlib import Path
from typing import List, Optional

import pandas as pd

LINE_COLS = ["po_key", "po_number", "sku", "family", "po_date", "qty_ordered", "qty_cancelled",
             "closed", "expected_receipt_date", "status", "hie_plan_100", "qty_scheduled", "qty_produced"]


def _previous(history_dir: Path, stamp: str) -> Optional[Path]:
    if not history_dir.is_dir():
        return None
    earlier = sorted(p for p in history_dir.iterdir() if p.is_dir() and p.name < stamp)
    return earlier[-1] if earlier else None


def archive(lines: pd.DataFrame, hie: pd.DataFrame, history_dir: Path, as_of: pd.Timestamp) -> Path:
    stamp = as_of.strftime("%Y-%m-%d")
    target = history_dir / stamp
    target.mkdir(parents=True, exist_ok=True)
    lines[[c for c in LINE_COLS if c in lines.columns]].to_csv(target / "lines.csv", index=False)
    hie.to_csv(target / "hie_rows.csv", index=False)
    return target


def diff(history_dir: Path, as_of: pd.Timestamp) -> pd.DataFrame:
    """Events between the previous snapshot and this one, appended to change_log.csv."""
    stamp = as_of.strftime("%Y-%m-%d")
    log_path = history_dir / "change_log.csv"
    prev_dir = _previous(history_dir, stamp)
    current = history_dir / stamp / "lines.csv"
    existing = pd.read_csv(log_path) if log_path.is_file() else pd.DataFrame()
    if prev_dir is None or not current.is_file():
        return existing
    dates = ["po_date", "expected_receipt_date", "hie_plan_100"]
    old = pd.read_csv(prev_dir / "lines.csv", dtype={"po_key": str}, parse_dates=dates)
    new = pd.read_csv(current, dtype={"po_key": str}, parse_dates=dates)
    both = old.merge(new, on=["po_key", "sku"], how="outer", suffixes=("_old", "_new"), indicator=True)
    events: List[dict] = []

    def emit(row: pd.Series, kind: str, detail: str, delta: float | None = None) -> None:
        events.append({"from_snapshot": prev_dir.name, "to_snapshot": stamp, "event": kind,
                       "po_key": row["po_key"], "sku": row["sku"],
                       "family": row.get("family_new", row.get("family_old")),
                       "delta": delta, "detail": detail})

    open_old = old[old["status"].isin(["in_production", "scheduled", "unscheduled"])]
    for _, row in both.iterrows():
        if row["_merge"] == "right_only":
            fam = row.get("family_new")
            older_open = open_old[(open_old["family"] == fam) & (open_old["po_date"] < row["po_date_new"])]
            if len(older_open):
                emit(row, "line_added_to_open_queue",
                     f"{int(row['qty_ordered_new'])} units added while {len(older_open)} older similar lines were open",
                     float(row["qty_ordered_new"]))
            continue
        if row["_merge"] != "both":
            continue
        dq = float(row["qty_ordered_new"]) - float(row["qty_ordered_old"])
        if abs(dq) > 1e-9:
            was_on_plan = (row.get("qty_scheduled_old", 0) or 0) + (row.get("qty_produced_old", 0) or 0) > 0
            emit(row, "qty_changed", f"{dq:+.0f} units" + (" after HIE had it on plan" if was_on_plan else ""), dq)
        if bool(row["closed_new"]) and not bool(row["closed_old"]):
            emit(row, "line_closed_short", f"{float(row['qty_cancelled_new']):.0f} units cancelled",
                 -float(row["qty_cancelled_new"]))
        if pd.notna(row["hie_plan_100_old"]) and pd.notna(row["hie_plan_100_new"]) and abs(dq) <= 1e-9:
            moved = (row["hie_plan_100_new"] - row["hie_plan_100_old"]).days
            if moved != 0:
                emit(row, "hie_redated", f"HIE planned finish moved {moved:+d} days, no change from us", moved)
        if pd.notna(row["expected_receipt_date_old"]) and pd.notna(row["expected_receipt_date_new"]):
            moved = (row["expected_receipt_date_new"] - row["expected_receipt_date_old"]).days
            if moved != 0:
                emit(row, "pi_redated", f"expected receipt moved {moved:+d} days", moved)

    fresh = pd.DataFrame(events)
    if not existing.empty:
        existing = existing[existing["to_snapshot"] != stamp]   # re-running a day replaces it
    log = pd.concat([existing, fresh], ignore_index=True) if not fresh.empty else existing
    log.to_csv(log_path, index=False)
    return log
