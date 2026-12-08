"""Adapter: CM Open Order Tracker + HIE weekly list history -> the engine's inputs.

Sources
-------
* ``hie_hist/<date>.csv`` — one file per weekly HIE open order list (the
  Supply Chain Hub cache). Columns: List, Tab, PO, Item, OrderDate, OrderQty,
  ProdQty, PI, Sched, Actual, Shipped, Online, TBA[, Packing, Warehouse,
  BGrade, Defect].
* ``CM_Open_Order_Tracker_1.xlsx`` — PO dates (PO View, Launch Lead Detail),
  requested completion dates, product lines (Open Orders), HIE's weekly
  schedule per open batch (PO View Batches) and the POs not on HIE's list yet.

What the columns mean (verified against PO View Batches)
--------------------------------------------------------
* **PI** is set when HIE confirms a batch and does not move: the original PI.
* **Actual** is HIE's *current* finish date — actual once built, projected
  before that. Its week-to-week moves are HIE re-dating the batch.
* **Online + TBA** is what is still unbuilt; ``ProdQty - Online - TBA`` is built.
* A batch is ``PO | Item | PI`` (``|2``, ``|3`` in file order when HIE repeats
  one), the same key the tracker uses.

Grain handed to the engine: one *line* per HIE batch, plus one line per PO
balance that is not on HIE's list yet. Production rows are the weekly increase
in built quantity, dated at the list date (the batch's last units at its
Actual date).

Measured changes
----------------
Diffing consecutive weekly lists turns "did we change the plan?" into counted
events instead of an inference: quantity edits, batches added to a PO HIE
already had, batches pulled before they were built, and HIE moving a finish
date with no change from us.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional

import numpy as np
import pandas as pd

from ..configuration import CanonicalRules
from ..extract.normalize import canonical_sku
from .inputs import Inputs, InputError
from .settings import PredictSettings

NUMERIC = ["OrderQty", "ProdQty", "Shipped", "Online", "TBA", "Packing", "Warehouse", "BGrade", "Defect"]


@dataclass
class TrackerData:
    inputs: Inputs
    batches: pd.DataFrame          # one row per HIE batch: the full measured life
    events: pd.DataFrame           # measured changes between weekly lists
    snapshot_dates: List[pd.Timestamp] = field(default_factory=list)


# ---------------------------------------------------------------- helpers --


def _dt(values) -> pd.Series:
    """Parse dates; typos outside 2000-2100 (e.g. 1027 for 2027) become blank, not a crash."""
    out = pd.Series(pd.to_datetime(values, errors="coerce"))
    out = out.where((out.dt.year >= 2000) & (out.dt.year <= 2100))
    return out.astype("datetime64[ns]")


def _sheet(path: Path, name: str, must_have: str) -> pd.DataFrame:
    """Tracker tabs carry a title band; find the header row by a known column."""
    for header in range(0, 8):
        frame = pd.read_excel(path, sheet_name=name, header=header)
        if must_have in [str(c).strip() for c in frame.columns]:
            frame.columns = [str(c).strip() for c in frame.columns]
            return frame
    raise InputError(f"tracker tab '{name}' has no '{must_have}' header in its first 8 rows")


def _po(values: pd.Series) -> pd.Series:
    return values.map(lambda v: (re.search(r"(\d+)", str(v)).group(1).lstrip("0") or "0")
                      if v is not None and re.search(r"(\d+)", str(v)) else pd.NA)


def product_line(item: str, rules: Dict[str, object]) -> str:
    """Model family from the SKU: 'BCP PRE BK RUSH BLA SW' -> 'BK RUSH'."""
    text = str(item or "").upper().strip()
    for prefix in rules.get("strip_prefixes", []):
        if text.startswith(str(prefix).upper() + " "):
            text = text[len(str(prefix)) + 1:]
            break
    tokens = text.split()
    if not tokens:
        return "UNKNOWN"
    two = {str(t).upper() for t in rules.get("two_token_heads", [])}
    return " ".join(tokens[:2]) if tokens[0] in two and len(tokens) > 1 else tokens[0]


def _estimate_po_dates(po_numbers: pd.Series, known: pd.Series) -> tuple[pd.Series, pd.Series]:
    """PO numbers are issued in sequence, so a PO's date can be read off its
    neighbours'. Known (PO -> date) pairs are made monotone, then interpolated.
    Returns (date, basis)."""
    pairs = (pd.DataFrame({"n": pd.to_numeric(known.index, errors="coerce"), "d": known.values})
               .dropna().sort_values("n"))
    if pairs.empty:
        return pd.Series(pd.NaT, index=po_numbers.index), pd.Series("unknown", index=po_numbers.index)
    pairs["d"] = pd.to_datetime(pairs["d"])
    pairs = pairs.groupby("n", as_index=False)["d"].min()
    pairs["d"] = pairs["d"].cummax()
    x = pairs["n"].values.astype(float)
    y = pairs["d"].values.astype("datetime64[D]").astype(float)
    n = pd.to_numeric(po_numbers, errors="coerce")
    est = pd.to_datetime(np.interp(n.fillna(x[0]).values, x, y), unit="D").normalize()
    direct = po_numbers.map(lambda p: known.get(p, pd.NaT))
    basis = np.where(direct.notna(), "tracker", "estimated from PO number sequence")
    out = pd.Series(np.where(direct.notna(), pd.to_datetime(direct), est), index=po_numbers.index)
    return pd.to_datetime(out), pd.Series(basis, index=po_numbers.index)


def _parse_weekly_schedule(text: object, year_hint: pd.Timestamp) -> List[tuple]:
    """'1/1 49 · 3/5 151' -> [(2027-01-01, 49), (2027-03-05, 151)]."""
    if text is None or (isinstance(text, float) and np.isnan(text)):
        return []
    out: List[tuple] = []
    for m, d, q in re.findall(r"(\d{1,2})/(\d{1,2})\s+(\d+)", str(text)):
        when = pd.Timestamp(year=year_hint.year, month=int(m), day=int(d))
        if when < year_hint - pd.Timedelta(days=120):        # crossed new year
            when = when.replace(year=year_hint.year + 1)
        out.append((when, float(q)))
    return out


# ------------------------------------------------------------- snapshots --

def load_snapshots(folder: Path) -> pd.DataFrame:
    files = sorted(folder.glob("*.csv"))
    if not files:
        raise InputError(f"no HIE weekly list CSVs found in {folder}")
    frames: List[pd.DataFrame] = []
    for f in files:
        d = pd.read_csv(f, dtype=str, keep_default_na=False, encoding="utf-8-sig")
        d["List"] = pd.to_datetime(d.get("List", f.stem).where(d.get("List", "") != "", f.stem)
                                   if "List" in d else f.stem, errors="coerce")
        d["_row"] = np.arange(len(d))
        frames.append(d)
    raw = pd.concat(frames, ignore_index=True)
    for col in NUMERIC:
        raw[col] = pd.to_numeric(raw[col], errors="coerce").fillna(0.0) if col in raw else 0.0
    for col in ("PI", "Sched", "Actual"):
        raw[col] = _dt(raw[col].replace("", pd.NA))
    raw["PO"] = _po(raw["PO"])
    raw["Item"] = raw["Item"].astype(str).str.strip()
    raw = raw[raw["PO"].notna() & (raw["Item"] != "")]
    # Batch key: PO | Item | PI, with |2, |3 in file order when HIE repeats one.
    pi_txt = raw["PI"].dt.strftime("%Y-%m-%d").fillna("noPI")
    base = raw["PO"].astype(str) + "|" + raw["Item"] + "|" + pi_txt
    dup = raw.sort_values(["List", "_row"]).groupby(["List", base]).cumcount()
    raw["key"] = base + np.where(dup.reindex(raw.index) > 0, "|" + (dup.reindex(raw.index) + 1).astype(str), "")
    raw["built"] = (raw["ProdQty"] - raw["Online"] - raw["TBA"]).clip(lower=0)
    raw["open_qty"] = raw["Online"] + raw["TBA"]
    return raw.sort_values(["key", "List"]).reset_index(drop=True)


def _link_re_pis(snap: pd.DataFrame) -> pd.DataFrame:
    """If HIE re-issues a PI, the batch key changes. Link a key that vanished to a
    same PO+Item key that appeared in the same transition with the same qty."""
    dates = sorted(snap["List"].unique())
    first = snap.groupby("key")["List"].min()
    last = snap.groupby("key")["List"].max()
    qty = snap.groupby("key")["OrderQty"].first()
    poi = snap.groupby("key").apply(lambda g: g["PO"].iloc[0] + "|" + g["Item"].iloc[0])
    alias: Dict[str, str] = {}
    for i in range(len(dates) - 1):
        gone = last[last == dates[i]].index
        new = first[first == dates[i + 1]].index
        if not len(gone) or not len(new):
            continue
        pool = {k: (poi[k], qty[k]) for k in new}
        for g in gone:
            match = next((k for k, v in pool.items() if v == (poi[g], qty[g])), None)
            if match is not None:
                alias[match] = alias.get(g, g)
                pool.pop(match)
    snap = snap.copy()
    snap["batch"] = snap["key"].map(lambda k: alias.get(k, k))
    snap["pi_reissued"] = snap["key"] != snap["batch"]
    return snap


def batch_life(snap: pd.DataFrame, as_of: pd.Timestamp) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """(batches, production rows, events) from the weekly panel."""
    dates = sorted(snap["List"].unique())
    latest, earliest = dates[-1], dates[0]
    next_date = {d: dates[i + 1] for i, d in enumerate(dates[:-1])}
    po_first = snap.groupby("PO")["List"].min()
    rows: List[dict] = []
    prod: List[dict] = []
    events: List[dict] = []

    for batch, g in snap.groupby("batch", sort=False):
        g = g.sort_values("List")
        first, last = g.iloc[0], g.iloc[-1]
        prod_qty = float(last["ProdQty"]) or float(last["OrderQty"])
        on_latest = last["List"] == latest
        done_rows = g[g["open_qty"] <= 0]
        completion = pd.NaT
        if not done_rows.empty:
            hit = done_rows.iloc[0]
            completion = (hit["Actual"] if pd.notna(hit["Actual"]) and hit["Actual"] <= hit["List"] + pd.Timedelta(days=7)
                          else hit["List"])
        if on_latest:
            state = "complete" if pd.notna(completion) else ("open")
        elif pd.notna(completion):
            state = "complete"
        else:
            gap = (next_date.get(last["List"], latest) - last["List"]).days
            # Dropped off with units open. Across a long gap in the history it
            # may simply have finished unseen; otherwise it was pulled.
            state = "dropped_in_gap" if gap > 21 else "removed_open"
            if state == "dropped_in_gap":
                completion = last["Actual"] if pd.notna(last["Actual"]) else next_date.get(last["List"])
        censored = first["List"] == earliest and first["built"] > 0
        # Weekly built increases are production.
        prev = 0.0
        for r in g.itertuples(index=False):
            inc = float(r.built) - prev
            if inc > 0:
                when = r.List
                if r.open_qty <= 0 and pd.notna(r.Actual) and r.Actual <= r.List:
                    when = r.Actual
                prod.append({"batch": batch, "date": when, "qty": inc, "is_complete": True})
            prev = max(prev, float(r.built))
        if state == "dropped_in_gap" and prod_qty > prev:
            prod.append({"batch": batch, "date": completion, "qty": prod_qty - prev, "is_complete": True})
        # Measured changes.
        q = g["OrderQty"].values
        a = g["Actual"].values
        for i in range(1, len(g)):
            d = g.iloc[i]["List"]
            if q[i] != q[i - 1]:
                events.append({"date": d, "batch": batch, "event": "qty_changed", "by": "us",
                               "delta": float(q[i] - q[i - 1]),
                               "detail": f"{q[i - 1]:.0f} -> {q[i]:.0f} units"})
            elif pd.notna(a[i]) and pd.notna(a[i - 1]) and g.iloc[i - 1]["open_qty"] > 0:
                moved = int((pd.Timestamp(a[i]) - pd.Timestamp(a[i - 1])).days)
                if moved > 0:
                    events.append({"date": d, "batch": batch, "event": "hie_redated_later", "by": "HIE",
                                   "delta": moved, "detail": f"finish moved +{moved} d, no change from us"})
                elif moved < 0:
                    events.append({"date": d, "batch": batch, "event": "hie_pulled_in", "by": "HIE",
                                   "delta": moved, "detail": f"finish moved {moved} d"})
        if g["pi_reissued"].any():
            events.append({"date": g.loc[g["pi_reissued"], "List"].iloc[0], "batch": batch,
                           "event": "pi_reissued", "by": "HIE", "delta": None, "detail": "HIE issued a new PI date"})
        if first["List"] > earliest and po_first[first["PO"]] < first["List"]:
            events.append({"date": first["List"], "batch": batch, "event": "batch_added_to_existing_po", "by": "us",
                           "delta": float(first["OrderQty"]),
                           "detail": f"{first['OrderQty']:.0f} units added to PO {first['PO']} after HIE had it"})
        if state == "removed_open":
            events.append({"date": next_date.get(last["List"], latest), "batch": batch, "event": "batch_removed_open",
                           "by": "us", "delta": -float(last["open_qty"]),
                           "detail": f"{last['open_qty']:.0f} unbuilt units dropped off HIE's list"})
        a_hist = g["Actual"].dropna()
        rows.append({
            "batch": batch, "po_number": first["PO"], "item": first["Item"], "tab": last["Tab"],
            "pi_date": g["PI"].dropna().iloc[0] if g["PI"].notna().any() else pd.NaT,
            "first_seen": first["List"], "last_seen": last["List"],
            "first_finish_shown": a_hist.iloc[0] if len(a_hist) else pd.NaT,
            "current_finish": last["Actual"], "qty_first": float(first["OrderQty"]),
            "qty_last": float(last["OrderQty"]), "prod_qty": prod_qty, "built": float(last["built"]),
            "open_qty": float(last["open_qty"]) if on_latest else 0.0,
            "tba_qty": float(last["TBA"]) if on_latest else 0.0,
            "state": state, "completion": completion, "left_censored": bool(censored),
            "hie_redate_days": float(sum(e["delta"] for e in events if e["batch"] == batch
                                         and e["event"] == "hie_redated_later")),
        })
    return pd.DataFrame(rows), pd.DataFrame(prod), pd.DataFrame(events)


# ---------------------------------------------------------------- tracker --

def load_tracker(settings: PredictSettings, rules: CanonicalRules, as_of: Optional[pd.Timestamp]) -> TrackerData:
    tracker_path: Path = settings.tracker_file
    if not tracker_path.is_file():
        raise InputError(f"tracker not found: {tracker_path}")
    snap = _link_re_pis(load_snapshots(settings.snapshot_dir))
    latest = snap["List"].max()
    as_of = (as_of or latest).normalize()
    snap = snap[snap["List"] <= as_of]
    batches, prod, events = batch_life(snap, as_of)

    # PO dates: tracker where it has them, the PO number sequence where it doesn't.
    po_view = _sheet(tracker_path, "PO View", "PO Date")
    lead = _sheet(tracker_path, "Launch Lead Detail", "PO Date")
    known = pd.concat([
        pd.Series(_dt(po_view["PO Date"]).values, index=_po(po_view["PO"])),
        pd.Series(_dt(lead["PO Date"]).values, index=_po(lead["PO"])),
    ]).dropna()
    known = known.groupby(level=0).min()
    batches["po_date"], batches["po_date_basis"] = _estimate_po_dates(batches["po_number"], known)
    req = (lead.assign(po=_po(lead["PO"]), item=lead["Item"].astype(str).str.strip())
               .dropna(subset=["Requested Completion"])
               .groupby(["po", "item"])["Requested Completion"].min())
    batches["requested_date"] = [req.get((p, i), pd.NaT) for p, i in zip(batches["po_number"], batches["item"])]

    # Product line: the tracker's own classification first, the SKU rule second.
    oo = _sheet(tracker_path, "Open Orders", "Product Line")
    line_by_item = (oo.dropna(subset=["Product Line"]).assign(item=oo["Item"].astype(str).str.strip())
                      .drop_duplicates("item").set_index("item")["Product Line"].astype(str).str.upper())
    batches["family"] = [line_by_item.get(i) or product_line(i, settings.product_line_rules) for i in batches["item"]]

    # POs HIE has not put on its list yet: balance open in NetSuite.
    stage = po_view["Stage"].astype(str)
    pending = po_view[stage.str.startswith("Not on HIE list")].copy()
    pending["po_number"] = _po(pending["PO"])
    pending["item"] = pending["Item"].astype(str).str.strip()
    pending["qty"] = pd.to_numeric(pending["NetSuite Remaining"], errors="coerce").fillna(0.0)
    pending = pending[pending["qty"] > 0]
    pending["po_date"], pending["po_date_basis"] = _estimate_po_dates(pending["po_number"], known)
    tab_by_line = batches.groupby("family")["tab"].agg(lambda s: s.mode().iloc[0] if len(s.mode()) else None)
    tab_by_prefix = batches.assign(p=batches["item"].str.split().str[:2].str.join(" ")).groupby("p")["tab"].agg(
        lambda s: s.mode().iloc[0])

    # ---- lines --------------------------------------------------------
    lines = pd.DataFrame({
        "po_key": batches["batch"], "po_number": batches["po_number"],
        "sku": canonical_sku(batches["item"], rules), "category": batches["family"],
        "family": batches["family"], "tab": batches["tab"], "po_date": batches["po_date"],
        "po_date_basis": batches["po_date_basis"],
        "original_pi_date": batches["pi_date"], "expected_receipt_date": batches["current_finish"],
        "requested_date": batches["requested_date"], "first_seen_on_hie_list": batches["first_seen"],
        "qty_ordered": np.where(batches["state"] == "removed_open", batches["qty_last"], batches["prod_qty"]),
        "qty_first_listed": batches["qty_first"],
        "qty_received": batches["built"], "closed": batches["state"] == "removed_open",
        "hie_redate_days": batches["hie_redate_days"], "left_censored": batches["left_censored"],
        "batch_state": batches["state"],
    })
    lines["qty_cancelled"] = np.where(lines["closed"], (lines["qty_ordered"] - lines["qty_received"]).clip(lower=0), 0.0)
    if not pending.empty:
        fam = [line_by_item.get(i) or product_line(i, settings.product_line_rules) for i in pending["item"]]
        add = pd.DataFrame({
            "po_key": pending["po_number"] + "|" + pending["item"] + "|NOT ON HIE LIST",
            "po_number": pending["po_number"], "sku": canonical_sku(pending["item"], rules),
            "category": fam, "family": fam,
            "tab": [tab_by_line.get(f) or tab_by_prefix.get(" ".join(i.split()[:2])) for f, i in zip(fam, pending["item"])],
            "po_date": pending["po_date"], "po_date_basis": pending["po_date_basis"],
            "original_pi_date": pd.NaT,
            "expected_receipt_date": _dt(pending["NetSuite Expected Receipt"]) if "NetSuite Expected Receipt" in pending else pd.NaT,
            "requested_date": pd.NaT, "first_seen_on_hie_list": pd.NaT,
            "qty_ordered": pending["qty"], "qty_first_listed": np.nan, "qty_received": 0.0, "closed": False,
            "hie_redate_days": 0.0, "left_censored": False, "batch_state": "not_on_hie_list", "qty_cancelled": 0.0,
        })
        lines = pd.concat([lines, add], ignore_index=True)

    # ---- HIE rows: production history + current plan ----------------
    meta = lines.set_index("po_key")[["sku", "family", "tab"]]
    prod = prod.merge(meta, left_on="batch", right_index=True, how="left").rename(columns={"batch": "po_key"})
    prod["status"] = "completed"
    plan_rows: List[dict] = []
    pvb = _sheet(tracker_path, "PO View Batches", "Weekly Schedule")
    pvb_key = (_po(pvb["PO"]).astype(str) + "|" + pvb["Item"].astype(str).str.strip() + "|"
               + _dt(pvb["PI Date"]).dt.strftime("%Y-%m-%d").fillna("noPI"))
    weekly = dict(zip(pvb_key, pvb["Weekly Schedule"]))
    for b in batches[(batches["state"] == "open") & (batches["open_qty"] > 0)].itertuples(index=False):
        sched_qty = b.open_qty - b.tba_qty
        if sched_qty <= 0:
            continue
        parts = _parse_weekly_schedule(weekly.get(b.batch.rsplit("|", 1)[0] if b.batch.count("|") > 2 else b.batch),
                                       as_of)
        if parts and abs(sum(q for _, q in parts) - sched_qty) <= max(1.0, 0.05 * sched_qty):
            plan_rows += [{"po_key": b.batch, "date": d, "qty": q} for d, q in parts]
        elif pd.notna(b.current_finish):
            plan_rows.append({"po_key": b.batch, "date": b.current_finish, "qty": sched_qty})
        # no date and no schedule: left unscheduled on purpose
    plan = pd.DataFrame(plan_rows, columns=["po_key", "date", "qty"])
    plan = plan.merge(meta, left_on="po_key", right_index=True, how="left")
    plan["status"] = "scheduled"
    plan["is_complete"] = False
    hie = pd.concat([prod, plan], ignore_index=True)
    hie["date"] = pd.to_datetime(hie["date"]).dt.normalize()
    hie["b_grade"] = 0.0
    hie["stale_open"] = (~hie["is_complete"]) & (hie["date"] <= as_of)
    hie["matched_po"] = True
    hie = hie[hie["qty"] > 0].reset_index(drop=True)

    ev = events.copy()
    if not ev.empty:
        ev = ev.merge(lines.set_index("po_key")[["po_number", "sku", "family", "tab"]],
                      left_on="batch", right_index=True, how="left")
    exceptions = [{"type": "po_date_estimated", "po": p, "sku": None,
                   "detail": "PO date read off the PO number sequence (not in tracker)"}
                  for p in sorted(lines.loc[lines["po_date_basis"] != "tracker", "po_number"].dropna().unique())]
    return TrackerData(inputs=Inputs(po_lines=lines, hie_rows=hie, as_of=as_of, exceptions=exceptions),
                       batches=batches, events=ev, snapshot_dates=sorted(snap["List"].unique()))
