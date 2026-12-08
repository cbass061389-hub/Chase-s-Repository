"""Launch what-if: drop proposed lines into HIE's real queue and see when they land.

Each proposal is placed in the same capacity simulation as every open line, so
its date reflects the backlog ahead of it, HIE's batch sizes and its measured
weekly output — not a rule of thumb. Two placements:

* ``back``  — a normal new PO: it waits behind everything already open. Existing
  lines do not move.
* ``front`` — the proposal jumps every unscheduled line in its department (a
  rush or a post-plan swap). HIE's already-listed schedule still goes first.
  The report shows which existing lines it pushes, and by how much.

Inputs per proposal (CSV columns): ``name``, ``family`` or ``dept``, ``qty``,
``launch_date``; optional ``po_date`` (default: as-of), ``distribution_days``,
``priority`` (back/front), ``unit_price``.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Dict, Optional

import numpy as np
import pandas as pd

from .batches import pool_of
from .forecast import OPEN_STATUSES, forecast
from .inputs import InputError
from .settings import PredictSettings

PRIORITIES = ("back", "front")
REQUIRED = ("name", "qty", "launch_date")


@dataclass
class LaunchTest:
    proposals: pd.DataFrame   # one row per proposal: dates by scenario, ready vs launch, verdict
    impact: pd.DataFrame      # existing lines a front-of-queue proposal pushes later
    summary: Dict[str, object]


def _family_and_pool(row: pd.Series, lines: pd.DataFrame, settings: PredictSettings) -> tuple:
    """(family as HIE history spells it, the capacity pool the proposal competes in)."""
    family_in = str(row.get("family") or "").strip()
    known = lines[lines["family"].astype(str).str.upper() == family_in.upper()] if family_in else lines.iloc[0:0]
    family = str(known["family"].iat[0]) if len(known) else family_in.upper()
    dept = row.get("dept")
    if isinstance(dept, str) and dept.strip():
        return family or dept.strip(), dept.strip()
    if not family_in:
        raise InputError(f"proposal {row['name']!r}: give a family (e.g. BK RUSH) or a dept (e.g. P2 (UNITBC))")
    if known.empty:
        raise InputError(f"proposal {row['name']!r}: family {family_in!r} has no HIE history; give its dept instead")
    if settings.capacity_pool == "tab":
        return family, str(known["tab"].mode().iat[0])
    return family, family


def _proposal_lines(proposals: pd.DataFrame, lines: pd.DataFrame, behaviour: pd.DataFrame,
                    as_of: pd.Timestamp, settings: PredictSettings, priority: str) -> pd.DataFrame:
    missing = [c for c in REQUIRED if c not in proposals.columns]
    if missing:
        raise InputError(f"launch proposals are missing column(s): {', '.join(missing)}")
    if "family" not in proposals.columns and "dept" not in proposals.columns:
        raise InputError("launch proposals need a family or a dept column")
    lag = ({r["pool"]: float(r.get("release_lag_days") or 0.0) for r in behaviour.to_dict("records")}
           if not behaviour.empty else {})
    open_dates = lines.loc[lines["status"].isin(OPEN_STATUSES), "po_date"].dropna()
    front_date = (open_dates.min() if len(open_dates) else as_of) - pd.Timedelta(days=1)
    back_date = (open_dates.max() if len(open_dates) else as_of) + pd.Timedelta(days=1)
    rows = []
    for i, p in proposals.reset_index(drop=True).iterrows():
        qty = float(p["qty"])
        if qty <= 0:
            raise InputError(f"proposal {p['name']!r}: qty must be positive")
        family, pool = _family_and_pool(p, lines, settings)
        po_date = pd.Timestamp(p["po_date"]) if pd.notna(p.get("po_date")) else as_of
        prio = str(p.get("priority") or priority).strip().lower()
        if prio not in PRIORITIES:
            raise InputError(f"proposal {p['name']!r}: priority must be one of {PRIORITIES}")
        rows.append({
            "po_key": f"WHATIF-{i + 1}|{p['name']}", "po_number": f"WHATIF-{i + 1}", "sku": str(p["name"]),
            "family": family, "tab": pool, "status": "unscheduled",
            # The queue is ordered by PO date: a front proposal sorts ahead of every open line,
            # and not_before keeps HIE's release lag from its real PO date.
            "po_date": front_date if prio == "front" else max(po_date, back_date),
            "not_before": po_date + pd.Timedelta(days=lag.get(pool, 0.0)),
            "original_pi_date": pd.NaT, "expected_receipt_date": pd.NaT, "hie_last_date": pd.NaT,
            "start_actual": pd.NaT, "qty_effective": qty, "qty_produced": 0.0, "qty_scheduled": 0.0,
            "qty_unscheduled": qty, "qty_stale_open": 0.0, "hie_plan_100": pd.NaT, "no_cancel": True,
            "_priority": prio, "_po_date": po_date,
        })
    return pd.DataFrame(rows)


def launch_test(lines: pd.DataFrame, hie_rows: pd.DataFrame, profiles: dict, behaviour: pd.DataFrame,
                as_of: pd.Timestamp, settings: PredictSettings, proposals: pd.DataFrame,
                priority: str = "back", distribution_days: int = 42,
                baseline: Optional[pd.DataFrame] = None) -> LaunchTest:
    """Forecast proposals inside the live queue. ``baseline`` = forecast lines without them (reused if given)."""
    new = _proposal_lines(proposals, lines, behaviour, as_of, settings, priority)
    base = baseline if baseline is not None else forecast(lines, hie_rows, profiles, behaviour, as_of, settings).lines
    combined = pd.concat([lines.assign(not_before=pd.NaT, no_cancel=False), new.drop(columns=["_priority", "_po_date"])],
                         ignore_index=True)
    with_new = forecast(combined, hie_rows, profiles, behaviour, as_of, settings).lines

    src = proposals.reset_index(drop=True)
    got = with_new.set_index("po_key")
    out = []
    for i, n in new.iterrows():
        p = src.iloc[i]
        f = got.loc[n["po_key"]] if n["po_key"] in got.index else pd.Series(dtype=object)
        dist = int(p["distribution_days"]) if pd.notna(p.get("distribution_days")) else distribution_days
        launch = pd.Timestamp(p["launch_date"])
        rec = {"name": n["sku"], "dept": n["tab"], "priority": n["_priority"], "qty": n["qty_effective"],
               "po_date": n["_po_date"], "launch_date": launch, "distribution_days": dist}
        for label, col in (("leave_alone", "A_expected_100"), ("leave_alone_slow", "A_conservative_100"),
                           ("as_usual", "B_expected_100"), ("as_usual_slow", "B_conservative_100")):
            rec[f"hie_finish_{label}"] = f.get(col, pd.NaT)
        for label in ("leave_alone", "as_usual"):
            fin = rec[f"hie_finish_{label}"]
            rec[f"ready_{label}"] = fin + pd.Timedelta(days=dist) if pd.notna(fin) else pd.NaT
            rec[f"ready_vs_launch_days_{label}"] = (rec[f"ready_{label}"] - launch).days if pd.notna(fin) else np.nan
        # Latest PO date that still makes launch, if the queue ahead stays as it is today.
        lead = (rec["hie_finish_leave_alone"] - n["_po_date"]).days if pd.notna(rec["hie_finish_leave_alone"]) else np.nan
        rec["order_by_date_leave_alone"] = (launch - pd.Timedelta(days=dist + lead)) if pd.notna(lead) else pd.NaT
        la, au = rec["ready_vs_launch_days_leave_alone"], rec["ready_vs_launch_days_as_usual"]
        beyond = bool(f.get("A_expected_beyond_horizon", False))
        rec["verdict"] = (f"beyond the {settings.horizon_weeks}-week forecast horizon: department backlog too deep"
                          if pd.isna(la) and beyond else
                          "no HIE capacity measured for this dept" if pd.isna(la) else
                          "late even if nobody touches the plan" if la > 0 else
                          "at risk: late if we keep changing plans" if au > 0 else "makes launch")
        if "unit_price" in p and pd.notna(p.get("unit_price")):
            rec["value"] = float(p["unit_price"]) * n["qty_effective"]
        out.append(rec)
    result = pd.DataFrame(out)

    # Who gets pushed: existing lines whose plan-frozen finish moved later.
    keep = ["po_key", "po_number", "sku", "pool", "status", "qty_effective"]
    cmp_ = base[[c for c in keep + ["A_expected_100"] if c in base.columns]].merge(
        with_new[["po_key", "sku", "A_expected_100"]].rename(columns={"A_expected_100": "with_proposal"}),
        on=["po_key", "sku"])
    cmp_["pushed_days"] = (cmp_["with_proposal"] - cmp_["A_expected_100"]).dt.days
    impact = (cmp_[cmp_["pushed_days"] > 0].rename(columns={"A_expected_100": "finish_before"})
              .sort_values(["pushed_days", "qty_effective"], ascending=False).reset_index(drop=True))
    summary = {
        "as_of": str(as_of.date()), "proposals": len(result),
        "make_launch": int((result["verdict"] == "makes launch").sum()),
        "at_risk": int(result["verdict"].str.startswith("at risk").sum()),
        "late": int(result["verdict"].str.startswith("late").sum()),
        "existing_lines_pushed": int(len(impact)),
        "existing_units_pushed": float(impact["qty_effective"].sum()) if len(impact) else 0.0,
        "median_push_days": float(impact["pushed_days"].median()) if len(impact) else 0.0,
        # How far out each proposal's department is already booked, before the proposals.
        "booked_through": {str(pool): (str(d.date()) if pd.notna(d) else None)
                           for pool, d in base.assign(pool=base["pool"].astype(str))
                           .groupby("pool")["A_expected_100"].max().items()
                           if pool in set(result["dept"].astype(str))},
    }
    return LaunchTest(proposals=result, impact=impact, summary=summary)


def proposals_template() -> pd.DataFrame:
    """Example input: copy, edit, run."""
    return pd.DataFrame([
        {"name": "BK RUSH NEW COLOR NW", "family": "BK RUSH", "dept": "", "qty": 600, "po_date": "",
         "launch_date": "2027-09-01", "distribution_days": 42, "priority": "back", "unit_price": 140},
        {"name": "P3 NEW LTD LL", "family": "P3", "dept": "", "qty": 200, "po_date": "",
         "launch_date": "2027-10-15", "distribution_days": 42, "priority": "front", "unit_price": 310},
    ])
