"""Predict when every open unit finishes — two ways.

**A · Plan frozen.**  We stop touching the plan. HIE works its current schedule
(held where its throughput supports it), then builds every unscheduled unit oldest PO first, in its own typical batch
size, at its own measured throughput, starting after its own typical queue time
between PO and first production.

**B · Business as usual.**  Same factory, but we keep doing what history says
we do: a share of HIE's capacity goes to later orders built ahead of the queue
(``jump_share_of_capacity``), lines lose the historical cancellation share, and
HIE's release lag (PO to first production when nothing is in the way) is the
same in both: queue wait comes out of the capacity simulation, not a lag.

``B - A`` per line is the cost, in days, of our own post-plan behaviour.

Each scenario runs at the expected (P50) and conservative (P25) throughput, so
every date comes with a "could be as late as".
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Dict, List, Tuple

import numpy as np
import pandas as pd

from .batches import ALL_POOL, CapacityProfile, pool_of
from .settings import PredictSettings

OPEN_STATUSES: Tuple[str, ...] = ("in_production", "scheduled", "unscheduled")


@dataclass
class Forecast:
    lines: pd.DataFrame       # one row per open line: A vs B, expected vs conservative
    batches: pd.DataFrame     # predicted HIE batches (scenario, line, batch, qty, start, end)


@dataclass(frozen=True)
class _Scenario:
    name: str                 # "A" or "B"
    band: str                 # "expected" or "conservative"


def _week_start(as_of: pd.Timestamp) -> pd.Timestamp:
    """Monday after the as-of date: nothing new is built in the current week."""
    return (as_of + pd.Timedelta(days=7 - as_of.weekday())).normalize()


def _fill(capacity: np.ndarray, used: np.ndarray, earliest_week: float, qty: float,
          origin: pd.Timestamp) -> Tuple[object, object, float]:
    """Consume ``qty`` units from weekly buckets starting at ``earliest_week``.

    Returns (start date, end date, week the run ended in). Days are interpolated
    within a week by the share of that week's capacity consumed.
    """
    w = int(np.floor(max(0.0, earliest_week)))
    remaining = qty
    start = end = pd.NaT
    while remaining > 1e-9 and w < len(capacity):
        free = capacity[w] - used[w]
        if free > 1e-9:
            take = min(free, remaining)
            frac_start = used[w] / capacity[w] if capacity[w] else 0.0
            if pd.isna(start):
                start = origin + pd.Timedelta(days=7 * (w + frac_start))
            used[w] += take
            remaining -= take
            end = origin + pd.Timedelta(days=7 * (w + used[w] / capacity[w]))
        if remaining > 1e-9:
            w += 1
    if remaining > 1e-9:
        return start, pd.NaT, float(len(capacity))
    return pd.Timestamp(start).normalize(), pd.Timestamp(end).normalize(), float(w)


def _batch_sizes(qty: float, run_size: float) -> List[float]:
    if qty <= 0:
        return []
    if run_size <= 0 or run_size >= qty:
        return [qty]
    n = int(np.floor(qty / run_size))
    sizes = [run_size] * n
    rest = qty - run_size * n
    if rest > 1e-9:
        # A tail under half a run rides with the last batch, as HIE would.
        if rest < run_size / 2 and sizes:
            sizes[-1] += rest
        else:
            sizes.append(rest)
    return sizes


def _milestones(events: List[Tuple[pd.Timestamp, float]], denominator: float,
                fractions: List[float]) -> List[object]:
    if denominator <= 0 or not events or any(pd.isna(d) for d, _ in events):
        known = [(d, q) for d, q in events if not pd.isna(d)]
        if not known:
            return [pd.NaT] * len(fractions)
        events = known
    events = sorted(events, key=lambda e: e[0])
    cum = np.cumsum([q for _, q in events])
    out: List[object] = []
    for frac in fractions:
        hit = np.nonzero(cum >= frac * denominator - 1e-6)[0]
        out.append(events[hit[0]][0] if len(hit) else pd.NaT)
    return out


def _simulate(open_lines: pd.DataFrame, hie: pd.DataFrame, profile: CapacityProfile,
              rates: Dict[str, float], scenario: _Scenario, as_of: pd.Timestamp,
              settings: PredictSettings) -> Tuple[List[Dict[str, object]], List[Dict[str, object]]]:
    origin = _week_start(as_of)
    weekly = profile.weekly_expected if scenario.band == "expected" else profile.weekly_conservative
    weekly = weekly if weekly > 0 else profile.weekly_mean
    jump = rates.get("jump_share_of_capacity", 0.0) if (scenario.name == "B" and settings.replay_queue_jumps) else 0.0
    cancel = rates.get("cancel_rate", 0.0) if (scenario.name == "B" and settings.replay_cancellations) else 0.0
    lag_days = float(rates.get("release_lag_days", 0.0) or 0.0)

    horizon = settings.horizon_weeks
    capacity = np.full(horizon, weekly * (1.0 - jump), dtype=float)
    used = np.zeros(horizon, dtype=float)

    # HIE's own open schedule goes first, in HIE's date order, through the same
    # capacity. A row holds its HIE date when throughput supports it; where HIE
    # has booked more than it builds in this scenario, the overflow rolls
    # forward. Past-dated rows HIE has not closed are late and land in the
    # first available week. One queue for everything keeps the scenarios
    # consistent: less capacity can never make a line finish earlier.
    keys = set(zip(open_lines["po_key"], open_lines["sku"]))
    plan = hie[(~hie["is_complete"]) & hie["matched_po"]].copy()
    plan = plan[[k in keys for k in zip(plan["po_key"], plan["sku"])]].sort_values(["date", "po_key", "sku"])
    plan_events: Dict[Tuple[str, str], List[Tuple[pd.Timestamp, float]]] = {}
    for r in plan.itertuples(index=False):
        wk = max(0.0, (r.date - origin).days / 7.0)
        _, done, _ = _fill(capacity, used, wk, float(r.qty), origin)
        if not pd.isna(done):
            done = max(done, r.date)
        plan_events.setdefault((r.po_key, r.sku), []).append((done, float(r.qty)))

    line_out: List[Dict[str, object]] = []
    batch_out: List[Dict[str, object]] = []
    queue = open_lines.sort_values(["po_date", "po_key", "sku"])
    for line in queue.itertuples(index=False):
        events: List[Tuple[pd.Timestamp, float]] = list(plan_events.get((line.po_key, line.sku), []))
        produced = float(line.qty_produced)
        if produced > 0:
            last_done = line.start_actual if pd.isna(line.hie_last_date) else min(line.hie_last_date, as_of)
            events.append((pd.Timestamp(last_done), produced))
        # A what-if line is the plan being tested: it is never assumed cancelled.
        line_cancel = 0.0 if bool(getattr(line, "no_cancel", False) or False) else cancel
        unscheduled = float(line.qty_unscheduled) * (1.0 - line_cancel)
        denominator = sum(q for _, q in events) + unscheduled
        earliest = max(origin, line.po_date + pd.Timedelta(days=lag_days))
        not_before = getattr(line, "not_before", pd.NaT)
        if not pd.isna(not_before):
            # A what-if line placed at the front of the queue still waits for
            # HIE's normal release lag from its real PO date.
            earliest = max(earliest, pd.Timestamp(not_before))
        known = [d for d, _ in events if not pd.isna(d)]
        if known:
            earliest = max(earliest, max(known))
        earliest_week = (earliest - origin).days / 7.0
        sizes = _batch_sizes(unscheduled, profile.run_qty_p50)
        for i, size in enumerate(sizes, start=1):
            start, end, wk = _fill(capacity, used, earliest_week, size, origin)
            batch_out.append({
                "scenario": scenario.name, "band": scenario.band, "pool": profile.pool,
                "po_key": line.po_key, "po_number": line.po_number, "sku": line.sku,
                "batch": i, "batches": len(sizes), "qty": round(size, 0),
                "start": start, "end": end,
            })
            if pd.isna(end) or pd.isna(start):
                events.append((end, size))
            else:
                # Spread the batch over its days so 25 % / 75 % land inside it.
                span = (end - start).days
                for k in range(1, 5):
                    events.append((start + pd.Timedelta(days=round(span * k / 4)), size / 4))
            if not pd.isna(end):
                earliest_week = wk
        ms = _milestones(events, denominator, settings.milestones)
        rec: Dict[str, object] = {"po_key": line.po_key, "sku": line.sku}
        for frac, d in zip(settings.milestones, ms):
            rec[f"{scenario.name}_{scenario.band}_{int(round(frac * 100))}"] = d
        rec[f"{scenario.name}_{scenario.band}_beyond_horizon"] = any(pd.isna(d) for d, _ in events)
        line_out.append(rec)
    return line_out, batch_out


def forecast(lines: pd.DataFrame, hie: pd.DataFrame, profiles: Dict[str, CapacityProfile],
             behaviour: pd.DataFrame, as_of: pd.Timestamp, settings: PredictSettings) -> Forecast:
    open_lines = lines[lines["status"].isin(OPEN_STATUSES)].copy()
    open_lines["pool"] = pool_of(open_lines, settings)
    rates_by_pool: Dict[str, Dict[str, float]] = (
        {r["pool"]: r for r in behaviour.to_dict("records")} if not behaviour.empty else {})

    all_lines: List[Dict[str, object]] = []
    all_batches: List[Dict[str, object]] = []
    merged: pd.DataFrame | None = None
    for scenario in (_Scenario("A", "expected"), _Scenario("A", "conservative"),
                     _Scenario("B", "expected"), _Scenario("B", "conservative")):
        rows: List[Dict[str, object]] = []
        for pool, group in open_lines.groupby("pool"):
            profile = profiles.get(pool) or profiles[ALL_POOL]
            if profile.weekly_mean <= 0:
                continue          # no measured throughput: reported, not invented
            lo, bo = _simulate(group, hie, profile, rates_by_pool.get(pool, {}), scenario, as_of, settings)
            rows.extend(lo)
            all_batches.extend(bo)
        frame = pd.DataFrame(rows)
        if frame.empty:
            continue
        merged = frame if merged is None else merged.merge(frame, on=["po_key", "sku"], how="outer")

    keep = ["po_key", "po_number", "sku", "family", "pool", "status", "po_date", "original_pi_date",
            "expected_receipt_date", "qty_effective", "qty_produced", "qty_scheduled", "qty_unscheduled",
            "qty_stale_open", f"hie_plan_100"]
    out = open_lines[[c for c in keep if c in open_lines.columns]]
    if merged is not None:
        out = out.merge(merged, on=["po_key", "sku"], how="left")
        for name in ("A", "B"):
            col = f"{name}_expected_100"
            if col in out.columns:
                out[f"{name}_slip_vs_pi_days"] = (out[col] - out["original_pi_date"]).dt.days
        if {"A_expected_100", "B_expected_100"} <= set(out.columns):
            out["cost_of_changes_days"] = (out["B_expected_100"] - out["A_expected_100"]).dt.days
    else:
        out = out.assign(note="no measured HIE throughput for any pool")
    no_capacity = [p for p in open_lines["pool"].unique()
                   if (profiles.get(p) or profiles[ALL_POOL]).weekly_mean <= 0]
    if no_capacity:
        out.loc[out["pool"].isin(no_capacity), "note"] = "no measured HIE throughput — not forecast"
    return Forecast(lines=out.sort_values(["po_date", "po_key", "sku"]).reset_index(drop=True),
                    batches=pd.DataFrame(all_batches))
