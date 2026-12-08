"""What happened to every PO line at HIE, and whose days the slip was.

Per line (PO + SKU):

* PO submitted, original PI date, current expected receipt date
* HIE start, 25 % / 75 % / 100 % complete — actual where produced, HIE's plan
  where not yet
* similar orders placed *after* this one and *before* it finished, and how many
  of their units HIE built first

Attribution is mechanical, not statistical, so it can be defended line by line.
Late days are split into three buckets, in this order:

    late days       = completion - original PI date            (0 if on time)
    plan changes    = units of later orders HIE built first / pool daily throughput
    overload        = how far the PI date was already unachievable the day the PO
                      was placed: (units ahead in HIE's queue + this line) at
                      HIE's *demonstrated* throughput (a good 4-week stretch, not
                      the average — HIE's bad weeks must not excuse HIE), plus
                      HIE's release lag, vs PI
    HIE execution   = whatever is left

"Plan changes" is capacity HIE spent on orders we placed after this one. Those
orders only exist because the plan moved after it was set.
"Overload" is shared: we ordered beyond HIE's demonstrated capacity and HIE
accepted a PI date its own backlog could not support. The fix is in how PI
dates are set and how much is released at once, not in HIE's execution.
"HIE execution" is the remainder: the line had the capacity and still finished late.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Dict, List

import numpy as np
import pandas as pd

from .batches import CapacityProfile, pool_of
from .settings import PredictSettings


@dataclass
class History:
    lines: pd.DataFrame            # one row per PO line, milestones + attribution
    similar_orders: pd.DataFrame   # pairs: line -> later similar order placed while it was open
    behaviour: pd.DataFrame        # per pool: historical rates replayed by scenario B
    summary: Dict[str, object]     # the verdict


def _milestone_dates(dates: np.ndarray, qtys: np.ndarray, denominator: float,
                     fractions: List[float]) -> List[object]:
    """First date on which cumulative qty reaches each fraction of the denominator."""
    if denominator <= 0 or len(dates) == 0:
        return [pd.NaT] * len(fractions)
    order = np.argsort(dates, kind="stable")
    cum = np.cumsum(qtys[order])
    out: List[object] = []
    for frac in fractions:
        hit = np.nonzero(cum >= frac * denominator - 1e-9)[0]
        out.append(pd.Timestamp(dates[order][hit[0]]) if len(hit) else pd.NaT)
    return out


def _label(frac: float) -> str:
    return f"{int(round(frac * 100))}"


def line_milestones(lines: pd.DataFrame, hie: pd.DataFrame, as_of: pd.Timestamp,
                    settings: PredictSettings) -> pd.DataFrame:
    fr: List[float] = settings.milestones
    matched = hie[hie["matched_po"]]
    groups = {key: grp for key, grp in matched.groupby(["po_key", "sku"])}
    records: List[Dict[str, object]] = []
    for row in lines.itertuples(index=False):
        grp = groups.get((row.po_key, row.sku))
        effective = float(row.qty_ordered - row.qty_cancelled)
        rec: Dict[str, object] = {"po_key": row.po_key, "sku": row.sku}
        if grp is None or grp.empty:
            done_qty = sched_qty = 0.0
            rec.update(hie_first_date=pd.NaT, hie_last_date=pd.NaT, start_actual=pd.NaT)
            actual = [pd.NaT] * len(fr)
            planned = [pd.NaT] * len(fr)
            stale_qty = 0.0
        else:
            done = grp[grp["is_complete"]]
            done_qty = float(done["qty"].sum())
            sched_qty = float(grp.loc[~grp["is_complete"], "qty"].sum())
            stale_qty = float(grp.loc[grp["stale_open"], "qty"].sum())
            denom_a = effective if effective > 0 else done_qty
            if row.closed and done_qty > 0:
                denom_a = min(denom_a, done_qty)   # closed short: done is what it was
            actual = _milestone_dates(done["date"].values, done["qty"].values.astype(float), denom_a, fr)
            planned = _milestone_dates(grp["date"].values, grp["qty"].values.astype(float),
                                       effective if effective > 0 else done_qty + sched_qty, fr)
            rec.update(hie_first_date=grp["date"].min(), hie_last_date=grp["date"].max(),
                       start_actual=done["date"].min() if not done.empty else pd.NaT)
        on_plan = done_qty + sched_qty
        if row.closed and done_qty == 0 and row.qty_received == 0:
            status = "cancelled"
        elif done_qty > 0 and (done_qty >= effective - 1e-9 or row.closed):
            status = "complete"
        elif done_qty > 0:
            status = "in_production"
        elif sched_qty > 0:
            status = "scheduled"
        else:
            status = "unscheduled"
        rec.update(
            status=status, qty_effective=effective, qty_produced=done_qty, qty_scheduled=sched_qty,
            qty_stale_open=stale_qty,
            qty_unscheduled=max(0.0, effective - on_plan) if status not in ("complete", "cancelled") else 0.0,
            qty_plan_vs_po=on_plan - effective,
        )
        for frac, a, p in zip(fr, actual, planned):
            rec[f"actual_{_label(frac)}"] = a
            rec[f"hie_plan_{_label(frac)}"] = p
        records.append(rec)
    out = lines.merge(pd.DataFrame(records), on=["po_key", "sku"], how="left")
    done_col = f"actual_{_label(1.0)}"
    out["completion_date"] = out[done_col]
    days = lambda a, b: (out[a] - out[b]).dt.days
    out["queue_days"] = days("start_actual", "po_date")
    out["build_days"] = days("completion_date", "start_actual")
    out["lead_days"] = days("completion_date", "po_date")
    out["promised_lead_days"] = days("original_pi_date", "po_date")
    out["slip_vs_pi_days"] = days("completion_date", "original_pi_date")
    out["pi_redate_days"] = days("expected_receipt_date", "original_pi_date")
    return out


def similar_orders(lines: pd.DataFrame, hie: pd.DataFrame, as_of: pd.Timestamp,
                   settings: PredictSettings) -> pd.DataFrame:
    """For every line that has started: later similar orders placed before it finished."""
    lines = lines.copy()
    lines["pool"] = pool_of(lines, settings)
    lines["open_until"] = lines["completion_date"].fillna(as_of)
    produced = hie[hie["is_complete"] & hie["matched_po"]].merge(
        lines[["po_key", "sku", "po_date"]], on=["po_key", "sku"], how="inner")
    produced["pool"] = pool_of(produced, settings)
    pairs: List[pd.DataFrame] = []
    active = lines[lines["status"].isin(["complete", "in_production", "scheduled"])
                   & lines["po_date"].notna()]
    for row in active.itertuples(index=False):
        peers = lines[(lines["pool"] == row.pool) & (lines["po_date"] > row.po_date)
                      & (lines["po_date"] < row.open_until)
                      & ~((lines["po_key"] == row.po_key) & (lines["sku"] == row.sku))]
        if peers.empty:
            continue
        built = produced[(produced["pool"] == row.pool) & (produced["po_date"] > row.po_date)
                         & (produced["date"] >= row.po_date) & (produced["date"] < row.open_until)]
        built_first = built.groupby(["po_key", "sku"])["qty"].sum()
        frame = peers[["po_key", "po_number", "sku", "family", "po_date", "qty_ordered", "qty_cancelled"]].copy()
        frame.columns = ["later_po_key", "later_po_number", "later_sku", "later_family", "later_po_date",
                         "later_qty_ordered", "later_qty_cancelled"]
        frame["later_units_built_first"] = [
            float(built_first.get((pk, sk), 0.0)) for pk, sk in zip(frame["later_po_key"], frame["later_sku"])]
        frame.insert(0, "po_key", row.po_key)
        frame.insert(1, "po_number", row.po_number)
        frame.insert(2, "sku", row.sku)
        frame.insert(3, "family", row.family)
        frame.insert(4, "po_date", row.po_date)
        frame.insert(5, "open_until", row.open_until)
        frame["same_family"] = frame["later_family"] == row.family
        frame["days_after_po"] = (frame["later_po_date"] - row.po_date).dt.days
        pairs.append(frame)
    cols = ["po_key", "po_number", "sku", "family", "po_date", "open_until", "later_po_key", "later_po_number",
            "later_sku", "later_family", "later_po_date", "later_qty_ordered", "later_qty_cancelled",
            "later_units_built_first", "same_family", "days_after_po"]
    return pd.concat(pairs, ignore_index=True) if pairs else pd.DataFrame(columns=cols)


def release_lag(lines: pd.DataFrame, settings: PredictSettings) -> tuple[pd.Series, float]:
    """HIE's admin lag from PO to first production when nothing is in the way.

    A low percentile of observed queue days per pool. The median would fold
    queue wait into the lag, and queue wait is already modelled by capacity —
    counting it twice is how a forecast becomes needlessly pessimistic. A pool
    with too few started lines borrows the HIE-wide value.
    """
    q = settings.release_lag_percentile / 100.0
    started = lines[lines["queue_days"].notna()].copy()
    started["pool"] = pool_of(started, settings)
    overall = float(started["queue_days"].quantile(q)) if len(started) else 0.0
    per_pool = started.groupby("pool")["queue_days"].agg(lambda s: s.quantile(q) if len(s) >= 5 else np.nan)
    return per_pool.fillna(overall).clip(lower=0).rename("release_lag_days"), overall


def _actual_backlog(lines: pd.DataFrame, hie: pd.DataFrame) -> List[float]:
    """Units of older same-pool lines not yet built on the day each line was placed.

    = ordered by older lines - produced for older lines before that day.
    Vectorised per pool (two masks per line, no group-by inside the loop):
    thousands of real batches would otherwise take minutes.
    """
    produced = hie[hie["is_complete"] & hie["matched_po"]].merge(
        lines[["po_key", "sku", "po_date", "pool"]], on=["po_key", "sku"], how="inner")
    out = pd.Series(0.0, index=lines.index)
    for pool, grp in lines[lines["po_date"].notna()].groupby("pool"):
        po_dates = grp["po_date"].values
        eff = grp["qty_effective"].clip(lower=0).values
        pr = produced[produced["pool"] == pool]
        p_line_date = pr["po_date"].values
        p_date = pr["date"].values
        p_qty = pr["qty"].values.astype(float)
        for idx, d in zip(grp.index, po_dates):
            older = po_dates < d
            if not older.any():
                continue
            built = p_qty[(p_line_date < d) & (p_date < d)].sum()
            out[idx] = max(0.0, float(eff[older].sum()) - float(built))
    return out.tolist()


def _fair_backlog(lines: pd.DataFrame, profiles: Dict[str, CapacityProfile]) -> pd.Series:
    """Backlog each line would have met if HIE had run at its demonstrated rate.

    Weekly fluid queue per pool: backlog = max(0, backlog + orders - demonstrated
    capacity). Backlog that exists only because HIE ran below its own
    demonstrated rate is HIE's, so it is excluded here and lands in HIE's bucket.
    """
    out = pd.Series(0.0, index=lines.index)
    valid = lines[lines["po_date"].notna()]
    for pool, grp in valid.groupby("pool"):
        cap = (profiles.get(pool) or profiles["ALL HIE"]).weekly_demonstrated
        weeks = grp["po_date"].dt.to_period("W-SUN")
        intake = grp.groupby(weeks)["qty_effective"].sum()
        span = pd.period_range(intake.index.min(), intake.index.max(), freq="W-SUN")
        intake = intake.reindex(span, fill_value=0.0)
        backlog_at_week_start: Dict[object, float] = {}
        level = 0.0
        for wk, qty in intake.items():
            backlog_at_week_start[wk] = level
            level = max(0.0, level + float(qty) - cap)
        for idx, row in grp.iterrows():
            wk = row["po_date"].to_period("W-SUN")
            same_week_older = grp[(weeks == wk) & (grp["po_date"] < row["po_date"])]["qty_effective"].sum()
            out[idx] = backlog_at_week_start.get(wk, 0.0) + float(same_week_older)
    return out


def attribute(lines: pd.DataFrame, pairs: pd.DataFrame, hie: pd.DataFrame,
              profiles: Dict[str, CapacityProfile], settings: PredictSettings) -> pd.DataFrame:
    out = lines.copy()
    out["pool"] = pool_of(out, settings)
    if pairs.empty:
        agg = pd.DataFrame(columns=["po_key", "sku", "later_orders", "later_units", "units_built_first",
                                    "later_cancelled_units"])
    else:
        agg = (pairs.groupby(["po_key", "sku"], as_index=False)
                    .agg(later_orders=("later_po_key", "size"), later_units=("later_qty_ordered", "sum"),
                         units_built_first=("later_units_built_first", "sum"),
                         later_cancelled_units=("later_qty_cancelled", "sum")))
    out = out.merge(agg, on=["po_key", "sku"], how="left")
    for col in ("later_orders", "later_units", "units_built_first", "later_cancelled_units"):
        out[col] = pd.to_numeric(out[col], errors="coerce").fillna(0.0)
    daily = out["pool"].map(lambda p: (profiles.get(p) or profiles["ALL HIE"]).weekly_mean / 7.0)
    out["displacement_days"] = np.where(daily > 0, out["units_built_first"] / daily, np.nan).round(1)

    lag_by_pool, lag_all = release_lag(out, settings)
    out["release_lag_days"] = out["pool"].map(lag_by_pool).fillna(lag_all)
    out["units_ahead_at_po"] = _actual_backlog(out, hie)
    out["fair_backlog_at_po"] = _fair_backlog(out, profiles)
    # Judged at HIE's demonstrated rate against the backlog HIE would have had
    # running at that rate. If even then the PI date could not be made, the
    # date was never real. If it could and wasn't, that is HIE.
    able = out["pool"].map(lambda p: (profiles.get(p) or profiles["ALL HIE"]).weekly_demonstrated / 7.0)
    feasible = out["po_date"] + pd.to_timedelta(
        out["release_lag_days"]
        + np.where(able > 0, (out["fair_backlog_at_po"] + out["qty_effective"]) / able, 0),
        unit="D")
    out["feasible_finish_at_po"] = feasible.dt.normalize()
    out["pi_shortfall_days"] = (out["feasible_finish_at_po"] - out["original_pi_date"]).dt.days

    late = out["slip_vs_pi_days"].clip(lower=0)
    judged = (out["status"] == "complete") & out["slip_vs_pi_days"].notna()
    ours = np.minimum(late, out["displacement_days"].fillna(0))
    overload = np.minimum(late - ours, out["pi_shortfall_days"].clip(lower=0).fillna(0))
    out["late_days"] = late.where(judged)
    out["our_days"] = ours.where(judged).round(1)
    out["overload_days"] = overload.where(judged).round(1)
    out["hie_days"] = (late - ours - overload).where(judged).round(1)
    out["disrupted"] = out["units_built_first"] > 0
    return out


def behaviour_rates(lines: pd.DataFrame, pairs: pd.DataFrame, profiles: Dict[str, CapacityProfile],
                    as_of: pd.Timestamp, settings: PredictSettings) -> pd.DataFrame:
    """What we historically do to a plan, per pool. Scenario B replays these."""
    window_start = as_of - pd.Timedelta(days=settings.lookback_days)
    recent = lines[lines["po_date"] > window_start]
    rows: List[Dict[str, object]] = []
    pools = sorted(set(lines["pool"].dropna()))
    for pool in pools:
        pl = lines[lines["pool"] == pool]
        rl = recent[recent["pool"] == pool]
        prof = profiles.get(pool) or profiles["ALL HIE"]
        started = pl[pl["start_actual"].notna()]
        # Units of later orders built while an older line in this pool was
        # still open, counted once per later order (a later order can sit in
        # several older lines' windows), spread over the lookback window.
        weeks = max(1.0, settings.lookback_days / 7.0)
        pp = pairs[(pairs["later_po_date"] > window_start)] if not pairs.empty else pairs
        if not pp.empty:
            fam_pool = lines.drop_duplicates(["po_key", "sku"]).set_index(["po_key", "sku"])["pool"]
            idx = pd.MultiIndex.from_frame(pp[["po_key", "sku"]].astype(object))
            pp = pp[fam_pool.reindex(idx).values == pool]
        jump_units = (float(pp.groupby(["later_po_key", "later_sku"])["later_units_built_first"].max().sum())
                      if not pp.empty else 0.0)
        jump_rate_weekly = jump_units / weeks
        jump_share = min(0.9, jump_rate_weekly / prof.weekly_mean) if prof.weekly_mean > 0 else 0.0
        cancel_rate = (float(rl["qty_cancelled"].sum()) / float(rl["qty_ordered"].sum())
                       if rl["qty_ordered"].sum() > 0 else 0.0)
        rows.append({
            "pool": pool,
            "lines": int(len(pl)),
            "lines_started": int(len(started)),
            "lines_disrupted": int(started["disrupted"].sum()),
            "release_lag_days": float(pl["release_lag_days"].iloc[0]) if len(pl) else 0.0,
            "queue_days_p50": float(started["queue_days"].median()) if len(started) else np.nan,
            "units_built_ahead_per_week": round(jump_rate_weekly, 1),
            "jump_share_of_capacity": round(jump_share, 3),
            "cancel_rate": round(cancel_rate, 3),
            "orders_per_week": round(len(rl) / weeks, 2),
            "units_ordered_per_week": round(float(rl["qty_ordered"].sum()) / weeks, 1),
        })
    out = pd.DataFrame(rows)
    if out.empty:
        return out
    return out


def _units_built_first_once(pairs: pd.DataFrame) -> float:
    if pairs.empty:
        return 0.0
    return float(pairs.drop_duplicates(["later_po_key", "later_sku"])["later_units_built_first"].sum())


def verdict(lines: pd.DataFrame, pairs: pd.DataFrame, settings: PredictSettings) -> Dict[str, object]:
    judged = lines[lines["late_days"].notna()]
    late = judged[judged["late_days"] > 0]
    total = float(late["late_days"].sum())
    buckets = {"ours": float(late["our_days"].sum()), "overload": float(late["overload_days"].sum()),
               "hie": float(late["hie_days"].sum())}
    share = {k: (v / total if total else 0.0) for k, v in buckets.items()}
    clean = judged[~judged["disrupted"]]["slip_vs_pi_days"]
    dirty = judged[judged["disrupted"]]["slip_vs_pi_days"]
    lead = max(share, key=share.get) if total else None
    if not len(judged):
        call = "Not enough completed lines with a PI date to judge yet."
    elif total == 0:
        call = "Completed lines are landing on or before their PI dates. Neither side is causing delay."
    elif share[lead] >= settings.verdict_primary_share:
        call = {
            "ours": ("Our plan changes are the primary driver. Most late days match capacity HIE spent "
                     "on orders we placed after the line was already in the queue."),
            "overload": ("Overload is the primary driver. Most PI dates were already unachievable the day "
                         "the PO was placed, given HIE's backlog and measured throughput."),
            "hie": ("HIE is the primary driver. Most late days happen on lines that had the capacity "
                    "and were not displaced by later orders."),
        }[lead]
    else:
        ranked = sorted(share, key=share.get, reverse=True)
        names = {"ours": "our plan changes", "overload": "overloaded PI dates", "hie": "HIE execution"}
        first = names[ranked[0]][0].upper() + names[ranked[0]][1:]
        call = (f"Shared. {first} ({share[ranked[0]]:.0%}) and "
                f"{names[ranked[1]]} ({share[ranked[1]]:.0%}) both carry a material share of the late days.")
    return {
        "call": call,
        "lines_total": int(len(lines)),
        "lines_complete_judged": int(len(judged)),
        "lines_late": int(len(late)),
        "pct_late": round(100.0 * len(late) / len(judged), 1) if len(judged) else None,
        "late_days_total": round(total, 0),
        "late_days_ours": round(buckets["ours"], 0),
        "late_days_overload": round(buckets["overload"], 0),
        "late_days_hie": round(buckets["hie"], 0),
        "share_ours": round(share["ours"], 3),
        "share_overload": round(share["overload"], 3),
        "share_hie": round(share["hie"], 3),
        "median_slip_clean": float(clean.median()) if len(clean) else None,
        "median_slip_disrupted": float(dirty.median()) if len(dirty) else None,
        "lines_clean": int(len(clean)),
        "lines_disrupted": int(len(dirty)),
        "units_built_ahead": round(_units_built_first_once(pairs), 0),
        "cancelled_units": round(float(lines["qty_cancelled"].sum()), 0),
        "median_pi_redate_days": float(lines["pi_redate_days"].median()) if lines["pi_redate_days"].notna().any() else None,
        "median_promised_lead_days": float(lines["promised_lead_days"].median()) if lines["promised_lead_days"].notna().any() else None,
        "median_actual_lead_days": float(judged["lead_days"].median()) if len(judged) else None,
    }


def build_history(lines: pd.DataFrame, hie: pd.DataFrame, profiles: Dict[str, CapacityProfile],
                  as_of: pd.Timestamp, settings: PredictSettings) -> History:
    staged = line_milestones(lines, hie, as_of, settings)
    pairs = similar_orders(staged, hie, as_of, settings)
    attributed = attribute(staged, pairs, hie, profiles, settings)
    rates = behaviour_rates(attributed, pairs, profiles, as_of, settings)
    return History(lines=attributed, similar_orders=pairs, behaviour=rates,
                   summary=verdict(attributed, pairs, settings))
