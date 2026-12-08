"""How HIE actually builds: runs (batches), run sizes, and weekly throughput.

A *run* is consecutive production of one SKU with no gap longer than
``run_gap_days`` — HIE combining two POs of the same SKU on the line shows up as
one run, which is the point: that is the batch HIE really schedules.

Throughput is measured from completed rows only. The schedule HIE has promised
is a plan; what it has produced is a fact, and the forecast is built on facts.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Dict

import numpy as np
import pandas as pd

from .settings import PredictSettings

ALL_POOL: str = "ALL HIE"


@dataclass(frozen=True)
class CapacityProfile:
    pool: str
    basis: str                       # "family" or "all-HIE fallback"
    weeks_observed: int
    weekly_expected: float           # units/week at expected percentile
    weekly_conservative: float       # units/week at conservative percentile
    weekly_mean: float
    weekly_demonstrated: float       # a good 4-week stretch: what HIE can do
    run_qty_p50: float
    run_qty_p75: float
    run_days_p50: float
    runs_per_line_p50: float
    days_between_runs_p50: float
    runs_observed: int

    @property
    def daily_expected(self) -> float:
        return self.weekly_expected / 7.0


def pool_of(frame: pd.DataFrame, settings: PredictSettings) -> pd.Series:
    """Capacity pool per row: the family, HIE's own department (tab), or all of HIE."""
    if settings.capacity_pool == "family":
        return frame["family"]
    if settings.capacity_pool == "tab" and "tab" in frame.columns:
        return frame["tab"].fillna(frame["family"]).astype(str)
    return pd.Series(ALL_POOL, index=frame.index)


def build_runs(rows: pd.DataFrame, gap_days: int) -> pd.DataFrame:
    """One row per run. Input: HIE rows with sku, family, date, qty, po_key."""
    if rows.empty:
        return pd.DataFrame(columns=["run_id", "sku", "family", "start", "end", "qty", "entries", "pos"])
    ordered: pd.DataFrame = rows.sort_values(["sku", "date"]).copy()
    gap = ordered.groupby("sku")["date"].diff().dt.days
    ordered["run_break"] = gap.isna() | (gap > gap_days)
    ordered["run_id"] = ordered["run_break"].cumsum()
    return (ordered.groupby("run_id", as_index=False)
                   .agg(sku=("sku", "first"), family=("family", "first"),
                        **({"tab": ("tab", "first")} if "tab" in ordered.columns else {}),
                        start=("date", "min"),
                        end=("date", "max"), qty=("qty", "sum"), entries=("qty", "size"),
                        pos=("po_key", "nunique")))


def _weekly(rows: pd.DataFrame) -> pd.Series:
    if rows.empty:
        return pd.Series(dtype=float)
    week = rows["date"].dt.to_period("W-SUN")
    weekly = rows.groupby(week)["qty"].sum()
    full = pd.period_range(weekly.index.min(), weekly.index.max(), freq="W-SUN")
    return weekly.reindex(full, fill_value=0.0).astype(float)


def _profile(pool: str, basis: str, done: pd.DataFrame, runs: pd.DataFrame,
             settings: PredictSettings) -> CapacityProfile:
    # Sustained throughput: 4-week rolling mean. HIE runs a family for a few
    # weeks and then switches, so single weeks swing between zero and a spike;
    # a percentile of raw weeks would call a normal changeover "no capacity".
    raw_weekly: pd.Series = _weekly(done)
    weekly: pd.Series = (raw_weekly.rolling(4, min_periods=4).mean().dropna()
                         if len(raw_weekly) >= 4 else raw_weekly)
    per_line = done.groupby(["po_key", "sku"])["date"]
    runs_per_line = runs.groupby("sku")["run_id"].count() if not runs.empty else pd.Series(dtype=float)
    between = (runs.sort_values(["sku", "start"]).groupby("sku")["start"].diff().dt.days.dropna()
               if not runs.empty else pd.Series(dtype=float))

    def pct(series: pd.Series, q: float) -> float:
        return float(np.percentile(series, q)) if len(series) else 0.0

    return CapacityProfile(
        pool=pool, basis=basis, weeks_observed=int(len(raw_weekly)),
        weekly_expected=pct(weekly, settings.expected_percentile),
        weekly_conservative=pct(weekly, settings.conservative_percentile),
        weekly_mean=float(raw_weekly.mean()) if len(raw_weekly) else 0.0,
        weekly_demonstrated=pct(weekly, settings.demonstrated_percentile),
        run_qty_p50=pct(runs["qty"], 50) if not runs.empty else 0.0,
        run_qty_p75=pct(runs["qty"], 75) if not runs.empty else 0.0,
        run_days_p50=pct((runs["end"] - runs["start"]).dt.days + 1, 50) if not runs.empty else 0.0,
        runs_per_line_p50=pct(per_line.nunique(), 50) if len(done) else 0.0,
        days_between_runs_p50=pct(between, 50),
        runs_observed=int(len(runs)),
    )


def capacity_profiles(hie: pd.DataFrame, as_of: pd.Timestamp,
                      settings: PredictSettings) -> tuple[Dict[str, CapacityProfile], pd.DataFrame]:
    """Profile per capacity pool, plus the run table for the whole history."""
    rows = hie.copy()
    rows["pool"] = pool_of(rows, settings)
    window_start = as_of - pd.Timedelta(days=settings.lookback_days)
    done = rows[rows["is_complete"] & (rows["date"] > window_start) & (rows["date"] <= as_of)]
    runs_all: pd.DataFrame = build_runs(rows[rows["is_complete"]], settings.run_gap_days)
    runs_window: pd.DataFrame = build_runs(done, settings.run_gap_days)
    runs_window["pool"] = pool_of(runs_window, settings) if not runs_window.empty else []

    fallback: CapacityProfile = _profile(ALL_POOL, "all-HIE", done, runs_window, settings)
    profiles: Dict[str, CapacityProfile] = {ALL_POOL: fallback}
    for pool in sorted(set(rows["pool"].dropna())):
        if pool == ALL_POOL:
            continue
        d = done[done["pool"] == pool]
        r = runs_window[runs_window["pool"] == pool] if not runs_window.empty else runs_window
        prof = _profile(pool, "family", d, r, settings)
        if prof.weeks_observed < settings.min_weeks_for_family_profile or prof.weekly_expected <= 0:
            # Too little history to trust: borrow HIE-wide pacing, scaled to this
            # family's share of HIE volume so a small family is not handed the
            # whole factory.
            share = float(d["qty"].sum() / done["qty"].sum()) if done["qty"].sum() else 0.0
            share = share if share > 0 else 1.0 / max(1, rows["pool"].nunique())
            prof = CapacityProfile(
                pool=pool, basis="all-HIE fallback", weeks_observed=prof.weeks_observed,
                weekly_expected=fallback.weekly_expected * share,
                weekly_conservative=fallback.weekly_conservative * share,
                weekly_mean=fallback.weekly_mean * share,
                weekly_demonstrated=fallback.weekly_demonstrated * share,
                run_qty_p50=prof.run_qty_p50 or fallback.run_qty_p50,
                run_qty_p75=prof.run_qty_p75 or fallback.run_qty_p75,
                run_days_p50=prof.run_days_p50 or fallback.run_days_p50,
                runs_per_line_p50=prof.runs_per_line_p50 or fallback.runs_per_line_p50,
                days_between_runs_p50=prof.days_between_runs_p50 or fallback.days_between_runs_p50,
                runs_observed=prof.runs_observed,
            )
        profiles[pool] = prof
    return profiles, runs_all


def profiles_frame(profiles: Dict[str, CapacityProfile]) -> pd.DataFrame:
    return pd.DataFrame([p.__dict__ for p in profiles.values()])
