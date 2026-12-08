"""Typed view of the ``predict:`` section of ``sc/config.yaml``.

Strict on purpose: a typo in a column name or a percentile silently changes the
verdict this module exists to deliver, so a bad key fails at load.
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, List

from ..configuration import Config, ConfigError, expand

_PO_FIELDS: List[str] = [
    "po_date", "po_number", "vendor", "item", "category", "qty_ordered",
    "qty_received", "original_pi_date", "expected_receipt_date", "closed", "status",
]
_HIE_FIELDS: List[str] = ["po_number", "item", "date", "qty", "status", "b_grade"]
_OPTIONAL_FIELDS: frozenset = frozenset({"status", "b_grade", "closed", "expected_receipt_date", "vendor"})


def _need(mapping: Dict[str, Any], key: str, where: str) -> Any:
    if key not in mapping:
        raise ConfigError(f"missing required key '{key}' in predict.{where}")
    return mapping[key]


@dataclass(frozen=True)
class PredictSettings:
    po_file: Path
    hie_file: Path
    hie_sheet: str
    po_columns: Dict[str, str]
    hie_columns: Dict[str, str]
    vendor_match: List[str]
    po_key_pattern: str
    similarity_basis: str
    sku_prefix_tokens: int
    capacity_pool: str
    completed_statuses: List[str]
    past_dated_rows_are_complete: bool
    cancelled_po_values: List[str]
    milestones: List[float]
    run_gap_days: int
    lookback_days: int
    expected_percentile: float
    conservative_percentile: float
    min_weeks_for_family_profile: int
    horizon_weeks: int
    replay_queue_jumps: bool
    replay_cancellations: bool
    output_dir: Path
    history_dir: Path
    verdict_primary_share: float = 0.60
    source: str = "tracker"
    tracker_file: Path = Path()
    snapshot_dir: Path = Path()
    product_line_rules: Dict[str, Any] = None  # type: ignore[assignment]
    demonstrated_percentile: float = 80.0
    release_lag_percentile: float = 15.0

    @property
    def optional_fields(self) -> frozenset:
        return _OPTIONAL_FIELDS


def load_settings(config: Config) -> PredictSettings:
    raw: Dict[str, Any] = config.predict
    if not raw:
        raise ConfigError("config has no `predict:` section")

    def resolve(value: str) -> Path:
        path: Path = expand(value)
        return path if path.is_absolute() else config.repo_root / path

    inputs: Dict[str, Any] = _need(raw, "inputs", "")
    po_cols: Dict[str, str] = {str(k): str(v) for k, v in _need(inputs, "po_columns", "inputs").items()}
    hie_cols: Dict[str, str] = {str(k): str(v) for k, v in _need(inputs, "hie_columns", "inputs").items()}
    for name in _PO_FIELDS:
        if name not in po_cols and name not in _OPTIONAL_FIELDS:
            raise ConfigError(f"predict.inputs.po_columns is missing '{name}'")
    for name in _HIE_FIELDS:
        if name not in hie_cols and name not in _OPTIONAL_FIELDS:
            raise ConfigError(f"predict.inputs.hie_columns is missing '{name}'")

    sim: Dict[str, Any] = _need(raw, "similarity", "")
    basis: str = str(_need(sim, "basis", "similarity"))
    if basis not in ("category", "sku_prefix"):
        raise ConfigError("predict.similarity.basis must be 'category' or 'sku_prefix'")
    pool: str = str(sim.get("capacity_pool", "family"))
    if pool not in ("family", "tab", "all"):
        raise ConfigError("predict.similarity.capacity_pool must be 'family', 'tab' or 'all'")

    source: str = str(raw.get("source", "tracker"))
    if source not in ("tracker", "netsuite"):
        raise ConfigError("predict.source must be 'tracker' or 'netsuite'")
    trk: Dict[str, Any] = dict(raw.get("tracker") or {})
    batches: Dict[str, Any] = _need(raw, "batches", "")
    scen: Dict[str, Any] = _need(raw, "scenarios", "")
    milestones: List[float] = sorted(float(m) for m in _need(raw, "milestones", ""))
    if not milestones or milestones[-1] != 1.0 or milestones[0] <= 0:
        raise ConfigError("predict.milestones must be fractions in (0, 1] ending at 1.0")

    return PredictSettings(
        po_file=resolve(str(_need(inputs, "po_file", "inputs"))),
        hie_file=resolve(str(_need(inputs, "hie_file", "inputs"))),
        hie_sheet=str(inputs.get("hie_sheet", "HIEProdFlat")),
        po_columns=po_cols,
        hie_columns=hie_cols,
        vendor_match=[str(v).lower() for v in raw.get("vendor_match") or []],
        po_key_pattern=str(_need(raw, "po_key_pattern", "")),
        similarity_basis=basis,
        sku_prefix_tokens=int(sim.get("sku_prefix_tokens", 2)),
        capacity_pool=pool,
        completed_statuses=[str(s).strip().lower() for s in raw.get("completed_statuses") or []],
        past_dated_rows_are_complete=bool(raw.get("past_dated_rows_are_complete", True)),
        cancelled_po_values=[str(s).strip().upper() for s in raw.get("cancelled_po_values") or []],
        milestones=milestones,
        run_gap_days=int(_need(batches, "run_gap_days", "batches")),
        lookback_days=int(_need(batches, "lookback_days", "batches")),
        expected_percentile=float(_need(batches, "expected_percentile", "batches")),
        conservative_percentile=float(_need(batches, "conservative_percentile", "batches")),
        min_weeks_for_family_profile=int(batches.get("min_weeks_for_family_profile", 6)),
        horizon_weeks=int(_need(scen, "horizon_weeks", "scenarios")),
        replay_queue_jumps=bool(scen.get("replay_queue_jumps", True)),
        replay_cancellations=bool(scen.get("replay_cancellations", True)),
        output_dir=resolve(str(_need(raw, "output_dir", ""))),
        history_dir=resolve(str(_need(raw, "history_dir", ""))),
        verdict_primary_share=float(raw.get("verdict_primary_share", 0.60)),
        source=source,
        tracker_file=resolve(str(trk.get("tracker_file", "data/drop/predict/CM_Open_Order_Tracker_1.xlsx"))),
        snapshot_dir=resolve(str(trk.get("snapshot_dir", "data/drop/predict/hie_hist"))),
        product_line_rules=dict(trk.get("product_line_rules") or {}),
        demonstrated_percentile=float(batches.get("demonstrated_percentile", 80)),
        release_lag_percentile=float(batches.get("release_lag_percentile", 15)),
    )
