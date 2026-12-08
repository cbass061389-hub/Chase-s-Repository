"""One call: load -> profile -> history -> forecast -> snapshot -> report."""

from __future__ import annotations

import json
import logging
import pickle
from dataclasses import dataclass
from pathlib import Path
from typing import Optional

import pandas as pd

from ..configuration import Config
from . import snapshots
from .batches import capacity_profiles, profiles_frame
from .forecast import forecast
from .history import build_history
from .inputs import load_inputs
from .report import write_html, write_workbook
from .settings import PredictSettings, load_settings
from .tracker import load_tracker

logger = logging.getLogger(__name__)


STATE_FILE = "model_state.pkl"


@dataclass
class ModelState:
    """The fitted model as of one HIE list: input to launch what-ifs."""
    lines: pd.DataFrame
    hie_rows: pd.DataFrame
    profiles: dict
    behaviour: pd.DataFrame
    as_of: pd.Timestamp


@dataclass
class RunResult:
    out_dir: Path
    workbook: Path
    report: Path
    summary: dict


def run(config: Config, as_of: Optional[pd.Timestamp] = None, settings: Optional[PredictSettings] = None,
        snapshot: bool = True, synthetic: bool = False) -> RunResult:
    settings = settings or load_settings(config)
    measured = pd.DataFrame()
    if settings.source == "tracker":
        data = load_tracker(settings, config.canonical, as_of)
        inputs, measured, as_of = data.inputs, data.events, data.inputs.as_of
        logger.info("HIE list history: %d weekly lists, %s to %s", len(data.snapshot_dates),
                    data.snapshot_dates[0].date(), data.snapshot_dates[-1].date())
    else:
        as_of = (as_of or pd.Timestamp.today()).normalize()
        inputs = load_inputs(settings, config.canonical, as_of)
    logger.info("loaded %d HIE PO lines, %d HIE schedule rows, %d exceptions",
                len(inputs.po_lines), len(inputs.hie_rows), len(inputs.exceptions))
    profiles, runs = capacity_profiles(inputs.hie_rows, as_of, settings)
    history = build_history(inputs.po_lines, inputs.hie_rows, profiles, as_of, settings)
    fc = forecast(history.lines, inputs.hie_rows, profiles, history.behaviour, as_of, settings)

    changes = measured
    if snapshot and settings.source != "tracker":
        snapshots.archive(history.lines, inputs.hie_rows, settings.history_dir, as_of)
        changes = snapshots.diff(settings.history_dir, as_of)

    out_dir = settings.output_dir / as_of.strftime("%Y-%m-%d")
    out_dir.mkdir(parents=True, exist_ok=True)
    prof = profiles_frame(profiles)
    workbook = out_dir / "HIE_Predictive_Schedule.xlsx"
    report = out_dir / "HIE_Predictive_Schedule.html"
    write_workbook(workbook, history, fc, prof, runs, changes, inputs.exceptions)
    write_html(report, history, fc, prof, changes, as_of, synthetic)
    # Everything a what-if needs, so launch tests run in seconds, not a full reload.
    with open(out_dir / STATE_FILE, "wb") as fh:
        pickle.dump(ModelState(lines=history.lines, hie_rows=inputs.hie_rows, profiles=profiles,
                               behaviour=history.behaviour, as_of=as_of), fh)
    (out_dir / "summary.json").write_text(json.dumps(history.summary, indent=2, default=str), encoding="utf-8")
    return RunResult(out_dir=out_dir, workbook=workbook, report=report, summary=history.summary)
