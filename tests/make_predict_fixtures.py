"""Synthetic HIE factory for the prediction tests.

The real PO export and HIEProdFlat are business data and never committed. This
builds inputs with the same headers from a small factory simulation where the
truth is known: how many rush orders jumped the queue, and how often HIE lost
capacity on its own. The tests check the engine recovers those causes.

Run directly to drop a demo set into data/drop/predict/:

    python -m tests.make_predict_fixtures
"""

from __future__ import annotations

import random
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List

import pandas as pd

FAMILIES: Dict[str, Dict[str, object]] = {
    "Playing Cues": {"cap": 420, "skus": ["P3 REVO BLK", "P3 REVO WHT", "SP2 PNK", "SP2 BLU", "BK RUSH 2"]},
    "Cases": {"cap": 300, "skus": ["URBAN 3X5 BLK", "URBAN 3X5 GRY", "ROADLINE 2X4", "SPORT 2X4"]},
    "Shafts": {"cap": 200, "skus": ["REVO 12.4", "REVO 11.8", "314-3 UNI", "Z-3 UNI"]},
}


@dataclass
class _Line:
    po: str
    sku: str
    family: str
    po_date: pd.Timestamp
    qty: int
    rush: bool
    pi_date: pd.Timestamp
    cancelled: int = 0
    produced: List[tuple] = field(default_factory=list)

    @property
    def remaining(self) -> int:
        return self.qty - self.cancelled - sum(q for _, q in self.produced)


def simulate(seed: int = 7, rush_rate: float = 0.35, hie_stall_rate: float = 0.15, load: float = 0.85,
             as_of: str = "2026-12-08", start: str = "2025-03-03",
             schedule_weeks_ahead: int = 6) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Return (po_export, hie_prod_flat) with NetSuite / HIEProdFlat headers."""
    rng = random.Random(seed)
    t0, t_end = pd.Timestamp(start), pd.Timestamp(as_of)
    lines: List[_Line] = []
    po_seq = 24000
    day = t0
    while day < t_end:
        for fam, spec in FAMILIES.items():
            # Planned volume sized to `load` x HIE capacity, net of rush volume.
            planned_rate = max(0.0, load * float(spec["cap"]) - rush_rate * 150) / (3 * 330)
            if rng.random() < planned_rate:              # a planned order
                po_seq += 1
                for sku in rng.sample(spec["skus"], rng.randint(2, 4)):
                    lines.append(_Line(f"PO{po_seq}", sku, fam, day, rng.choice([150, 200, 300, 400, 600]),
                                       False, day + pd.Timedelta(days=84)))
            if rng.random() < rush_rate:                 # a post-plan add / change
                po_seq += 1
                sku = rng.choice(spec["skus"])
                lines.append(_Line(f"PO{po_seq}", sku, fam, day + pd.Timedelta(days=rng.randint(1, 5)),
                                   rng.choice([100, 150, 200]), True, day + pd.Timedelta(days=84)))
        day += pd.Timedelta(days=7)
    for ln in lines:
        if rng.random() < 0.06:
            ln.cancelled = int(ln.qty * rng.choice([0.25, 0.5, 1.0]))

    horizon_end = t_end + pd.Timedelta(weeks=schedule_weeks_ahead)
    week = t0
    while week < horizon_end:
        for fam, spec in FAMILIES.items():
            cap = float(spec["cap"]) * (0.35 if rng.random() < hie_stall_rate else 1.0)
            # HIE releases an order ~3 weeks after it is placed; rush orders go first.
            ready = [l for l in lines if l.family == fam and l.remaining > 0
                     and l.po_date + pd.Timedelta(days=21 if not l.rush else 7) <= week]
            ready.sort(key=lambda l: (not l.rush, l.po_date, l.po))
            for ln in ready:
                if cap <= 0:
                    break
                take = int(min(cap, ln.remaining))
                for d in range(5):                       # Mon-Fri entries
                    q = take // 5 + (1 if d < take % 5 else 0)
                    if q:
                        ln.produced.append((week + pd.Timedelta(days=d), q))
                cap -= take
        week += pd.Timedelta(days=7)

    po_rows, hie_rows = [], []
    for i, ln in enumerate(lines):
        built_by_asof = sum(q for d, q in ln.produced if d <= t_end)
        closed = ln.cancelled > 0 and (built_by_asof >= ln.qty - ln.cancelled)
        po_rows.append({
            "Date": ln.po_date.strftime("%m/%d/%Y"), "Expected Receipt Date":
                (ln.pi_date + pd.Timedelta(days=rng.choice([0, 0, 7, 14]))).strftime("%m/%d/%Y"),
            "Original PI Date": ln.pi_date.strftime("%m/%d/%Y"), "Legacy PO #": "", "Status": "Pending Receipt",
            "Document Number": ln.po, "Name": "HIE Industrial (Hamson)", "Inventory Location": "HIE",
            "Line ID": i, "Product Category": ln.family, "Item": f"PREDATOR : {ln.sku}",
            "Quantity": ln.qty, "Quantity Fulfilled/Received": min(built_by_asof, ln.qty - ln.cancelled)
            if closed else 0, "Quantity Remaining": ln.qty - built_by_asof,
            "Amount": ln.qty * 50.0, "$ Remaining": 0.0, "Closed": "T" if closed else "F",
            "Memo (Main)": "rush" if ln.rush else "", "Item Note": "",
        })
        for d, q in ln.produced:
            if d > horizon_end:
                continue
            hie_rows.append({"PO": ln.po.replace("PO", ""), "SKU": ln.sku, "Date": d.strftime("%Y-%m-%d"),
                             "Qty": q, "Status": "Completed" if d <= t_end else "Scheduled", "B Grade": 0})
    # Planned orders HIE has not put on the schedule yet stay off HIEProdFlat.
    hie = pd.DataFrame(hie_rows)
    future = pd.to_datetime(hie["Date"]) > t_end
    sched_cut = t_end + pd.Timedelta(weeks=schedule_weeks_ahead)
    hie = hie[~future | (pd.to_datetime(hie["Date"]) <= sched_cut)]
    return pd.DataFrame(po_rows), hie.reset_index(drop=True)


def write(target: Path, **kwargs: object) -> tuple[Path, Path]:
    target.mkdir(parents=True, exist_ok=True)
    po, hie = simulate(**kwargs)
    po_path, hie_path = target / "po_lines.csv", target / "hie_schedule.csv"
    po.to_csv(po_path, index=False)
    hie.to_csv(hie_path, index=False)
    return po_path, hie_path


if __name__ == "__main__":
    root = Path(__file__).resolve().parent.parent
    print(write(root / "data" / "drop" / "predict"))
