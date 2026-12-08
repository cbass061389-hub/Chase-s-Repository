"""Write the run: one Excel workbook for working the detail, one HTML page for the story.

The HTML leads with the answer (whose delay is it), then what to expect if we
stop touching the plan versus if we keep doing what we do, then HIE's batch
profile. The workbook carries every line so any number on the page can be
traced back to a PO.
"""

from __future__ import annotations

import html
from datetime import datetime, timezone
from pathlib import Path
from typing import Dict, List

import numpy as np
import pandas as pd

from .batches import profiles_frame
from .forecast import Forecast
from .history import History

BUCKETS = [("our_days", "Our plan changes", "series-1"),
           ("overload_days", "Overload (PI never achievable)", "series-2"),
           ("hie_days", "HIE execution", "series-3")]


def _fmt_date(value: object) -> str:
    return "—" if value is None or pd.isna(value) else pd.Timestamp(value).strftime("%d %b %Y")


def _fmt_num(value: object, digits: int = 0) -> str:
    if value is None or (isinstance(value, float) and np.isnan(value)) or pd.isna(value):
        return "—"
    return f"{float(value):,.{digits}f}"


def _table(frame: pd.DataFrame, columns: Dict[str, str], dates: List[str] = (), limit: int = 60) -> str:
    head = "".join(f"<th>{html.escape(label)}</th>" for label in columns.values())
    rows: List[str] = []
    for _, r in frame.head(limit).iterrows():
        cells = []
        for col in columns:
            v = r.get(col)
            if col in dates:
                text, cls = _fmt_date(v), ""
            elif isinstance(v, (int, float, np.integer, np.floating)) and not isinstance(v, bool):
                text, cls = _fmt_num(v, 1 if isinstance(v, float) and abs(v) < 10 and v % 1 else 0), "num"
            else:
                text, cls = ("—" if v is None or (not isinstance(v, str) and pd.isna(v)) else html.escape(str(v))), ""
            cells.append(f'<td class="{cls}">{text}</td>')
        rows.append("<tr>" + "".join(cells) + "</tr>")
    more = f'<p class="note">Showing {limit} of {len(frame)} — full list in the workbook.</p>' if len(frame) > limit else ""
    return f'<div class="scroll"><table><thead><tr>{head}</tr></thead><tbody>{"".join(rows)}</tbody></table></div>{more}'


def _attribution_bars(lines: pd.DataFrame) -> str:
    judged = lines[lines["late_days"].notna() & (lines["late_days"] > 0)]
    if judged.empty:
        return '<p class="note">No late completed lines to attribute.</p>'
    groups = [("All HIE", judged)] + [(f, g) for f, g in judged.groupby("family")]
    peak = max(float(g["late_days"].sum()) for _, g in groups)
    out: List[str] = ['<div class="legend">' + "".join(
        f'<span><i style="background:var(--{c})"></i>{html.escape(n)}</span>' for _, n, c in BUCKETS) + "</div>"]
    for name, g in groups:
        total = float(g["late_days"].sum())
        segs = []
        for col, label, color in BUCKETS:
            v = float(g[col].sum())
            if v <= 0:
                continue
            pct = 100.0 * v / total
            segs.append(f'<span class="seg" style="width:{100.0 * v / peak:.2f}%;background:var(--{color})" '
                        f'title="{html.escape(name)} · {html.escape(label)}: {v:,.0f} late days ({pct:.0f}%)"></span>')
        shares = " · ".join(f"{100.0 * float(g[c].sum()) / total:.0f}%" for c, _, _ in BUCKETS)
        out.append(f'<div class="barrow"><div class="barlabel">{html.escape(name)}'
                   f'<small>{len(g)} late lines · {total:,.0f} days</small></div>'
                   f'<div class="bar">{"".join(segs)}</div><div class="barval">{shares}</div></div>')
    return "".join(out)


EXCEL_MAX_ROWS = 1_000_000


def _similar_sheets(pairs: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """One row per line, plus the pairs that matter.

    Every later order in the same HIE department is too many rows for Excel
    (millions on a busy tab). The detail keeps same-product-line orders and any
    later order HIE actually built first; the roll-up keeps the full counts.
    """
    if pairs is None or pairs.empty:
        empty = pd.DataFrame({"note": ["no similar orders"]})
        return empty, empty
    keys = ["po_key", "po_number", "sku", "family", "po_date", "open_until"]
    jumped = pairs["later_units_built_first"] > 0
    rollup = (pairs.assign(
        same_family_orders=pairs["same_family"].astype(int),
        same_family_qty=pairs["later_qty_ordered"].where(pairs["same_family"], 0.0),
        orders_built_first=jumped.astype(int))
        .groupby(keys, dropna=False)
        .agg(later_orders_same_dept=("later_po_key", "size"),
             later_qty_same_dept=("later_qty_ordered", "sum"),
             later_qty_cancelled=("later_qty_cancelled", "sum"),
             same_family_orders=("same_family_orders", "sum"),
             same_family_qty=("same_family_qty", "sum"),
             orders_built_first=("orders_built_first", "sum"),
             units_built_first=("later_units_built_first", "sum"))
        .reset_index().sort_values("units_built_first", ascending=False))
    detail = pairs[pairs["same_family"] | jumped]
    detail = detail.sort_values(["later_units_built_first", "po_date"], ascending=[False, True])
    return rollup, detail.head(EXCEL_MAX_ROWS)


def write_workbook(path: Path, history: History, fc: Forecast, profiles: pd.DataFrame,
                   runs: pd.DataFrame, changes: pd.DataFrame, exceptions: List[dict]) -> None:
    summary = pd.DataFrame([{"metric": k, "value": v} for k, v in history.summary.items()])
    similar_rollup, similar_detail = _similar_sheets(history.similar_orders)
    sheets = {
        "Summary": summary,
        "Forecast by Line": fc.lines,
        "Forecast Batches": fc.batches,
        "Project History": history.lines.drop(columns=["pool"], errors="ignore"),
        "Similar Orders (by line)": similar_rollup,
        "Similar Orders (detail)": similar_detail,
        "Our Behaviour": history.behaviour,
        "HIE Batch Profile": profiles,
        "HIE Runs": runs,
        "Change Log": changes if changes is not None and not changes.empty
        else pd.DataFrame({"note": ["Builds from the second run onward — each run snapshots the inputs."]}),
        "Exceptions": pd.DataFrame(exceptions) if exceptions else pd.DataFrame({"note": ["none"]}),
    }
    with pd.ExcelWriter(path, engine="openpyxl") as xl:
        for name, frame in sheets.items():
            frame.head(EXCEL_MAX_ROWS).to_excel(xl, sheet_name=name, index=False)
            ws = xl.sheets[name]
            ws.freeze_panes = "A2"
            for col in ws.columns:
                width = max(len(str(c.value)) if c.value is not None else 0 for c in list(col)[:200])
                ws.column_dimensions[col[0].column_letter].width = min(40, max(10, width + 2))


def write_html(path: Path, history: History, fc: Forecast, profiles: pd.DataFrame,
               changes: pd.DataFrame, as_of: pd.Timestamp, synthetic: bool) -> None:
    s = history.summary
    L = fc.lines.copy()
    has_fc = "A_expected_100" in L.columns
    open_units = float(L["qty_effective"].sum() - L["qty_produced"].sum()) if len(L) else 0.0
    unsched = float(L["qty_unscheduled"].sum()) if len(L) else 0.0
    if has_fc:
        lateA = int((L["A_slip_vs_pi_days"] > 0).sum())
        lateB = int((L["B_slip_vs_pi_days"] > 0).sum())
        med_cost = L["cost_of_changes_days"].median()
        lastA, lastB = L["A_expected_100"].max(), L["B_expected_100"].max()
    else:
        lateA = lateB = 0
        med_cost = lastA = lastB = None

    fam_rows = []
    if has_fc:
        for fam, g in L.groupby("family"):
            fam_rows.append({"family": fam, "lines": len(g), "unscheduled": g["qty_unscheduled"].sum(),
                             "A": g["A_expected_100"].max(), "A_cons": g["A_conservative_100"].max(),
                             "B": g["B_expected_100"].max(), "B_cons": g["B_conservative_100"].max(),
                             "lateA": int((g["A_slip_vs_pi_days"] > 0).sum()),
                             "lateB": int((g["B_slip_vs_pi_days"] > 0).sum()),
                             "cost": g["cost_of_changes_days"].median()})
    fam = pd.DataFrame(fam_rows)

    worst = history.lines[history.lines["late_days"].fillna(0) > 0].sort_values("late_days", ascending=False)
    change_summary = ""
    if changes is not None and not changes.empty and "by" in changes.columns:
        recent_cut = as_of - pd.Timedelta(days=365)
        c = changes.copy()
        c["date"] = pd.to_datetime(c["date"])
        labels = {"batch_added_to_existing_po": "Batch added to a PO HIE already had",
                  "qty_changed": "Quantity changed on a listed batch",
                  "batch_removed_open": "Batch pulled before it was built",
                  "hie_redated_later": "HIE moved finish later (no change from us)",
                  "hie_pulled_in": "HIE pulled finish earlier",
                  "pi_reissued": "HIE re-issued the PI date"}
        agg = (c.groupby(["by", "event"])
                .agg(events=("event", "size"),
                     last_12m=("date", lambda d: int((d > recent_cut).sum())),
                     net=("delta", lambda v: pd.to_numeric(v, errors="coerce").sum()))
                .reset_index())
        agg["what"] = agg["event"].map(labels).fillna(agg["event"])
        agg = agg.sort_values(["by", "events"], ascending=[False, False])
        change_summary = ('<p class="note">Counted from consecutive weekly HIE lists — measured, not inferred. '
                          '"Net" is units for quantity events and days for date events.</p>'
                          + _table(agg, {"by": "Who", "what": "Change", "events": "All history",
                                         "last_12m": "Last 12 months", "net": "Net units / days"}))
    elif changes is not None and not changes.empty:
        counts = changes.groupby("event").agg(events=("event", "size"), net=("delta", "sum")).reset_index()
        change_summary = _table(counts, {"event": "Event", "events": "Count", "net": "Net units / days"})
    else:
        change_summary = ('<p class="note">No change log yet. Every run snapshots the PO export and HIE plan; '
                          'from the second run on, quantity edits after HIE scheduled, cancellations and HIE '
                          're-dates are logged as measured events instead of inferred.</p>')

    banner = ('<div class="banner">Demo run on synthetic data — the numbers below show the layout, '
              'not Predator\'s position.</div>' if synthetic else "")
    action = {
        "ours": "Freeze the plan inside HIE's queue window and route every add/expedite through one weekly change review.",
        "overload": "Set PI dates from HIE's demonstrated throughput and current backlog, and release large orders in waves HIE can absorb.",
        "hie": "Take the HIE-execution lines to HIE as a schedule-adherence conversation, with the per-line dates from the workbook.",
    }
    shares = {"ours": s.get("share_ours", 0), "overload": s.get("share_overload", 0), "hie": s.get("share_hie", 0)}
    lead = max(shares, key=shares.get)

    doc = f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>HIE Predictive Production Schedule</title>
<style>
.viz-root {{ color-scheme: light; --surface-1:#ffffff; --surface-2:#f6f6f4; --text-primary:#191919; --text-secondary:#666666;
  --rule:#e4e4e0; --series-1:#257de0; --series-2:#f47230; --series-3:#00b894; --warn:#b25e00; }}
@media (prefers-color-scheme: dark) {{ :root:where(:not([data-theme="light"])) .viz-root {{ color-scheme: dark;
  --surface-1:#191919; --surface-2:#222220; --text-primary:#efefef; --text-secondary:#9c9c9c; --rule:#333331;
  --series-1:#338ced; --series-2:#e76624; --series-3:#00a888; --warn:#f0a050; }} }}
body {{ margin:0; }}
.viz-root {{ background:var(--surface-1); color:var(--text-primary); font:14px/1.5 system-ui,-apple-system,Segoe UI,sans-serif;
  padding:32px clamp(16px,4vw,56px); max-width:1200px; margin:0 auto; }}
h1 {{ font-size:24px; margin:0 0 4px; }} h2 {{ font-size:18px; margin:36px 0 8px; }}
.sub, .note, small {{ color:var(--text-secondary); }} .note {{ font-size:13px; }}
.banner {{ border:1px solid var(--warn); color:var(--warn); padding:8px 12px; border-radius:6px; margin:12px 0; }}
.call {{ font-size:18px; font-weight:600; margin:16px 0 8px; }}
.tiles {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(180px,1fr)); gap:12px; margin:16px 0; }}
.tile {{ background:var(--surface-2); border-radius:8px; padding:12px 14px; }}
.tile b {{ display:block; font-size:24px; font-variant-numeric:tabular-nums; }} .tile span {{ color:var(--text-secondary); font-size:13px; }}
.legend {{ display:flex; gap:16px; flex-wrap:wrap; margin:8px 0 12px; font-size:13px; }}
.legend i {{ display:inline-block; width:10px; height:10px; border-radius:2px; margin-right:6px; vertical-align:-1px; }}
.barrow {{ display:grid; grid-template-columns:200px 1fr 150px; gap:12px; align-items:center; margin:6px 0; }}
.barlabel small {{ display:block; font-size:12px; }}
.bar {{ display:flex; gap:2px; height:18px; }} .seg {{ height:100%; }} .seg:first-child {{ border-radius:4px 0 0 4px; }}
.seg:last-child {{ border-radius:0 4px 4px 0; }} .seg:only-child {{ border-radius:4px; }} .seg:hover {{ opacity:.8; }}
.barval {{ font-size:12px; color:var(--text-secondary); font-variant-numeric:tabular-nums; }}
.scroll {{ overflow-x:auto; }} table {{ border-collapse:collapse; width:100%; font-size:13px; }}
th, td {{ text-align:left; padding:6px 10px; border-bottom:1px solid var(--rule); white-space:nowrap; }}
th {{ color:var(--text-secondary); font-weight:600; }} td.num {{ text-align:right; font-variant-numeric:tabular-nums; }}
ul {{ padding-left:20px; }}
</style></head>
<body><main class="viz-root">
<h1>HIE Predictive Production Schedule</h1>
<div class="sub">Data as of {_fmt_date(as_of)} · generated {datetime.now(timezone.utc).strftime('%d %b %Y %H:%M UTC')}</div>
{banner}

<h2>Executive summary</h2>
<div class="call">{html.escape(str(s.get('call')))}</div>
<div class="tiles">
  <div class="tile"><b>{_fmt_num(s.get('pct_late'))}%</b><span>of completed lines finished after original PI ({s.get('lines_late')} of {s.get('lines_complete_judged')})</span></div>
  <div class="tile"><b>{_fmt_num(100 * s.get('share_ours', 0))}%</b><span>of late days from our plan changes (later orders built first)</span></div>
  <div class="tile"><b>{_fmt_num(100 * s.get('share_overload', 0))}%</b><span>from PI dates that were never achievable</span></div>
  <div class="tile"><b>{_fmt_num(100 * s.get('share_hie', 0))}%</b><span>from HIE execution</span></div>
  <div class="tile"><b>{_fmt_num(med_cost)} days</b><span>median cost per open line if we keep changing the plan as we have</span></div>
</div>
<p><b>Recommended action:</b> {html.escape(action[lead])}</p>
<p class="note">Promised lead (PO → PI) median {_fmt_num(s.get('median_promised_lead_days'))} days; actual (PO → 100% at HIE) median
{_fmt_num(s.get('median_actual_lead_days'))} days. {_fmt_num(s.get('units_built_ahead'))} units of later orders were built ahead of older open lines;
{_fmt_num(s.get('cancelled_units'))} units were cancelled.</p>

<h2>Whose delay is it — completed lines</h2>
<p class="note">Late days on completed lines (completion vs original PI), split in order: capacity HIE spent on orders we placed later
→ PI dates that HIE's demonstrated throughput and fair backlog could never meet → whatever is left is HIE execution. Hover for values.</p>
{_attribution_bars(history.lines)}

<h2>What to expect — open lines</h2>
<p class="note"><b>A · Plan frozen:</b> we stop touching the plan; HIE works its current schedule (held where its throughput supports it, rolled forward where HIE has booked more than it builds), then builds the {_fmt_num(unsched)} unscheduled units
oldest-PO-first in its typical batch sizes. <b>B · Business as usual:</b> same, but later orders keep taking capacity at the historical rate and
the historical cancellation rate applies. Expected = median throughput; conservative = P25.</p>
<div class="tiles">
  <div class="tile"><b>{_fmt_num(open_units)}</b><span>open units across {len(L)} lines</span></div>
  <div class="tile"><b>{_fmt_date(lastA)}</b><span>last unit, plan frozen (A)</span></div>
  <div class="tile"><b>{_fmt_date(lastB)}</b><span>last unit, business as usual (B)</span></div>
  <div class="tile"><b>{lateA} → {lateB}</b><span>open lines late vs PI, A → B</span></div>
</div>
{_table(fam, {"family": "Family", "lines": "Open lines", "unscheduled": "Unscheduled units", "A": "A finish", "A_cons": "A conservative",
              "B": "B finish", "B_cons": "B conservative", "lateA": "Late vs PI (A)", "lateB": "Late vs PI (B)",
              "cost": "Median days added by changes"}, dates=["A", "A_cons", "B", "B_cons"]) if not fam.empty else '<p class="note">No forecast.</p>'}

<h2>Open lines — predicted finish</h2>
{_table(L, {"po_number": "PO", "sku": "SKU", "family": "Family", "status": "HIE status", "qty_effective": "Qty", "qty_unscheduled": "Unscheduled",
            "original_pi_date": "Original PI", "A_expected_25": "A 25%", "A_expected_75": "A 75%", "A_expected_100": "A 100%",
            "B_expected_100": "B 100%", "B_conservative_100": "B conservative", "cost_of_changes_days": "Days added (B−A)"},
        dates=["original_pi_date", "A_expected_25", "A_expected_75", "A_expected_100", "B_expected_100", "B_conservative_100"]) if has_fc else ''}

<h2>How HIE batches</h2>
<p class="note">A run is consecutive production of one SKU with no gap over the configured days; two POs of the same SKU built together are one run.
Throughput is from completed rows only, 4-week rolling.</p>
{_table(profiles, {"pool": "Pool", "basis": "Basis", "weeks_observed": "Weeks", "weekly_mean": "Avg units/wk", "weekly_expected": "P50 units/wk",
                   "weekly_conservative": "P25 units/wk", "weekly_demonstrated": "Demonstrated/wk", "run_qty_p50": "Typical run qty",
                   "run_qty_p75": "Large run qty", "run_days_p50": "Run days", "days_between_runs_p50": "Days between runs of a SKU",
                   "runs_observed": "Runs"})}

<h2>What we do to the plan</h2>
{_table(history.behaviour, {"pool": "Pool", "lines": "Lines", "lines_disrupted": "Lines with later orders built first",
                            "release_lag_days": "HIE release lag (days)", "queue_days_p50": "Median PO→start (days)",
                            "units_built_ahead_per_week": "Units built ahead / wk", "jump_share_of_capacity": "Share of HIE capacity",
                            "cancel_rate": "Cancel rate", "units_ordered_per_week": "Units ordered / wk"})}

<h2>Latest lines and why</h2>
{_table(worst, {"po_number": "PO", "sku": "SKU", "family": "Family", "po_date": "PO date", "start_actual": "HIE start",
                "actual_25": "25%", "actual_75": "75%", "original_pi_date": "Original PI", "completion_date": "Completed",
                "late_days": "Days late", "later_orders": "Similar orders placed while open", "units_built_first": "Their units built first",
                "our_days": "Our days", "overload_days": "Overload days", "hie_days": "HIE days"},
        dates=["po_date", "start_actual", "actual_25", "actual_75", "original_pi_date", "completion_date"], limit=40)}

<h2>Who changed the plan — measured week by week</h2>
{change_summary}

<h2>Read this before quoting a number</h2>
<ul class="note">
<li>"Our plan changes" counts capacity HIE spent on later orders. The data cannot tell an expedite we asked for from a sequence HIE chose;
tag expedites in the PO memo and the split becomes exact.</li>
<li>History is only as long as the PO export. The saved search must include closed and fully received HIE lines.</li>
<li>HIE plan dates are held where HIE's measured throughput supports them. Where HIE has booked more than it typically builds, the forecast rolls the overflow forward — compare <i>HIE plan 100%</i> to <i>A 100%</i> in the workbook to see where HIE's own plan is optimistic. Past-dated rows still open are treated as late.</li>
</ul>
</main></body></html>"""
    path.write_text(doc, encoding="utf-8")
