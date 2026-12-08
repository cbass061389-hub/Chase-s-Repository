"""One-page HTML for a launch what-if: the answer per proposal, on a timeline."""

from __future__ import annotations

import html
from pathlib import Path
from typing import List

import pandas as pd

from .launch_test import LaunchTest

STATUS = {  # verdict prefix -> (css class, icon, short label)
    "makes launch": ("good", "✓", "Makes launch"),
    "at risk": ("warn", "!", "At risk"),
    "late": ("crit", "✕", "Late"),
    "beyond": ("crit", "✕", "Beyond horizon"),
    "no HIE": ("na", "?", "No capacity data"),
}


def _status(verdict: str) -> tuple:
    for key, val in STATUS.items():
        if verdict.startswith(key):
            return val
    return ("na", "?", verdict)


def _d(x) -> str:
    return "—" if pd.isna(x) else pd.Timestamp(x).strftime("%-m/%-d/%Y")


def _days(x) -> str:
    if pd.isna(x):
        return "—"
    x = int(x)
    return f"{x} d late" if x > 0 else ("on launch day" if x == 0 else f"{-x} d early")


def write_launch_html(result: LaunchTest, path: Path, as_of: pd.Timestamp) -> Path:
    p = result.proposals.copy()
    for c in [c for c in p.columns if "date" in c or c.startswith(("hie_finish", "ready_")) and "days" not in c]:
        p[c] = pd.to_datetime(p[c], errors="coerce")
    dates = [as_of] + [v for c in ("launch_date", "ready_leave_alone", "ready_as_usual", "po_date")
                       for v in p[c].dropna()]
    lo = (min(dates) - pd.offsets.MonthBegin(1)).normalize()
    hi = (max(dates) + pd.offsets.MonthEnd(2)).normalize()
    span = (hi - lo).days

    def x(t) -> float:
        return 100.0 * (pd.Timestamp(t) - lo).days / span

    ticks = pd.date_range(lo, hi, freq="QS")
    grid = "".join(f'<span class="tick" style="left:{x(t):.2f}%"><em>{t:%b %Y}</em></span>' for t in ticks)
    today = f'<span class="today" style="left:{x(as_of):.2f}%" title="HIE list {as_of:%-m/%-d/%Y}"></span>'

    rows: List[str] = []
    for r in p.itertuples(index=False):
        cls, icon, label = _status(r.verdict)
        name = html.escape(str(r.name))
        marks = [f'<span class="launch" style="left:{x(r.launch_date):.2f}%" title="Launch {_d(r.launch_date)}">'
                 f'<b>Launch</b></span>']
        if pd.notna(r.ready_leave_alone):
            a, b = x(r.ready_leave_alone), x(r.ready_as_usual) if pd.notna(r.ready_as_usual) else x(r.ready_leave_alone)
            f0 = x(r.hie_finish_leave_alone)
            marks += [
                f'<span class="dist" style="left:{f0:.2f}%;width:{max(a - f0, 0.3):.2f}%" '
                f'title="HIE finish {_d(r.hie_finish_leave_alone)} → ready {_d(r.ready_leave_alone)} '
                f'({int(r.distribution_days)} d distribution)"></span>',
                f'<span class="spread" style="left:{a:.2f}%;width:{max(b - a, 0):.2f}%"></span>',
                f'<span class="dot la" style="left:{a:.2f}%" title="Ready, leave alone: {_d(r.ready_leave_alone)} '
                f'({_days(r.ready_vs_launch_days_leave_alone)})"></span>',
                f'<span class="dot au" style="left:{b:.2f}%" title="Ready, as usual: {_d(r.ready_as_usual)} '
                f'({_days(r.ready_vs_launch_days_as_usual)})"></span>',
            ]
        else:
            marks.append('<span class="nodate">no date inside the forecast horizon</span>')
        value = f" · ${r.value:,.0f}" if "value" in p.columns and pd.notna(getattr(r, "value", None)) else ""
        order_by = r.order_by_date_leave_alone
        ob = ("—" if pd.isna(order_by) else
              f"{_d(order_by)} <span class='past'>(already passed)</span>" if order_by < as_of else _d(order_by))
        rows.append(f"""
<div class="prop">
  <div class="head">
    <span class="badge {cls}"><i>{icon}</i>{label}</span>
    <span class="pname">{name}</span>
    <span class="meta">{int(r.qty):,} pcs · {html.escape(str(r.dept))} · {'rush (front of queue)' if r.priority == 'front' else 'normal PO (back of queue)'}{value}</span>
  </div>
  <div class="track">{grid}{today}{''.join(marks)}</div>
  <div class="facts">
    <div><span>Ready, leave alone</span><b>{_d(r.ready_leave_alone)}</b><small>{_days(r.ready_vs_launch_days_leave_alone)}</small></div>
    <div><span>Ready, as usual</span><b>{_d(r.ready_as_usual)}</b><small>{_days(r.ready_vs_launch_days_as_usual)}</small></div>
    <div><span>HIE finish (slow case)</span><b>{_d(r.hie_finish_leave_alone_slow)}</b><small>leave alone, HIE at P25 output</small></div>
    <div><span>Order by</span><b>{ob}</b><small>latest PO date that makes launch</small></div>
  </div>
  <p class="verdict">{html.escape(str(r.verdict)).capitalize()}.</p>
</div>""")

    s = result.summary
    booked = "".join(f"<li><b>{html.escape(k)}</b> is booked through <b>{_d(v)}</b> before these proposals.</li>"
                     for k, v in s.get("booked_through", {}).items() if v)
    imp = result.impact
    if len(imp):
        top = imp.head(15)
        trs = "".join(f"<tr><td>{html.escape(str(t.po_number))}</td><td>{html.escape(str(t.sku))}</td>"
                      f"<td>{int(t.qty_effective):,}</td><td>{_d(t.finish_before)}</td><td>{_d(t.with_proposal)}</td>"
                      f"<td>+{int(t.pushed_days)}</td></tr>" for t in top.itertuples(index=False))
        pushed = (f"<p>Rush proposals push <b>{len(imp)}</b> existing lines ({s['existing_units_pushed']:,.0f} units on "
                  f"those lines) a median <b>+{s['median_push_days']:.0f} days</b>, at most +{int(imp.pushed_days.max())}. "
                  f"Largest {len(top)} shown; the full list is in the CSV.</p>"
                  f"<table><tr><th>PO</th><th>Item</th><th>Qty</th><th>Finish before</th><th>Finish with rush</th>"
                  f"<th>Days pushed</th></tr>{trs}</table>")
    else:
        pushed = "<p>No existing line moves: every proposal waits its turn.</p>"

    doc = f"""<!DOCTYPE html><html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>HIE Launch Test</title>
<style>
.viz-root{{color-scheme:light;--surface-1:#fff;--surface-2:#f6f6f4;--text-primary:#191919;--text-secondary:#666;--rule:#e2e2e2;
 --la:#257de0;--au:#f47230;--good:#0aac23;--warn:#fbb315;--crit:#dc3c3d}}
@media (prefers-color-scheme: dark){{:root:where(:not([data-theme="light"])) .viz-root{{color-scheme:dark;--surface-1:#191919;
 --surface-2:#222;--text-primary:#efefef;--text-secondary:#9c9c9c;--rule:#383838;--la:#338ced;--au:#e76624}}}}
:root[data-theme="dark"] .viz-root{{color-scheme:dark;--surface-1:#191919;--surface-2:#222;--text-primary:#efefef;
 --text-secondary:#9c9c9c;--rule:#383838;--la:#338ced;--au:#e76624}}
body{{margin:0}} .viz-root{{background:var(--surface-1);color:var(--text-primary);
 font:15px/1.45 -apple-system,Segoe UI,Roboto,Helvetica,Arial,sans-serif;padding:28px 20px 56px}}
main{{max-width:980px;margin:0 auto}} h1{{font-size:24px;margin:0 0 2px}} h2{{font-size:18px;margin:32px 0 8px}}
.sub{{color:var(--text-secondary);margin:0 0 16px}}
.tiles{{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;margin:12px 0 6px}}
.tile{{background:var(--surface-2);border-radius:10px;padding:10px 14px}} .tile b{{font-size:24px;display:block}}
.tile span{{color:var(--text-secondary);font-size:13px}}
ul.ctx{{margin:8px 0 0;padding-left:20px;color:var(--text-secondary)}}
.legend{{display:flex;flex-wrap:wrap;gap:18px;font-size:13px;color:var(--text-secondary);margin:14px 0 4px}}
.legend i{{display:inline-block;vertical-align:-1px;margin-right:6px}}
.k-dot{{width:10px;height:10px;border-radius:50%}} .k-bar{{width:18px;height:6px;border-radius:3px;background:var(--la);opacity:.35}}
.k-launch{{width:2px;height:12px;background:var(--text-primary)}}
.prop{{border:1px solid var(--rule);border-radius:12px;padding:14px 16px 10px;margin:12px 0}}
.head{{display:flex;flex-wrap:wrap;align-items:baseline;gap:10px}} .pname{{font-weight:650;font-size:16px}}
.meta{{color:var(--text-secondary);font-size:13px}}
.badge{{font-size:12.5px;font-weight:650;border-radius:20px;padding:2px 10px 2px 4px;border:1.5px solid}}
.badge i{{font-style:normal;display:inline-block;width:16px;height:16px;line-height:16px;text-align:center;border-radius:50%;
 color:#fff;margin-right:5px;font-size:11px}}
.good{{border-color:var(--good)}} .good i{{background:var(--good)}} .warn{{border-color:var(--warn)}} .warn i{{background:var(--warn);color:#191919}}
.crit{{border-color:var(--crit)}} .crit i{{background:var(--crit)}} .na{{border-color:var(--rule)}} .na i{{background:#9c9c9c}}
.track{{position:relative;height:46px;margin:22px 0 8px;border-bottom:1px solid var(--rule)}}
.tick{{position:absolute;top:0;bottom:0;border-left:1px dashed var(--rule)}} .tick em{{position:absolute;bottom:-20px;left:-22px;
 font-style:normal;font-size:11px;color:var(--text-secondary);white-space:nowrap}}
.today{{position:absolute;top:-6px;bottom:0;border-left:2px dotted var(--text-secondary)}}
.launch{{position:absolute;top:-14px;bottom:-2px;border-left:2px solid var(--text-primary)}}
.launch b{{position:absolute;top:-4px;left:5px;font-size:11px;white-space:nowrap}}
.dist{{position:absolute;top:22px;height:6px;border-radius:3px;background:var(--la);opacity:.35}}
.spread{{position:absolute;top:24px;height:2px;background:var(--text-secondary);opacity:.5}}
.dot{{position:absolute;top:19px;width:12px;height:12px;margin-left:-6px;border-radius:50%;border:2px solid var(--surface-1);cursor:default}}
.dot:hover{{transform:scale(1.35)}} .la{{background:var(--la);z-index:2}} .au{{background:transparent;border:3px solid var(--au);width:16px;height:16px;margin-left:-8px;top:17px;z-index:1}}
.nodate{{position:absolute;top:16px;left:calc({x(as_of):.2f}% + 12px);font-size:13px;color:var(--text-secondary)}}
.facts{{display:grid;grid-template-columns:repeat(4,1fr);gap:10px;margin-top:26px}}
.facts div{{background:var(--surface-2);border-radius:8px;padding:8px 10px}} .facts span{{display:block;font-size:12px;color:var(--text-secondary)}}
.facts b{{display:block;font-size:15px}} .facts small{{color:var(--text-secondary);font-size:12px}} .past{{color:var(--crit);font-weight:600}}
.verdict{{margin:8px 2px 2px;font-size:13.5px;color:var(--text-secondary)}}
table{{border-collapse:collapse;width:100%;font-size:13.5px}} th,td{{padding:6px 8px;border-bottom:1px solid var(--rule);text-align:left}}
th{{color:var(--text-secondary);font-weight:600}} td:nth-child(n+3),th:nth-child(n+3){{text-align:right}}
.note{{color:var(--text-secondary);font-size:12.5px}}
@media (max-width:720px){{.tiles,.facts{{grid-template-columns:1fr 1fr}}}}
</style></head><body><div class="viz-root"><main>
<h1>HIE launch test</h1>
<p class="sub">Proposed lines placed in HIE's queue as of the {as_of:%-m/%-d/%Y} weekly list, using HIE's measured output per department.</p>
<div class="tiles">
 <div class="tile"><b>{s['make_launch']}</b><span>make launch</span></div>
 <div class="tile"><b>{s['at_risk']}</b><span>at risk (late only if we keep changing plans)</span></div>
 <div class="tile"><b>{s['late'] + sum(1 for v in p.verdict if str(v).startswith(('beyond', 'no HIE')))}</b><span>late or no date</span></div>
 <div class="tile"><b>{s['existing_lines_pushed']}</b><span>existing lines pushed by rushes</span></div>
</div>
<ul class="ctx">{booked}</ul>
<h2>Proposals</h2>
<div class="legend"><span><i class="k-launch"></i>Launch date</span><span><i class="k-bar"></i>Distribution (HIE finish → ready)</span>
<span><i class="k-dot" style="background:var(--la)"></i>Ready if we leave the plan alone</span>
<span><i class="k-dot" style="border:2.5px solid var(--au);box-sizing:border-box"></i>Ready if we keep changing plans as usual</span>
<span>⋮ dotted line = today's HIE list</span></div>
{''.join(rows)}
<h2>Who a rush pushes</h2>
{pushed}
<h2>How to read this</h2>
<ul class="note">
<li><b>Leave alone:</b> HIE builds its listed schedule, then all unscheduled work in PO order at its median weekly output. <b>As usual:</b> later orders keep taking their historical share of capacity. <b>Slow case:</b> HIE at its 25th-percentile week.</li>
<li><b>Normal PO</b> waits behind everything already ordered in its department, so nothing existing moves. A <b>rush</b> jumps the unscheduled queue but not HIE's listed schedule, and still waits HIE's usual lead time from its PO date.</li>
<li><b>Order by</b> assumes today's queue ahead of the line stays the same. A date in the past means the launch can only be made by jumping the queue.</li>
<li><b>As usual</b> can land a few days earlier than <b>leave alone</b> in departments where we historically cancel a lot (shafts: about 25% of units), because those cancellations free capacity. A proposed line itself is never assumed cancelled.</li>
<li>Hover over any dot or bar for its date.</li>
</ul>
</main></div></body></html>"""
    path.write_text(doc, encoding="utf-8")
    return path
