# Predictive HIE Production Schedule

```powershell
python -m sc.cli predict                       # uses predict.inputs in sc/config.yaml
python -m sc.cli predict --po "C:\...\po_lines.csv" --hie "C:\...\Shipment Request HIE - Updated.xlsm"
```

Output: `runs/predict/<as-of>/HIE_Predictive_Schedule.html` (the story) and
`HIE_Predictive_Schedule.xlsx` (every line, traceable to a PO).

## What it answers

| Question | Where |
|---|---|
| Is HIE the problem, or what we do after the plan exists? | HTML: *Executive summary*, *Whose delay is it* |
| Per project: PO date, HIE start, 25 / 75 / 100 %, original PI, actual finish | XLSX: *Project History* |
| Similar products ordered while that line was still open, and how many HIE built first | XLSX: *Similar Orders* |
| When does everything HIE hasn't scheduled yet finish — plan frozen vs business as usual | HTML: *What to expect*; XLSX: *Forecast by Line*, *Forecast Batches* |
| How HIE batches: run size, run length, days between runs, weekly throughput | HTML/XLSX: *HIE Batch Profile*, *HIE Runs* |
| What we actually changed week to week | XLSX: *Change Log* (from the 2nd run on) |

## How the late days are split

Every completed line's lateness (completion − original PI) is split into three
buckets, in this order. Each one can be defended line by line.

1. **Our plan changes** — units of *later* similar orders HIE built while this
   line was still open, converted to days at HIE's actual throughput.
2. **Overload** — the PI date was never achievable on the day the PO was placed.
   Tested at HIE's *demonstrated* rate (a good 4-week stretch) against the
   backlog HIE would have had running at that rate. HIE's bad weeks therefore
   count against HIE, not against the order book.
3. **HIE execution** — what's left: the capacity existed and the line was late anyway.

The engine is tested against a simulated factory where the cause is planted:
rush orders jumping the queue → *ours*; HIE losing capacity on its own → *HIE*;
ordering beyond capacity → *overload*. All three are recovered.

## The two scenarios

- **A · Plan frozen** — HIE works its current schedule (held where its
  throughput supports it), then builds every unscheduled unit oldest-PO-first,
  in its typical run size, after its normal release lag.
- **B · Business as usual** — same factory, but later orders keep taking the
  historical share of HIE capacity, and the historical cancellation rate applies.

`B − A` per line = days our post-plan behaviour costs. Each scenario runs at
median (expected) and P25 (conservative) throughput.

## Testing a new launch (what-if)

Every `predict` run saves `model_state.pkl` next to its report. `launch-test`
drops proposed lines into that live queue and answers: when would HIE finish,
is it ready for launch, and who gets pushed? It takes seconds, not a full reload.

```
python -m sc.cli launch-test --template proposals.csv     # example input to edit
python -m sc.cli launch-test --proposals proposals.csv    # uses the latest run
python -m sc.cli launch-test --proposals proposals.csv --priority front
```

Input columns: `name`, `family` (e.g. `BK RUSH`) or `dept` (e.g. `P2 (UNITBC)`),
`qty`, `launch_date`; optional `po_date` (default: the run's as-of date),
`distribution_days` (default 42), `priority` (`back`/`front`), `unit_price`.

- **back** (default): a normal new PO. It waits behind everything already on
  order in its HIE department; nothing existing moves.
- **front**: the proposal jumps every unscheduled line in its department (a
  rush, or a swap after plan). HIE's listed schedule still goes first, and the
  release lag still runs from the real PO date. The second CSV lists every
  existing line it pushes and by how many days.

Output per proposal: HIE finish under plan frozen / business as usual (expected
and slow), ready-to-sell date (finish + distribution), days vs launch, the
latest PO date that still makes launch with today's queue, and a verdict:
*makes launch*, *at risk* (late only if we keep changing plans), *late even if
nobody touches the plan*, or *beyond horizon* (department backlog too deep).
Each run writes a one-page HTML report (timeline per proposal, who a rush
pushes) next to the two CSVs. A proposed line is never assumed cancelled.

## Before the first real run

1. **The PO saved search must include closed / fully received HIE lines.** The
   open-PO export (id 2600946) only shows what's still open; completed lines are
   the training data. 12–24 months is enough.
2. **HIEProdFlat must keep produced rows.** If produced rows drop off the sheet,
   point `hie_file` at a history export instead.
3. **Check `completed_statuses`** in `sc/config.yaml` against HIE's real status
   words. Rows with no status count as produced once their date has passed.
4. **Pick `similarity.basis`.** `category` uses NetSuite Product Category;
   `sku_prefix` uses the first N tokens of the SKU, if categories are too broad.
5. **Run it weekly.** Each run snapshots the inputs. From the second run on, the
   Change Log records quantity edits after HIE scheduled, cancellations, and HIE
   moving its own dates with no change from us. That turns "plan changes" from
   a capacity measure into measured events.

## Known limits

- The data can't tell an expedite we asked for from a sequence HIE chose. Tag
  expedites in the PO memo and the split becomes exact.
- Until snapshots accumulate, quantity edits are invisible. A single export only
  shows the current quantity.
